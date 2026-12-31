from __future__ import annotations

import re
from bisect import bisect_right
from collections import deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Tuple

import pymupdf

from doc2llm.cache import summary_cache_key
from doc2llm.exceptions import FigureCropError, LLMCallError, SchemaValidationError
from doc2llm.fsutil import existing_file_within
from doc2llm.llm_client.parser import FigureSummary, parse_figure_summary
from doc2llm.llm_client.prompts import FIGURE_PROMPT_VERSION, build_figure_prompt
from doc2llm.logger import get_logger
from doc2llm.pdf2img.figure import extract_figure_crop, sha256_file
from doc2llm.pdf2img.layout import (
    IMAGE_TEXT_COVER_LIMIT,
    PageLayout,
    _text_coverage,
    region_reject_reason,
)
from doc2llm.pdf2img.renderer import RenderedPage
from doc2llm.pipeline.state import HeadingStack
from doc2llm.schema import FigureBlock, PageResult, SourceRef, TableBlock, Warning

log = get_logger()

_TABLE_IMAGE_SRC_RE = re.compile(r"""src\s*=\s*["']?(img-p\d+-\d+)""", re.IGNORECASE)


class FigureWorkflowMixin:
    """Figure cropping, dedupe, summary cache and concurrent summarization."""

    def _sanitize_page_image_paths(self, page: PageResult) -> None:
        """Accept only image files generated inside this run's image directories."""
        for block in page.blocks:
            if not isinstance(block, FigureBlock) or not block.image_path:
                continue
            allowed_root = (
                self.images_dir
                if block.image_id.startswith("page-p")
                else self.figures_dir
            )
            safe_path = existing_file_within(block.image_path, allowed_root)
            if safe_path is None:
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="IMAGE_PATH_REJECTED",
                        message=(
                            f"图片块 {block.image_id} 的本地路径不在本次运行目录内，"
                            "已忽略该路径"
                        ),
                    )
                )
                block.image_path = None
                continue
            block.image_path = str(safe_path)

    def _sanitize_table_image_paths(self, page: PageResult) -> None:
        """Accept only table image files generated inside this run's figures dir."""
        for block in page.blocks:
            if not isinstance(block, TableBlock) or not block.images:
                continue
            cleaned: Dict[str, str] = {}
            for image_id, path in block.images.items():
                safe_path = existing_file_within(path, self.figures_dir)
                if safe_path is None:
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="IMAGE_PATH_REJECTED",
                            message=(
                                f"表格图片 {image_id} 的本地路径不在本次运行目录内，"
                                "已忽略该路径"
                            ),
                        )
                    )
                    continue
                cleaned[image_id] = str(safe_path)
            block.images = cleaned

    @staticmethod
    def _table_image_ids(table_html: str) -> List[str]:
        return list(dict.fromkeys(_TABLE_IMAGE_SRC_RE.findall(table_html or "")))

    def _enrich_table_images(
        self,
        page: PageResult,
        layout: PageLayout,
        rendered: RenderedPage,
    ) -> None:
        """Crop images referenced from table cells and record their local paths."""
        candidates = {
            candidate.image_id: candidate for candidate in layout.image_candidates
        }
        for block in page.blocks:
            if not isinstance(block, TableBlock):
                continue
            refs = self._table_image_ids(block.html)
            if not refs:
                block.images = {}
                continue
            resolved: Dict[str, str] = {}
            for image_id in refs:
                existing = existing_file_within(
                    block.images.get(image_id, ""), self.figures_dir
                )
                if existing is not None:
                    resolved[image_id] = str(existing)
                    continue
                candidate = candidates.get(image_id)
                if candidate is None:
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="TABLE_IMAGE_MISSING",
                            message=(
                                f"表格引用的图片 {image_id} 不在本页图片候选中，"
                                "Word 中该单元格将留空"
                            ),
                        )
                    )
                    continue
                output_path = self._table_image_path(page.page, image_id)
                try:
                    extract_figure_crop(
                        self.doc,
                        rendered,
                        candidate.bbox,
                        output_path,
                        candidate,
                        max_side=self.cfg.max_image_side,
                    )
                except (FigureCropError, OSError) as exc:
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="TABLE_IMAGE_CROP_FAILED",
                            message=f"表格图片 {image_id} 裁切失败: {exc}",
                        )
                    )
                    continue
                resolved[image_id] = str(output_path)
            block.images = resolved

    def _summary_fingerprint(self) -> dict:
        fingerprint = {
            "prompt_version": FIGURE_PROMPT_VERSION,
            "model": self.cfg.model,
            "base_url": self.cfg.base_url or "",
            "thinking_disabled": self.cfg.thinking_disabled,
        }
        if self.cfg.figure_ocr_text:
            fingerprint["ocr_text"] = True
        return fingerprint

    def _enrich_figures(
        self,
        page: PageResult,
        layout: PageLayout,
        rendered: RenderedPage,
        heading_path: HeadingStack,
    ) -> None:
        if self.client is None:
            return

        targets = [
            block
            for block in page.blocks
            if isinstance(block, FigureBlock)
            and not block.image_id.startswith("page-p")
        ]
        if not targets:
            return

        candidates = {candidate.image_id: candidate for candidate in layout.image_candidates}
        id_to_text = {
            candidate.block_id: candidate.text for candidate in layout.text_candidates
        }
        text_rects = None
        entries = []
        rejected_ids = set()
        for block in targets:
            candidate = candidates.get(block.image_id)
            bbox = candidate.bbox if candidate else (
                block.source.bbox if block.source else None
            )
            if not bbox:
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="FIGURE_REGION_MISSING",
                        message=f"图片块 {block.image_id} 没有匹配的候选区域或 bbox",
                    )
                )
                rejected_ids.add(block.id)
                continue
            try:
                region = pymupdf.Rect(bbox)
            except Exception:
                region = None
            if region is not None:
                if text_rects is None:
                    text_rects = [
                        pymupdf.Rect(candidate.bbox)
                        for candidate in layout.text_candidates
                    ]
                if _text_coverage(region, text_rects) >= IMAGE_TEXT_COVER_LIMIT:
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="FIGURE_DROPPED_TEXT_COVERED",
                            message=(
                                f"图片块 {block.image_id} 区域已被文字层覆盖，"
                                "按文字/表格处理，不再作为图片"
                            ),
                        )
                    )
                    log.info(
                        "  图片块 {} 区域文字覆盖率过高，按文字/表格处理",
                        block.image_id,
                    )
                    rejected_ids.add(block.id)
                    continue
            reason = region_reject_reason(bbox, layout.width_pt, layout.height_pt)
            if reason:
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="FIGURE_REGION_REJECTED",
                        message=f"图片块 {block.image_id} 区域被过滤（{reason}）",
                    )
                )
                rejected_ids.add(block.id)
                continue

            if block.source is None:
                block.source = SourceRef(page=page.page)
            block.source.bbox = [round(float(value), 2) for value in bbox]
            if block.width_pt is None:
                block.width_pt = round(float(bbox[2]) - float(bbox[0]), 2)
            if not self._ensure_figure_crop(page.page, block, bbox, candidate, rendered):
                rejected_ids.add(block.id)
                continue

            image_path = Path(block.image_path)
            try:
                digest = sha256_file(image_path)
            except OSError as exc:
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="FIGURE_CROP_FAILED",
                        message=f"图片块 {block.image_id} 读取失败: {exc}",
                    )
                )
                rejected_ids.add(block.id)
                continue

            self.stats.figure_blocks += 1
            if digest not in self._figure_digests_seen:
                self._figure_digests_seen.add(digest)
                self.stats.figure_unique_images += 1

            if block.summary:
                summary = FigureSummary(
                    image_id=block.image_id,
                    caption=block.caption or "",
                    summary=block.summary,
                    ocr_text=block.ocr_text or "",
                )
                if digest not in self.figure_summaries:
                    self.stats.figure_cache_hits += 1
                self.figure_summaries.setdefault(digest, summary)
                self._store_cached_summary(digest, summary)
                continue
            entries.append((block, digest))

        if rejected_ids:
            # 被拒绝的图片块（区域缺失/被过滤/文字覆盖）直接移除，
            # 避免输出空图片块。
            page.blocks = [
                block
                for block in page.blocks
                if not (
                    isinstance(block, FigureBlock) and block.id in rejected_ids
                )
            ]

        pending: Dict[str, FigureBlock] = {}
        for block, digest in entries:
            if digest not in self.figure_summaries and digest not in pending:
                pending[digest] = block

        if self.summary_cache is not None:
            for digest in list(pending):
                cached = self.summary_cache.get(self._summary_cache_key(digest))
                if cached is None:
                    continue
                self.figure_summaries[digest] = cached
                pending.pop(digest)
                self.stats.figure_cache_hits += 1
                log.debug("  图片摘要磁盘缓存命中: {}", digest[:12])

        tasks = []
        contexts = self._figure_contexts(
            page, list(pending.values()), heading_path, id_to_text
        )
        for digest, block in pending.items():
            current_heading, before, after = contexts[id(block)]
            prompt = build_figure_prompt(
                block.image_id,
                page.page,
                current_heading,
                before,
                after,
                block.caption,
                extract_text=self.cfg.figure_ocr_text,
            )
            tasks.append((digest, block, prompt))

        if tasks:
            self.stats.figure_summary_calls += len(tasks)
            workers = min(self.cfg.figure_concurrency, len(tasks))
            if workers > 1:
                with ThreadPoolExecutor(max_workers=workers) as executor:
                    futures = {
                        executor.submit(self._summarize_figure, block, prompt): (
                            digest,
                            block,
                        )
                        for digest, block, prompt in tasks
                    }
                    for future in as_completed(futures):
                        digest, block = futures[future]
                        try:
                            summary = future.result()
                        except (
                            LLMCallError,
                            SchemaValidationError,
                            OSError,
                        ) as exc:
                            self._record_summary_failure(page.page, block, exc)
                            continue
                        self._accept_summary(digest, block, summary)
            else:
                for digest, block, prompt in tasks:
                    try:
                        summary = self._summarize_figure(block, prompt)
                    except (LLMCallError, SchemaValidationError, OSError) as exc:
                        self._record_summary_failure(page.page, block, exc)
                        continue
                    self._accept_summary(digest, block, summary)

        for block, digest in entries:
            summary = self.figure_summaries.get(digest)
            if summary is None:
                continue
            block.summary = summary.summary
            if not block.caption:
                block.caption = summary.caption
            if summary.ocr_text:
                block.ocr_text = summary.ocr_text

    def _summarize_figure(self, block: FigureBlock, prompt: str) -> FigureSummary:
        assert self.client is not None
        page_no = block.source.page if block.source else None
        raw = self.client.summarize_figure(
            prompt,
            Path(block.image_path),
            page_no=page_no,
            image_id=block.image_id,
        )
        return parse_figure_summary(raw, block.image_id)

    def _accept_summary(
        self,
        digest: str,
        block: FigureBlock,
        summary: FigureSummary,
    ) -> None:
        self.figure_summaries[digest] = summary
        self._store_cached_summary(digest, summary)
        log.debug("  图片块 {} 摘要完成", block.image_id)

    def _record_summary_failure(
        self, page_no: int, block: FigureBlock, exc: Exception
    ) -> None:
        self.stats.figure_failures += 1
        self.warnings.append(
            Warning(
                page=page_no,
                code="FIGURE_SUMMARY_FAILED",
                message=f"图片块 {block.image_id} 摘要失败: {exc}",
            )
        )
        log.warning("  图片块 {} 摘要失败: {}", block.image_id, exc)

    def _summary_cache_key(self, digest: str) -> str:
        return summary_cache_key(digest, self._summary_fingerprint())

    def _store_cached_summary(self, digest: str, summary: FigureSummary) -> None:
        if self.summary_cache is None:
            return
        self.summary_cache.put(
            self._summary_cache_key(digest),
            digest,
            summary,
            self._summary_fingerprint(),
        )

    def _ensure_figure_crop(
        self,
        page_no: int,
        block: FigureBlock,
        bbox,
        candidate,
        rendered: RenderedPage,
    ) -> bool:
        if block.image_path:
            existing = existing_file_within(block.image_path, self.figures_dir)
            if existing is not None:
                block.image_path = str(existing)
                return True
            block.image_path = None
        output_path = self._figure_path(page_no, block.image_id)
        try:
            extract_figure_crop(
                self.doc,
                rendered,
                bbox,
                output_path,
                candidate,
                max_side=self.cfg.max_image_side,
            )
        except (FigureCropError, OSError) as exc:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="FIGURE_CROP_FAILED",
                    message=f"图片块 {block.image_id} 裁切失败: {exc}",
                )
            )
            return False
        block.image_path = str(output_path)
        return True

    def _figure_path(self, page_no: int, image_id: str) -> Path:
        safe_id = re.sub(r"[^\w.\-]+", "_", image_id).strip("_") or "figure"
        return self.figures_dir / f"page-{page_no:04d}-{safe_id}.png"

    def _table_image_path(self, page_no: int, image_id: str) -> Path:
        safe_id = re.sub(r"[^\w.\-]+", "_", image_id).strip("_") or "table-image"
        return self.figures_dir / f"page-{page_no:04d}-table-{safe_id}.png"

    def _figure_contexts(
        self,
        page: PageResult,
        targets: List[FigureBlock],
        heading_path: HeadingStack,
        id_to_text: dict,
    ) -> Dict[int, Tuple[List[str], str, str]]:
        if not targets:
            return {}
        target_ids = {id(block) for block in targets}
        texts = [
            self._block_text(block, id_to_text) for block in page.blocks
        ]
        text_positions = [
            index for index, text in enumerate(texts) if text
        ]

        path = list(heading_path)
        before: deque = deque(maxlen=3)
        snapshots: Dict[int, Tuple[List[str], List[str], int]] = {}
        for index, block in enumerate(page.blocks):
            if id(block) in target_ids:
                snapshots[id(block)] = (list(path), list(before), index)
            if block.type == "heading" and getattr(block, "level", None) is not None:
                path[:] = [item for item in path if item[0] < block.level]
                if texts[index]:
                    path.append((block.level, texts[index][:120]))
            text = texts[index]
            if text:
                before.append(text)

        contexts: Dict[int, Tuple[List[str], str, str]] = {}
        for block in targets:
            path_texts, before_text, index = snapshots[id(block)]
            position = bisect_right(text_positions, index)
            next_positions = text_positions[position : position + 2]
            after = [texts[item] for item in next_positions]
            contexts[id(block)] = (
                [text for _, text in path_texts],
                " ".join(before_text)[-300:],
                " ".join(after)[:300],
            )
        return contexts
