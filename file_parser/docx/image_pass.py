from __future__ import annotations

import copy
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..models import (
    CheckReport,
    IssueSet,
    PassResult,
    QualityGateResult,
    SkippedItem,
)
from ..ooxml import OoxmlPackage
from ..passes import BasePass, PassContext
from ..xmlutil import w
from .bookmarks import BookmarkAllocator
from .cache import JsonCache
from .html_images import HtmlImageResolver
from .image_content import (
    _find_summary_marker,
    _is_vector,
    _location_label,
    _make_text_paragraph,
    _record_unprocessed,
    _target_record,
    _token_for,
)
from .image_handlers import (
    GeneralImageHandler,
    ImageRunState,
    WholePageImageHandler,
)
from .image_scan import BodyImage, scan_body_images
from .image_target import _Target, _TargetError, _match_occurrence
from .quality import image_quality_gate

__all__ = ["ImagePass", "_make_text_paragraph"]

_IMAGE_CATEGORY = "word_images"


class ImagePass(BasePass):
    """v2 图片趟：导出资产、摘要/OCR 与整页扫描图还原。"""

    name = "image"
    version_id = "v2"

    def enabled(self, issues: IssueSet, config: Any) -> bool:
        return bool(getattr(config, "enable_images", False)) and any(
            item.is_problem() and item.category == _IMAGE_CATEGORY
            for item in issues
        )

    def run(self, ctx: PassContext) -> PassResult:
        result = PassResult()
        started = time.perf_counter()
        config = ctx.config
        issues = [
            item
            for item in ctx.issues
            if item.is_problem() and item.category == _IMAGE_CATEGORY
        ]
        if not issues:
            return result
        if not bool(getattr(config, "enable_images", False)):
            for issue in issues:
                result.skipped.append(
                    SkippedItem(
                        reason="图片处理总开关未启用（enable_images=false）",
                        category=issue.category,
                        location=issue.location,
                    )
                )
            return result

        package = OoxmlPackage(
            ctx.input_docx,
            allow_signed=bool(getattr(config, "allow_signed_docx", False)),
        )
        root = package.parse_part("word/document.xml")
        body = root.find(w("body"))
        if body is None:
            result.notes.append("word/document.xml 缺少 w:body，跳过图片处理")
            return result

        rels = {
            str(rel.get("id") or ""): rel
            for rel in package.iter_relationships("word/document.xml")
        }

        def media_lookup(rel_id: str) -> str:
            rel = rels.get(rel_id)
            if rel is None or str(rel.get("target_mode") or "").lower() == "external":
                return ""
            return str(rel.get("part") or "")

        occurrences = scan_body_images(body, media_lookup=media_lookup)
        by_paragraph: Dict[int, List[BodyImage]] = {}
        paragraph_image_counts: Dict[int, int] = {}
        for occ in occurrences:
            by_paragraph.setdefault(occ.paragraph_index, []).append(occ)
            key = id(occ.paragraph)
            paragraph_image_counts[key] = paragraph_image_counts.get(key, 0) + 1

        cache_path = (
            Path(ctx.layout.assets_dir)
            if ctx.layout is not None
            else Path(ctx.work_dir) / "assets"
        ) / "image_cache.json"
        state = ImageRunState(
            ctx, result, JsonCache(cache_path, string_values=True),
            BookmarkAllocator(root), paragraph_image_counts,
        )
        skipped_items = state.skipped_items
        unresolved_items = state.unresolved_items
        image_records = state.image_records
        targets: List[_Target] = []
        consumed: List[Dict[str, Any]] = []
        matched_issues: set = set()
        used_occurrences: set = set()

        for issue_index, issue in enumerate(issues):
            locator = issue.locator if isinstance(issue.locator, dict) else {}
            kind = locator.get("kind")
            if kind not in (None, "", "images", "image"):
                skipped_items.append(
                    SkippedItem(
                        reason=f"非图片定位 kind: {kind!r}",
                        category=issue.category,
                        location=issue.location,
                        detail={"locator": copy.deepcopy(locator)},
                    )
                )
                continue
            raw_items = locator.get("items")
            if not isinstance(raw_items, list) or not raw_items:
                skipped_items.append(
                    SkippedItem(
                        reason="缺少逐图定位（locator.items），无法确定处理范围",
                        category=issue.category,
                        location=issue.location,
                        detail={"locator": copy.deepcopy(locator)},
                    )
                )
                continue
            for raw_item in raw_items:
                item = copy.deepcopy(raw_item) if isinstance(raw_item, dict) else raw_item
                base_record: Dict[str, Any] = {
                    "rel_id": "", "media_part": "", "paragraph": None,
                    "run": None, "occurrence": None, "element": "",
                    "cell_path": None, "whole_page": False,
                }
                if isinstance(item, dict):
                    base_record.update({
                        "rel_id": str(item.get("rel_id") or ""),
                        "media_part": str(item.get("media") or ""),
                        "paragraph": item.get("paragraph"),
                        "run": item.get("run"),
                        "occurrence": item.get("occurrence"),
                        "element": str(item.get("element") or ""),
                        "cell_path": copy.deepcopy(item.get("cell_path")),
                        "whole_page": bool(item.get("whole_page")),
                        "locator": copy.deepcopy(item),
                    })
                try:
                    occ = _match_occurrence(
                        item, occurrences, used_occurrences, by_paragraph
                    )
                except _TargetError as exc:
                    reason = f"无法定位图片: {exc}"
                    location = issue.location or "文档正文"
                    message = str(exc)
                    status = (
                        "not_found" if "未找到" in message else
                        "ambiguous" if "多个候选" in message else
                        "invalid_locator"
                    )
                    image_records.append(
                        _record_unprocessed(base_record, status=status, reason=reason)
                    )
                    unresolved_items.append(SkippedItem(
                        reason=reason, category=issue.category,
                        location=location,
                        detail={"locator": copy.deepcopy(item)},
                    ))
                    continue
                used_occurrences.add(id(occ))
                matched_issues.add(issue_index)
                targets.append(
                    _Target(
                        item=item,
                        occurrence=occ,
                        issue=issue,
                        issue_index=issue_index,
                    )
                )

        resolver = HtmlImageResolver(
            package, layout=ctx.layout, work_dir=ctx.work_dir, mode="placeholder", max_bytes=0
        )
        whole_page_handler = WholePageImageHandler()
        general_handler = GeneralImageHandler()

        for target in targets:
            occ = target.occurrence
            locator_item = target.item
            location = _location_label(occ)
            record = _target_record(occ, locator_item)
            if occ.paragraph.getparent() is None:
                state.add_skipped(
                    record,
                    target,
                    "not_found",
                    "目标段落已不在文档中",
                    location,
                    unresolved=True,
                )
                continue

            info = resolver.resolve_relation(occ.rel_id)
            if info.get("status") != "ok":
                record["image_id"] = info.get("image_id", "")
                state.add_skipped(
                    record,
                    target,
                    str(info.get("status") or "missing"),
                    info.get("reason") or "图片关系解析失败",
                    location,
                )
                continue
            sha = str(info.get("sha256") or "")
            image_id = str(info.get("image_id") or "")
            token = _token_for(sha, occ.rel_id)
            record.update({
                "sha256": sha, "bytes": info.get("bytes", 0),
                "image_id": image_id, "asset": info.get("path", ""),
                "local_path": str(info.get("asset_path") or ""),
                "extension": info.get("extension", ""),
                "content_type": info.get("content_type", ""),
            })

            existing_marker = _find_summary_marker(occ.paragraph, token)
            if existing_marker:
                reason = "目标图片已存在摘要标记，跳过重复处理"
                record.update(
                    {
                        "disposition": "already_processed",
                        "status": "already_processed",
                        "reason": reason,
                        "marker": existing_marker,
                    }
                )
                state.image_records.append(record)
                state.skipped_items.append(
                    SkippedItem(
                        reason=reason,
                        category=target.issue.category,
                        location=location,
                        detail={"marker": existing_marker, "image_id": image_id},
                    )
                )
                continue

            asset_path = info.get("asset_path")
            if asset_path is None or not Path(asset_path).is_file():
                state.add_skipped(
                    record,
                    target,
                    "export_failed",
                    "图片资产未导出，无法进行模型识别",
                    location,
                )
                continue
            image_path = Path(asset_path)
            mime = str(info.get("content_type") or "")
            original_media = str(info.get("media_part") or occ.media_part)
            if _is_vector(image_path, mime, original_media):
                if ctx.renderer is None:
                    state.add_skipped(
                        record,
                        target,
                        "renderer_required",
                        "EMF/WMF 图片需矢量图渲染，未配置 renderer，保留原图",
                        location,
                    )
                    continue
                rendered_png = (
                    Path(ctx.work_dir)
                    / "assets"
                    / "images"
                    / f"{image_id}-render.png"
                )
                rendered_png.parent.mkdir(parents=True, exist_ok=True)
                try:
                    rendered = ctx.renderer.render_to_png(image_path, rendered_png)
                    output_path = (
                        Path(rendered) if rendered is not None else rendered_png
                    )
                    if not output_path.is_file() and rendered_png.is_file():
                        output_path = rendered_png
                    if not output_path.is_file():
                        raise FileNotFoundError(f"渲染输出不存在: {output_path}")
                except Exception as exc:
                    state.add_skipped(
                        record,
                        target,
                        "renderer_failed",
                        f"EMF/WMF 矢量图渲染失败: {type(exc).__name__}: {exc}",
                        location,
                    )
                    continue
                image_path = output_path
                record["model_input_png"] = str(image_path)

            if bool(locator_item.get("whole_page")):
                whole_page_handler.process(
                    state,
                    target,
                    record,
                    location,
                    occ,
                    locator_item,
                    info,
                    sha,
                    image_id,
                    token,
                    image_path,
                )
            else:
                general_handler.process(
                    state,
                    target,
                    record,
                    location,
                    occ,
                    locator_item,
                    info,
                    sha,
                    image_id,
                    token,
                    image_path,
                )

        resolver.finalize()
        state.cache.save()
        for issue_index, issue in enumerate(issues):
            if issue_index in matched_issues:
                consumed.append(copy.deepcopy(issue.to_dict()))
        result.issues_consumed = consumed
        result.skipped.extend(state.skipped_items)
        result.unresolved.extend(state.unresolved_items)
        result.extra["images"] = state.image_records
        result.model_calls.duration_seconds = round(time.perf_counter() - started, 4)
        if result.changed:
            package.set_xml_part("word/document.xml", root)
            package.save(ctx.output_docx)
        return result

    def quality_gate(
        self, before: CheckReport, after: CheckReport,
        result: PassResult, config: Any,
        baseline: Optional[CheckReport] = None,
    ) -> QualityGateResult:
        return image_quality_gate(before, after, config)
