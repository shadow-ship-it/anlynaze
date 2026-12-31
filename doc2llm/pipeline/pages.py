from __future__ import annotations

import json
from pathlib import Path
from typing import Dict, List, Optional

from doc2llm.cache import page_cache_key
from doc2llm.document.alignment import NUMBER_MARKER_RE
from doc2llm.exceptions import SchemaValidationError
from doc2llm.formats import is_image_path
from doc2llm.llm_client.parser import (
    load_page_result,
    parse_page_result,
    parse_pages_result,
)
from doc2llm.llm_client.prompts import (
    PROMPT_VERSION,
    TABLE_PROMPT_VERSION,
    build_page_prompt,
    build_pages_prompt,
)
from doc2llm.logger import get_logger
from doc2llm.pipeline.code_fallback import build_code_page
from doc2llm.pdf2img.layout import (
    LAYOUT_VERSION,
    PageLayout,
    is_page_number_text,
)
from doc2llm.pdf2img.renderer import RenderedPage
from doc2llm.schema import (
    FigureBlock,
    HeadingBlock,
    PageResult,
    ParagraphBlock,
    SCHEMA_VERSION,
    SourceRef,
    TableBlock,
    Warning,
)

log = get_logger()

_VISION_RETRY_RULES = """\
【上一次输出不合格，请重新完整输出本页 JSON】
- 本页是扫描页，没有文字候选块：禁止使用 source.block_ids；heading / paragraph 必须把逐字转写内容写进 text（可附 runs）。
- 有序列表的 items 每项必须保留原文序号前缀（如 "1. "、"（1）"、"[1]"），不要省略或重排。
- 整页只有一张图片或扫描图像时，必须把可见文字转写为 heading / paragraph / table / list，禁止用 figure 块代替整页内容；页脚页码不要输出。
- 红头文件顶部的红色文头按正文输出；带序号且文字超过一行的内容按正文输出。
- 只输出一个 JSON 对象，不要解释。"""

_VISION_TRANSCRIBE_RETRY_RULES = """\
【上一次输出不合格，请重新完整输出本页 JSON】
- 本页只做转写和版面提取，禁止输出 heading 块；所有标题行一律输出 paragraph，并用 runs 保留字号与粗体、style.align 保留对齐。
- 本页没有文字候选块：禁止使用 source.block_ids；paragraph 必须把逐字转写内容写进 text（可附 runs）。
- 每行单独输出，目录条目保留行首缩进空格与页码；有序列表的 items 每项必须保留原文序号前缀（如 "1. "、"（1）"、"[1]"），不要省略或重排。
- 整页只有一张图片或扫描图像时，必须把可见文字转写为 paragraph / table / list，禁止用 figure 块代替整页内容；页脚页码不要输出。
- 红头文件顶部的红色文头按正文输出；带序号且文字超过一行的内容按正文输出。
- 只输出一个 JSON 对象，不要解释。"""


def _vision_block_issues(
    page: PageResult, *, full_page_image: bool = False
) -> List[str]:
    """Return why a vision page would render empty text in Word."""
    issues: List[str] = []
    for index, block in enumerate(page.blocks):
        if block.type in ("heading", "paragraph"):
            text = block.text or "".join(run.text for run in block.runs)
            if not text.strip():
                issues.append(f"blocks[{index}] {block.type} 没有 text")
        elif block.type == "list":
            items = [item for item in block.items if item.strip()]
            if not items:
                issues.append(f"blocks[{index}] list 没有 items")
            elif block.ordered and not any(
                NUMBER_MARKER_RE.match(item) for item in items
            ):
                issues.append(f"blocks[{index}] 有序列表缺少原文序号")
    if full_page_image and not any(
        block.type in ("heading", "paragraph", "list", "table")
        for block in page.blocks
    ):
        issues.append("整页图片没有转写为正文")
    return issues


def _drop_vision_page_numbers(page: PageResult) -> None:
    kept = []
    for block in page.blocks:
        if block.type in ("heading", "paragraph"):
            text = block.text or "".join(run.text for run in block.runs)
            if is_page_number_text(text):
                log.debug("  第 {} 页扫描转写中的页码已忽略: {}", page.page, text)
                continue
        kept.append(block)
    page.blocks = kept


def _resolve_full_page_figures(
    page: PageResult, warnings: List[Warning]
) -> None:
    """A whole-page bitmap must be transcribed, not emitted as a figure."""
    kept = []
    for block in page.blocks:
        if block.type != "figure":
            kept.append(block)
            continue
        text = (block.ocr_text or "").strip()
        if text:
            kept.append(
                ParagraphBlock(
                    type="paragraph",
                    text=text,
                    source=block.source,
                )
            )
            continue
        warnings.append(
            Warning(
                page=page.page,
                code="FULL_PAGE_IMAGE_FIGURE_DROPPED",
                message="整页图片被模型输出为 figure 且没有可用的 OCR 文本，已丢弃该图片块",
            )
        )
    page.blocks = kept


def _ensure_ordered_list_markers(page: PageResult, warnings: List[Warning]) -> None:
    """Vision retry failed to keep the source numbers; restore 1./2./... order."""
    for block in page.blocks:
        if block.type != "list" or not block.ordered:
            continue
        items = [item.strip() for item in block.items if item.strip()]
        if not items or any(NUMBER_MARKER_RE.match(item) for item in items):
            continue
        block.items = [
            f"{index}. {item}" for index, item in enumerate(items, 1)
        ]
        warnings.append(
            Warning(
                page=page.page,
                code="VISION_LIST_RENUMBERED",
                message=f"扫描页有序列表缺少原文序号，已按顺序补为 {len(items)} 项",
            )
        )


def _drop_empty_blocks(page: PageResult, warnings: List[Warning]) -> None:
    kept = []
    for block in page.blocks:
        if block.type in ("heading", "paragraph"):
            text = block.text or "".join(run.text for run in block.runs)
            if not text.strip():
                warnings.append(
                    Warning(
                        page=page.page,
                        code="VISION_EMPTY_BLOCK",
                        message=f"扫描页 {block.type} 块没有可用文字，已丢弃",
                    )
                )
                continue
        elif block.type == "list":
            if not any(item.strip() for item in block.items):
                warnings.append(
                    Warning(
                        page=page.page,
                        code="VISION_EMPTY_BLOCK",
                        message="扫描页 list 块没有条目，已丢弃",
                    )
                )
                continue
        kept.append(block)
    page.blocks = kept


def _from_transcription_page(page: PageResult) -> PageResult:
    """Plan B 转写阶段不产出标题：模型若仍输出 heading，一律按正文保留。"""
    blocks = []
    for block in page.blocks:
        if isinstance(block, HeadingBlock):
            blocks.append(
                ParagraphBlock(
                    id=block.id,
                    type="paragraph",
                    text=block.text,
                    runs=block.runs,
                    style=block.style,
                    source=block.source,
                )
            )
        else:
            blocks.append(block)
    page.blocks = blocks
    return page


def fix_table_continuation_marks(page: PageResult, warnings: List[Warning]) -> None:
    """修正模型误标的跨页表格标记。

    表格跨页必然在页面底部被截断。标记 ``continues_following_page=True``
    的表格若不是该页最后一个内容块（后面还有正文/标题等），该标记必然
    是模型幻觉：保留它会污染跨页上下文，让下一页误报
    ``TABLE_CONTINUATION_MISSING`` 并阻止无意义的合并。
    """
    last_content = -1
    for index in range(len(page.blocks) - 1, -1, -1):
        if page.blocks[index].type != "page_break":
            last_content = index
            break
    if last_content < 0:
        return
    for index, block in enumerate(page.blocks):
        if not isinstance(block, TableBlock):
            continue
        if not block.continues_following_page or index >= last_content:
            continue
        block.continues_following_page = False
        warnings.append(
            Warning(
                page=block.source.page if block.source else page.page,
                code="TABLE_CONTINUATION_MISPLACED",
                message=(
                    f"表格 {block.table_id or ''} 标记了跨页续接，"
                    "但其后面还有本页内容，已撤销跨页标记"
                ),
            )
        )
        log.info(
            "  第 {} 页表格 {} 不在页底，已撤销跨页续接标记",
            page.page,
            block.table_id or "?",
        )


class PageWorkflowMixin:
    """Page cache, model extraction and page-level fallback."""

    def _image_transcribe_only(self) -> bool:
        cfg = self.cfg
        if not bool(getattr(cfg, "image_heading_plan_b", False)):
            return False
        paths = cfg.all_input_paths
        return bool(paths) and all(is_image_path(path) for path in paths)

    def _page_fingerprint(self, page_mode: str, context: dict) -> dict:
        open_table = context.get("open_table") or {}
        return {
            "schema_version": SCHEMA_VERSION,
            "prompt_version": PROMPT_VERSION,
            "image_transcribe": self._image_transcribe_only(),
            "table_prompt_version": TABLE_PROMPT_VERSION,
            "layout_version": LAYOUT_VERSION,
            "model": self.cfg.model,
            "base_url": self.cfg.base_url or "",
            "mode": page_mode,
            "decompose": bool(self.cfg.decompose),
            "table_region_source": self.cfg.table_region_source,
            "max_tokens": self.cfg.max_tokens,
            "thinking_disabled": self.cfg.thinking_disabled,
            "batch_pages": list(context.get("batch_pages") or []),
            "context": {
                "heading_path": context.get("heading_path") or [],
                "previous_tail": context.get("previous_tail") or "",
                "next_head": context.get("next_head") or "",
                "open_table": {
                    "table_id": open_table.get("table_id"),
                    "column_count": open_table.get("column_count"),
                    "data_rows": open_table.get("data_rows"),
                    "signature": open_table.get("signature"),
                }
                if open_table
                else None,
            },
        }

    def _page_cache_key(
        self,
        page_no: int,
        rendered: RenderedPage,
        page_mode: str,
        context: dict,
    ) -> Optional[str]:
        try:
            return page_cache_key(
                page_no,
                rendered.image_path,
                self._page_fingerprint(page_mode, context),
            )
        except OSError as exc:
            log.warning("第 {} 页缓存键计算失败，将跳过页缓存: {}", page_no, exc)
            return None

    def _load_resume_page(
        self, path: Path, page_no: int, cache_key: Optional[str]
    ) -> Optional[PageResult]:
        try:
            raw = path.read_text(encoding="utf-8")
            payload = json.loads(raw)
        except (OSError, ValueError, RecursionError) as exc:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CACHE_INVALID",
                    message=f"断点页面 JSON 无法读取，将重新抽取: {exc}",
                )
            )
            return None
        if not isinstance(payload, dict):
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CACHE_INVALID",
                    message="断点页面 JSON 顶层不是对象，将重新抽取",
                )
            )
            return None
        if payload.get("_fallback"):
            log.info("  上次第 {} 页为降级结果，本次重新抽取", page_no)
            return None

        try:
            page = load_page_result(raw, page_no)
        except SchemaValidationError as exc:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CACHE_INVALID",
                    message=str(exc),
                )
            )
            return None

        if page.page_notes and page.page_notes.startswith("extraction failed"):
            log.info("  上次第 {} 页抽取失败，本次重新抽取", page_no)
            return None

        stored_key = payload.get("_cache_key")
        if cache_key:
            if stored_key and stored_key != cache_key:
                self.warnings.append(
                    Warning(
                        page=page_no,
                        code="PAGE_CACHE_STALE",
                        message="断点页面 JSON 与当前模型/模式/提示词不匹配，已忽略该页面 JSON",
                    )
                )
                return None
            if not stored_key:
                self.warnings.append(
                    Warning(
                        page=page_no,
                        code="PAGE_CACHE_KEY_MISSING",
                        message="旧版断点页面 JSON 缺少缓存键，已按 --resume 信任",
                    )
                )
        return page

    def _parse_page_json(self, raw: str, page_no: int) -> PageResult:
        assert self.client is not None
        try:
            return parse_page_result(raw, page_no)
        except SchemaValidationError as exc:
            log.warning("  第 {} 页 JSON 校验失败，尝试修复：{}", page_no, exc)
            repaired = self.client.repair_json(raw, str(exc), page_no=page_no)
            return parse_page_result(repaired, page_no)

    def _extract_page(
        self,
        page_no: int,
        page_mode: str,
        layout: PageLayout,
        image_path: Path,
        context: dict,
    ) -> PageResult:
        assert self.client is not None
        transcribe_only = self._image_transcribe_only()
        prompt = build_page_prompt(
            page_no,
            page_mode,
            layout,
            context,
            decompose=self.cfg.decompose,
            transcribe_only=transcribe_only,
        )
        raw = self.client.extract_page(prompt, [image_path], page_no=page_no)
        page = self._parse_page_json(raw, page_no)
        if transcribe_only:
            page = _from_transcription_page(page)

        if page_mode == "vision":
            page = self._apply_vision_checks(
                page_no,
                prompt,
                image_path,
                page,
                layout,
                transcribe_only=transcribe_only,
            )

        page.mode = page_mode
        return page

    def _apply_vision_checks(
        self,
        page_no: int,
        prompt: str,
        image_path: Path,
        page: PageResult,
        layout: PageLayout,
        *,
        transcribe_only: bool = False,
    ) -> PageResult:
        assert self.client is not None
        full_page_image = layout.full_page_image
        _drop_vision_page_numbers(page)
        issues = _vision_block_issues(
            page, full_page_image=full_page_image
        )
        if not issues:
            if full_page_image:
                _resolve_full_page_figures(page, self.warnings)
            return page
        log.warning(
            "  第 {} 页扫描转写缺少文字，重新抽取：{}",
            page_no,
            "；".join(issues[:3]),
        )
        self.stats.page_model_calls += 1
        retry_rules = (
            _VISION_TRANSCRIBE_RETRY_RULES
            if transcribe_only
            else _VISION_RETRY_RULES
        )
        retry_prompt = prompt + "\n\n" + retry_rules
        raw = self.client.extract_page(
            retry_prompt, [image_path], page_no=page_no
        )
        page = self._parse_page_json(raw, page_no)
        if transcribe_only:
            page = _from_transcription_page(page)
        _drop_vision_page_numbers(page)
        issues = _vision_block_issues(
            page, full_page_image=full_page_image
        )
        if issues:
            _ensure_ordered_list_markers(page, self.warnings)
            issues = _vision_block_issues(
                page, full_page_image=full_page_image
            )
        if issues:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="VISION_INCOMPLETE",
                    message="扫描页转写仍不完整：" + "；".join(issues[:3]),
                )
            )
            _drop_empty_blocks(page, self.warnings)
        if full_page_image:
            _resolve_full_page_figures(page, self.warnings)
        return page

    def _extract_batch(self, items: List[dict]) -> Dict[int, PageResult]:
        """Extract several consecutive same-mode pages in one model call."""
        assert self.client is not None
        transcribe_only = self._image_transcribe_only()
        prompt = build_pages_prompt(
            [
                {
                    "page_no": item["page_no"],
                    "mode": item["mode"],
                    "layout": item["layout"],
                    "context": item["context"],
                }
                for item in items
            ],
            decompose=self.cfg.decompose,
            transcribe_only=transcribe_only,
        )
        page_nos = [item["page_no"] for item in items]
        raw = self.client.extract_pages(
            prompt,
            [item["image_path"] for item in items],
            page_nos=page_nos,
        )
        try:
            pages = parse_pages_result(raw, page_nos)
        except SchemaValidationError as exc:
            log.warning(
                "  批次第 {} 页 JSON 校验失败，尝试修复：{}",
                "-".join(str(no) for no in page_nos),
                exc,
            )
            repaired = self.client.repair_json(
                raw, str(exc), page_no=page_nos[0]
            )
            pages = parse_pages_result(repaired, page_nos)

        for item in items:
            page_no = item["page_no"]
            page = pages[page_no]
            if transcribe_only:
                page = _from_transcription_page(page)
                pages[page_no] = page
            if item["mode"] == "vision":
                prompt_single = build_page_prompt(
                    page_no,
                    item["mode"],
                    item["layout"],
                    item["context"],
                    decompose=self.cfg.decompose,
                    transcribe_only=transcribe_only,
                )
                page = self._apply_vision_checks(
                    page_no,
                    prompt_single,
                    item["image_path"],
                    page,
                    item["layout"],
                    transcribe_only=transcribe_only,
                )
                pages[page_no] = page
            page.mode = item["mode"]
        return pages

    def _code_fallback_page(
        self, item, exc: Exception
    ) -> Optional[PageResult]:
        page_no = item.plan.page_no
        layout = item.plan.layout
        if not layout.has_text_layer or not layout.text_candidates:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CODE_FALLBACK_EMPTY",
                    message="页面没有可用文字层，代码识别不可用，改为插入原页图",
                )
            )
            return None
        try:
            page = build_code_page(self.doc[page_no - 1], page_no, layout)
        except Exception as fallback_exc:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CODE_FALLBACK_FAILED",
                    message=f"代码识别失败，改为插入原页图: {fallback_exc}",
                )
            )
            return None
        if page is None or not page.blocks:
            self.warnings.append(
                Warning(
                    page=page_no,
                    code="PAGE_CODE_FALLBACK_EMPTY",
                    message="代码识别没有生成有效内容，改为插入原页图",
                )
            )
            return None

        self.stats.page_code_fallbacks += 1
        self.warnings.append(
            Warning(
                page=page_no,
                code="PAGE_CODE_FALLBACK",
                message=f"模型解析失败，已改用代码识别文字层：{exc}",
            )
        )
        return page

    def _fallback_page(
        self,
        page_no: int,
        page_mode: str,
        rendered: RenderedPage,
        exc: Exception,
    ) -> PageResult:
        if self.cfg.on_page_error == "placeholder":
            block = ParagraphBlock(
                type="paragraph",
                text=f"【第 {page_no} 页解析失败：{exc}】",
                source=SourceRef(page=page_no),
            )
        else:
            block = FigureBlock(
                type="figure",
                image_id=f"page-p{page_no}",
                image_path=str(rendered.image_path),
                caption=f"第 {page_no} 页（自动解析失败，保留原页图）",
                source=SourceRef(page=page_no),
            )
        return PageResult(
            page=page_no,
            mode=page_mode,
            blocks=[block],
            page_notes=f"extraction failed: {exc}",
        )
