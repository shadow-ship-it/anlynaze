from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Sequence

from doc2llm.config import Config
from doc2llm.document.headings import (
    apply_toc_levels,
    demote_deep_headings,
    fuse_heading_levels,
)
from doc2llm.llm_client.prompts import FIGURE_PROMPT_VERSION, PROMPT_VERSION
from doc2llm.pdf2img.toc import TocEntry
from doc2llm.schema import (
    Block,
    Document,
    DocumentMeta,
    FigureBlock,
    PageResult,
    ParagraphBlock,
    TableBlock,
    Warning,
)
from doc2llm.tables import analyze_table_html, layout_grid, merge_cross_page_tables
from doc2llm.tables.parser import TableParseError

_CAPTION_NUMBER_RE = re.compile(
    r"^\s*(?:图|figure|fig\.?)\s*\d+\s*[：:、.\-—]?\s*", re.IGNORECASE
)
_SENTENCE_RE = re.compile(r"[。！？!?]")
_CJK_RE = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
_TERMINAL_CHARS = set("。！？!?；;.")
_CLOSING_CHARS = set("”’\"'」』）》】)]")
_NO_SPACE_BEFORE = set("，。；：！？、）》」』”’,.;:!?%)]}")
_SIZE_TOLERANCE_PT = 1.5


def _paragraph_text(block: ParagraphBlock) -> str:
    text = (block.text or "").strip()
    if not text and block.runs:
        text = "".join(run.text for run in block.runs).strip()
    return text


def _last_content_char(text: str) -> str:
    stripped = text.rstrip()
    while stripped and stripped[-1] in _CLOSING_CHARS:
        stripped = stripped[:-1].rstrip()
    return stripped[-1] if stripped else ""


def _run_size(run) -> Optional[float]:
    if run.text.strip() and run.size_pt and run.size_pt > 0:
        return float(run.size_pt)
    return None


def _first_run_size(block: ParagraphBlock) -> Optional[float]:
    for run in block.runs:
        size = _run_size(run)
        if size is not None:
            return size
    return None


def _last_run_size(block: ParagraphBlock) -> Optional[float]:
    for run in reversed(block.runs):
        size = _run_size(run)
        if size is not None:
            return size
    return None


def _join_separator(left: str, right: str) -> str:
    if not left or not right:
        return ""
    if left[-1].isspace() or right[0].isspace():
        return ""
    if _CJK_RE.match(left[-1]) or _CJK_RE.match(right[0]):
        return ""
    if right[0] in _NO_SPACE_BEFORE:
        return ""
    return " "


def _join_paragraph_text(left: str, right: str) -> str:
    left = left.rstrip()
    right = right.lstrip()
    if not left:
        return right
    if not right:
        return left
    if left.endswith("-") and right[0].islower():
        return left[:-1] + right
    return left + _join_separator(left, right) + right


def _can_merge_paragraphs(
    previous: ParagraphBlock,
    following: ParagraphBlock,
    *,
    explicit: bool = False,
) -> bool:
    previous_text = _paragraph_text(previous)
    following_text = _paragraph_text(following)
    if not previous_text or not following_text:
        return False
    if explicit:
        return True
    if _last_content_char(previous_text) in _TERMINAL_CHARS:
        return False
    previous_size = _last_run_size(previous)
    following_size = _first_run_size(following)
    if (
        previous_size is not None
        and following_size is not None
        and abs(previous_size - following_size) > _SIZE_TOLERANCE_PT
    ):
        return False
    return True


def _merge_paragraphs(previous: ParagraphBlock, following: ParagraphBlock) -> None:
    previous_text = _paragraph_text(previous)
    following_text = _paragraph_text(following)
    joined = _join_paragraph_text(previous_text, following_text)

    if previous.runs and following.runs:
        merged_runs = list(previous.runs)
        hyphen_join = previous_text.endswith("-") and following_text[0].islower()
        if hyphen_join:
            for run in reversed(merged_runs):
                if run.text:
                    run.text = run.text[:-1]
                    break
            previous_text = previous_text[:-1]
        separator = "" if hyphen_join else _join_separator(
            previous_text, following_text
        )
        if separator and merged_runs:
            merged_runs[-1].text += separator
        merged_runs.extend(following.runs)
        previous.runs = merged_runs
    else:
        previous.runs = []

    previous.text = joined


def merge_cross_page_paragraphs(
    results: List[PageResult], warnings: List[Warning]
) -> List[PageResult]:
    """Join a paragraph split by a page boundary when style and punctuation agree."""
    for index in range(len(results) - 1):
        current = results[index]
        following = results[index + 1]
        if following.page != current.page + 1:
            continue
        if not current.blocks or not following.blocks:
            continue
        previous_block = current.blocks[-1]
        following_block = following.blocks[0]
        if not isinstance(previous_block, ParagraphBlock):
            continue
        if not isinstance(following_block, ParagraphBlock):
            continue
        explicit = bool(
            previous_block.continues_following_page
            or following_block.continued_from_previous
        )
        if not _can_merge_paragraphs(previous_block, following_block, explicit=explicit):
            continue
        _merge_paragraphs(previous_block, following_block)
        previous_block.continues_following_page = False
        following_block.continued_from_previous = False
        del following.blocks[0]
        warnings.append(
            Warning(
                page=following.page,
                code="PARAGRAPH_MERGED_ACROSS_PAGES",
                message=(
                    f"第 {current.page} 页末尾段落与第 {following.page} 页开头段落"
                    + (
                        "按模型标记的跨页续接合并"
                        if explicit
                        else "按未结束句和字号一致性合并"
                    )
                ),
            )
        )
    return results


def _clean_caption(text: Optional[str]) -> str:
    cleaned = _CAPTION_NUMBER_RE.sub("", text or "")
    cleaned = " ".join(cleaned.split())
    return cleaned[:80]


def _first_sentence(text: str) -> str:
    cleaned = " ".join((text or "").split())
    if not cleaned:
        return ""
    match = _SENTENCE_RE.search(cleaned)
    if match:
        cleaned = cleaned[: match.end()]
    return cleaned.rstrip("。；; ")[:60]


def build_document(
    results: List[PageResult],
    cfg: Config,
    warnings: List[Warning],
    page_count: int,
    toc_entries: Optional[Sequence[TocEntry]] = None,
    toc_pages: Optional[Sequence[int]] = None,
    *,
    fuse_headings: bool = True,
) -> Document:
    """Merge page IR, normalize tables, headings and figure text."""
    merge_cross_page_paragraphs(results, warnings)
    blocks: List[Block] = [block for page in results for block in page.blocks]
    blocks = merge_cross_page_tables(blocks, warnings)
    _normalize_tables(blocks, warnings)
    if fuse_headings:
        fuse_heading_levels(blocks, cfg.heading_level_strategy)
    if toc_entries:
        apply_toc_levels(blocks, toc_entries, toc_pages or (), warnings)
    demote_deep_headings(blocks, warnings)
    _apply_figure_texts(blocks, cfg.figure_text_mode)

    meta = DocumentMeta(
        source=cfg.pdf_path.name,
        page_count=page_count,
        model=cfg.model,
        mode=cfg.mode,
        created_at=datetime.now().astimezone().isoformat(timespec="seconds"),
        prompt_version=f"{PROMPT_VERSION}+{FIGURE_PROMPT_VERSION}",
        output=str(cfg.output_path) if cfg.output_path else None,
    )
    return Document(meta=meta, blocks=blocks, warnings=warnings)


def _apply_figure_texts(blocks: List[Block], figure_text_mode: str) -> None:
    figure_index = 0
    for block in blocks:
        if not isinstance(block, FigureBlock):
            continue
        if block.image_id.startswith("page-p"):
            continue
        if not block.image_path or not Path(block.image_path).is_file():
            continue
        figure_index += 1
        if not block.summary:
            block.caption = f"图 {figure_index}（自动摘要失败）"
            continue

        caption = _clean_caption(block.caption)
        if figure_text_mode == "paragraph":
            caption = caption or "图片"
        else:
            caption = caption or _first_sentence(block.summary)
        block.caption = (
            f"图 {figure_index}：{caption}" if caption else f"图 {figure_index}"
        )


def _normalize_tables(blocks: List[Block], warnings: List[Warning]) -> None:
    for block in blocks:
        if not isinstance(block, TableBlock):
            continue
        page = block.source.page if block.source else None
        try:
            normalized, node = analyze_table_html(block.html, block.header_rows)
            block.html = normalized
            block.caption = block.caption or node.caption
            notes = list(node.warnings)
            notes.extend(layout_grid(node).warnings)
        except TableParseError as exc:
            notes = [("TABLE_PARSE_FAILED", str(exc))]
        for code, message in notes:
            warnings.append(Warning(page=page, code=code, message=message))