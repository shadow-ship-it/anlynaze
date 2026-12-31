from __future__ import annotations

from html import escape
from statistics import median
from typing import List, Optional, Tuple

import pymupdf

from doc2llm.document.alignment import (
    NUMBER_MARKER_RE as _NUMBER_MARKER_RE,
    _BULLET_MARKER_RE,
    build_runs,
)
from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import (
    PageLayout,
    TextCandidate,
    _center_in_regions,
    _display_bbox,
)
from doc2llm.schema import (
    FigureBlock,
    HeadingBlock,
    ListBlock,
    PageResult,
    ParagraphBlock,
    ParagraphStyle,
    SourceRef,
    TableBlock,
)

log = get_logger()

_HEADING_MAX_CHARS = 40
_HEADING_MIN_SIZE_DELTA_PT = 1.0
_TERMINAL_CHARS = set("。．.!?！？；;")
_MAX_CODE_HEADING_LEVEL = 3


def _compact(text: str) -> str:
    return " ".join((text or "").split())


def _candidate_lines(candidate: TextCandidate) -> List[str]:
    return [line.strip() for line in candidate.text.splitlines() if line.strip()]


def _body_size(candidates: List[TextCandidate]) -> float:
    sizes = [
        candidate.font_size
        for candidate in candidates
        if candidate.font_size > 0 and candidate.text.strip()
    ]
    return float(median(sizes)) if sizes else 0.0


def _is_heading(candidate: TextCandidate, body_size: float) -> bool:
    compact = _compact(candidate.text)
    if not compact or len(compact) > _HEADING_MAX_CHARS:
        return False
    if len(_candidate_lines(candidate)) != 1:
        return False
    if compact[-1] in _TERMINAL_CHARS:
        return False
    if _BULLET_MARKER_RE.match(compact):
        return False
    larger = (
        body_size > 0
        and candidate.font_size >= body_size + _HEADING_MIN_SIZE_DELTA_PT
    )
    if _NUMBER_MARKER_RE.match(compact):
        return larger
    return larger or candidate.bold


def _heading_levels(
    candidates: List[TextCandidate], body_size: float
) -> dict:
    sizes = sorted(
        {
            round(candidate.font_size, 2)
            for candidate in candidates
            if _is_heading(candidate, body_size)
        },
        reverse=True,
    )
    return {
        size: min(index + 1, _MAX_CODE_HEADING_LEVEL)
        for index, size in enumerate(sizes)
    }


def _is_centered(candidate: TextCandidate, layout: PageLayout) -> bool:
    if layout.width_pt <= 0:
        return False
    left, _, right, _ = candidate.bbox
    if (right - left) >= layout.width_pt * 0.8:
        return False
    center = (left + right) / 2
    return abs(center - layout.width_pt / 2) <= layout.width_pt * 0.08


def _list_block(candidate: TextCandidate, layout: PageLayout) -> Optional[ListBlock]:
    lines = _candidate_lines(candidate)
    if not lines:
        return None
    ordered = bool(_NUMBER_MARKER_RE.match(lines[0]))
    if not ordered and not _BULLET_MARKER_RE.match(lines[0]):
        return None

    items: List[str] = []
    for line in lines:
        if _NUMBER_MARKER_RE.match(line):
            items.append(line)
        elif _BULLET_MARKER_RE.match(line):
            text = _BULLET_MARKER_RE.sub("", line).strip()
            if text:
                items.append(text)
        elif items:
            items[-1] = f"{items[-1]} {line}"
        else:
            items.append(line)
    if not any(item.strip() for item in items):
        return None
    return ListBlock(
        type="list",
        ordered=ordered,
        items=items,
        source=SourceRef(
            page=layout.page,
            block_ids=[candidate.block_id],
            bbox=list(candidate.bbox),
        ),
    )


def _text_block(
    candidate: TextCandidate,
    layout: PageLayout,
    body_size: float,
    levels: dict,
):
    compact = _compact(candidate.text)
    if _is_heading(candidate, body_size):
        level = levels.get(round(candidate.font_size, 2), 1)
        runs = build_runs([candidate])
        style = ParagraphStyle(
            align="center" if _is_centered(candidate, layout) else None
        )
        return HeadingBlock(
            type="heading",
            level=level,
            text="".join(run.text for run in runs) or compact,
            runs=runs,
            style=style,
            source=SourceRef(
                page=layout.page,
                block_ids=[candidate.block_id],
                bbox=list(candidate.bbox),
            ),
        )

    list_block = _list_block(candidate, layout)
    if list_block is not None:
        return list_block

    runs = build_runs([candidate])
    return ParagraphBlock(
        type="paragraph",
        text="".join(run.text for run in runs) or compact,
        runs=runs,
        source=SourceRef(
            page=layout.page,
            block_ids=[candidate.block_id],
            bbox=list(candidate.bbox),
        ),
    )


def _table_html(rows: List[List[str]]) -> Tuple[str, int]:
    width = max((len(row) for row in rows), default=0)
    if width <= 0:
        return "", 0
    body: List[str] = []
    for index, row in enumerate(rows):
        padded = list(row) + [""] * (width - len(row))
        tag = "th" if index == 0 else "td"
        cells = "".join(
            f"<{tag}>{escape(cell)}</{tag}>" for cell in padded
        )
        body.append(f"<tr>{cells}</tr>")
    header_rows = 1 if len(rows) > 1 else 0
    return "<table>" + "".join(body) + "</table>", header_rows


def _code_tables(
    pdf_page: pymupdf.Page,
    page_no: int,
) -> Tuple[List[Tuple[float, float, TableBlock]], List[pymupdf.Rect]]:
    try:
        finder = pdf_page.find_tables()
    except Exception as exc:
        log.debug("第 {} 页规则表格检测失败，按纯文字降级: {}", page_no, exc)
        return [], []

    entries: List[Tuple[float, float, TableBlock]] = []
    regions: List[pymupdf.Rect] = []
    for index, table in enumerate(getattr(finder, "tables", None) or [], start=1):
        try:
            raw_rows = table.extract() or []
        except Exception as exc:
            log.debug("第 {} 页表格 {} 文本提取失败: {}", page_no, index, exc)
            continue
        rows = [
            [(" ".join(str(cell).split()) if cell is not None else "") for cell in row]
            for row in raw_rows
        ]
        rows = [row for row in rows if any(cell for cell in row)]
        html, header_rows = _table_html(rows)
        if not html:
            continue
        try:
            bbox = _display_bbox(pdf_page, table.bbox)
        except Exception:
            continue
        regions.append(pymupdf.Rect(bbox))
        entries.append(
            (
                bbox[1],
                bbox[0],
                TableBlock(
                    type="table",
                    table_id=f"code-t{page_no}-{index}",
                    html=html,
                    header_rows=header_rows,
                    source=SourceRef(page=page_no, bbox=list(bbox)),
                ),
            )
        )
    return entries, regions


def _figure_entries(
    layout: PageLayout,
    table_regions: List[pymupdf.Rect],
) -> List[Tuple[float, float, FigureBlock]]:
    entries: List[Tuple[float, float, FigureBlock]] = []
    for candidate in layout.image_candidates:
        if candidate.in_table:
            continue
        if _center_in_regions(candidate.bbox, table_regions):
            continue
        width = candidate.bbox[2] - candidate.bbox[0]
        entries.append(
            (
                candidate.bbox[1],
                candidate.bbox[0],
                FigureBlock(
                    type="figure",
                    image_id=candidate.image_id,
                    width_pt=round(width, 2) if width > 0 else None,
                    source=SourceRef(
                        page=layout.page,
                        bbox=[round(value, 2) for value in candidate.bbox],
                    ),
                ),
            )
        )
    return entries


def build_code_page(
    pdf_page: pymupdf.Page,
    page_no: int,
    layout: PageLayout,
) -> Optional[PageResult]:
    """Rebuild a page from the PDF text layer when model extraction fails.

    Returns ``None`` when the page has no usable text layer, so the caller can
    fall back to the original page image. Tables are only detected when they
    have ruling lines; borderless tables degrade to plain paragraphs.
    """
    if not layout.has_text_layer or not layout.text_candidates:
        return None

    body_size = _body_size(layout.text_candidates)
    levels = _heading_levels(layout.text_candidates, body_size)

    table_entries, table_regions = _code_tables(pdf_page, page_no)
    figure_entries = _figure_entries(layout, table_regions)
    entries: List[Tuple[float, float, object]] = list(table_entries)
    entries.extend(figure_entries)

    text_count = 0
    for candidate in layout.text_candidates:
        if _center_in_regions(candidate.bbox, table_regions):
            continue
        block = _text_block(candidate, layout, body_size, levels)
        entries.append((candidate.bbox[1], candidate.bbox[0], block))
        text_count += 1

    entries.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))
    blocks = [block for _, _, block in entries]
    if not blocks:
        return None
    log.info(
        "  第 {} 页代码识别：文字 {}，表格 {}，图片 {}",
        page_no,
        text_count,
        len(table_entries),
        len(figure_entries),
    )
    return PageResult(page=page_no, mode="hybrid", blocks=blocks)
