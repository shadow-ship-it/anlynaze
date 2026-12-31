from __future__ import annotations

from dataclasses import dataclass
from html import escape
from typing import List, Optional, Sequence, Tuple

import pymupdf

from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import _display_bbox

log = get_logger()

BBox = Tuple[float, float, float, float]

_BOUNDARY_TOLERANCE_PT = 1.0
# 太小的 find_tables 区域多半是页眉线、装饰框或误检。
_MIN_WIDTH_PT = 40.0
_MIN_HEIGHT_PT = 20.0
_MIN_AREA_RATIO = 0.008


@dataclass(frozen=True)
class CodeTable:
    bbox: BBox
    html: str
    header_rows: int
    row_count: int
    col_count: int


def _boundaries(values: Sequence[float]) -> List[float]:
    result: List[float] = []
    for value in sorted(values):
        if not result or value - result[-1] > _BOUNDARY_TOLERANCE_PT:
            result.append(value)
    return result


def _span(start: float, end: float, boundaries: Sequence[float]) -> int:
    """Count the grid intervals a cell rect fully covers."""
    covered = 0
    for index in range(len(boundaries) - 1):
        low, high = boundaries[index], boundaries[index + 1]
        if (
            start <= low + _BOUNDARY_TOLERANCE_PT
            and end >= high - _BOUNDARY_TOLERANCE_PT
        ):
            covered += 1
    return max(covered, 1)


def _cell_text(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [" ".join(line.split()) for line in text.split("\n")]
    return "<br/>".join(escape(line) for line in lines if line)


def _build_html(
    cell_rows: Sequence[Sequence[Optional[Sequence[float]]]],
    text_rows: Sequence[Sequence[object]],
    col_bounds: Sequence[float],
    row_bounds: Sequence[float],
) -> str:
    body: List[str] = []
    for row_index, cells in enumerate(cell_rows):
        texts = text_rows[row_index] if row_index < len(text_rows) else []
        parts: List[str] = []
        for col_index, rect in enumerate(cells):
            if rect is None:
                continue
            x0, y0, x1, y1 = (float(value) for value in rect)
            colspan = _span(x0, x1, col_bounds)
            rowspan = _span(y0, y1, row_bounds)
            attrs = ""
            if colspan > 1:
                attrs += f' colspan="{colspan}"'
            if rowspan > 1:
                attrs += f' rowspan="{rowspan}"'
            tag = "th" if row_index == 0 else "td"
            text = _cell_text(
                texts[col_index] if col_index < len(texts) else None
            )
            parts.append(f"<{tag}{attrs}>{text}</{tag}>")
        body.append("<tr>" + "".join(parts) + "</tr>")
    return "<table>" + "".join(body) + "</table>"


def build_code_tables(pdf_page: pymupdf.Page, page_no: int) -> List[CodeTable]:
    """Rebuild ruled tables from the PDF text layer, keeping merged cells."""
    try:
        finder = pdf_page.find_tables()
    except Exception as exc:
        log.debug("第 {} 页代码表格检测失败: {}", page_no, exc)
        return []

    page_area = max(
        float(pdf_page.rect.width) * float(pdf_page.rect.height), 1.0
    )
    tables: List[CodeTable] = []
    for index, table in enumerate(getattr(finder, "tables", None) or [], start=1):
        try:
            cell_rows = [list(row.cells) for row in table.rows]
            text_rows = table.extract() or []
        except Exception as exc:
            log.debug("第 {} 页表格 {} 读取失败: {}", page_no, index, exc)
            continue
        rects = [rect for row in cell_rows for rect in row if rect is not None]
        if not rects:
            continue
        if not any(
            str(cell).strip()
            for row in text_rows
            for cell in row
            if cell is not None
        ):
            # 区域内没有文字层（扫描表格），代码只能给出空网格。
            continue
        try:
            bbox = _display_bbox(pdf_page, table.bbox)
        except Exception:
            continue
        width = bbox[2] - bbox[0]
        height = bbox[3] - bbox[1]
        if width < _MIN_WIDTH_PT or height < _MIN_HEIGHT_PT:
            continue
        if width * height / page_area < _MIN_AREA_RATIO:
            continue

        col_bounds = _boundaries(
            [float(rect[0]) for rect in rects] + [float(rect[2]) for rect in rects]
        )
        row_bounds = _boundaries(
            [float(rect[1]) for rect in rects] + [float(rect[3]) for rect in rects]
        )
        html = _build_html(cell_rows, text_rows, col_bounds, row_bounds)
        if "<td" not in html and "<th" not in html:
            continue
        tables.append(
            CodeTable(
                bbox=bbox,
                html=html,
                header_rows=1 if len(cell_rows) > 1 else 0,
                row_count=len(cell_rows),
                col_count=max(len(row) for row in cell_rows),
            )
        )
    return tables
