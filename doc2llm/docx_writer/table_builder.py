from __future__ import annotations

from pathlib import Path
from typing import Dict, List, Optional, Sequence, Union

from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from doc2llm.docx_writer.styles import CONTENT_WIDTH_PT
from doc2llm.xml_text import sanitize_xml_text
from doc2llm.logger import get_logger
from doc2llm.schema import TableBlock
from doc2llm.tables.grid import GridLayout, layout_grid
from doc2llm.tables.parser import (
    CellImage,
    CellParagraph,
    InlineRun,
    TableNode,
    TableParseError,
    parse_table_html,
)

log = get_logger()

_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def build_table_block(
    container,
    block: TableBlock,
    available_pt: float = CONTENT_WIDTH_PT,
    image_paths: Optional[Dict[str, str]] = None,
) -> bool:
    """Build a native Word table from a TableBlock; returns False when unusable."""
    try:
        node = parse_table_html(
            sanitize_xml_text(block.html), header_rows=block.header_rows
        )
    except TableParseError as exc:
        log.warning("表格 {} HTML 解析失败: {}", block.table_id, exc)
        return False
    if not node.rows:
        log.warning("表格 {} 没有有效行，已跳过", block.table_id)
        return False
    resolved = block.images if image_paths is None else image_paths
    try:
        _build_table(container, node, available_pt, resolved)
    except Exception as exc:
        log.warning("表格 {} 构建 Word 表格失败: {}", block.table_id, exc)
        return False
    return True


def _build_table(
    container,
    node: TableNode,
    available_pt: float,
    image_paths: Optional[Dict[str, str]] = None,
):
    layout = layout_grid(node)
    if not layout.cells:
        return None

    table = container.add_table(rows=layout.n_rows, cols=layout.n_cols)
    table.style = "Table Grid"
    table.autofit = False
    widths = _estimate_widths(layout, available_pt)
    _apply_table_widths(table, widths)

    for placed in layout.cells:
        if placed.rowspan > 1 or placed.colspan > 1:
            target = table.cell(
                placed.row + placed.rowspan - 1,
                placed.col + placed.colspan - 1,
            )
            table.cell(placed.row, placed.col).merge(target)

    for placed in layout.cells:
        cell = table.cell(placed.row, placed.col)
        _trim_empty_paragraphs(cell)
        cell.width = Pt(sum(widths[placed.col : placed.col + placed.colspan]))
        _fill_cell(
            cell,
            placed.cell.items,
            sum(widths[placed.col : placed.col + placed.colspan]),
            image_paths,
        )

    header_rows = min(max(node.header_rows, 0), len(table.rows))
    for row in table.rows[:header_rows]:
        _mark_header_row(row)
    return table


def _estimate_widths(layout: GridLayout, available_pt: float) -> List[float]:
    weights = [1.0] * layout.n_cols
    for placed in layout.cells:
        units = _text_units(placed.cell.text())
        if any(isinstance(item, CellImage) for item in placed.cell.items):
            units += 10.0
        share = max(2.0, min(units, 80.0)) / placed.colspan
        for column in range(placed.col, placed.col + placed.colspan):
            weights[column] += share
    total = sum(weights) or 1.0
    return [available_pt * weight / total for weight in weights]


def _text_units(text: str) -> float:
    units = 0.0
    for char in text:
        if char.isspace():
            continue
        units += 2.0 if "\u2e80" <= char <= "\u9fff" else 1.0
    return units


def _apply_table_widths(table, widths: Sequence[float]) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(int(sum(widths) * 20)))

    existing = tbl_pr.find(qn("w:tblLayout"))
    if existing is not None:
        tbl_pr.remove(existing)
    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)

    for index, width in enumerate(widths):
        table.columns[index].width = Pt(width)
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            if index < len(widths):
                cell.width = Pt(widths[index])


def _mark_header_row(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is not None:
        return
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def _trim_empty_paragraphs(cell) -> None:
    for paragraph in list(cell.paragraphs)[1:]:
        if not paragraph.text and not paragraph.runs:
            paragraph._p.getparent().remove(paragraph._p)


def _fill_cell(
    cell,
    items: Sequence[Union[CellParagraph, CellImage, TableNode]],
    width_pt: float,
    image_paths: Optional[Dict[str, str]] = None,
) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    first = True
    for item in items:
        if isinstance(item, CellParagraph):
            paragraph = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            _format_paragraph(paragraph, item)
            continue

        if isinstance(item, CellImage):
            paragraph = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            _add_cell_image(paragraph, item, image_paths, width_pt)
            continue

        if first:
            default_paragraph = cell.paragraphs[0]
            if not default_paragraph.text and not default_paragraph.runs:
                default_paragraph._p.getparent().remove(default_paragraph._p)
            first = False
        nested = _build_table(cell, item, max(width_pt * 0.96, 20.0), image_paths)
        if nested is None:
            cell.add_paragraph()

    if first:
        _format_paragraph(cell.paragraphs[0], CellParagraph())


def _add_cell_image(
    paragraph,
    item: CellImage,
    image_paths: Optional[Dict[str, str]],
    width_pt: float,
) -> None:
    path = (image_paths or {}).get(item.image_id)
    if not path or not Path(path).is_file():
        log.warning("表格图片 {} 缺少本地文件，已跳过", item.image_id)
        return
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    width = Pt(max(8.0, width_pt - 6.0))
    try:
        paragraph.add_run().add_picture(str(path), width=width)
    except Exception as exc:
        log.warning("表格图片 {} 插入失败: {}", item.image_id, exc)


def _format_paragraph(paragraph, item: CellParagraph) -> None:
    alignment = _ALIGN_MAP.get(item.align or "")
    if alignment is not None:
        paragraph.alignment = alignment
    # 表格文字统一按正文格式：不套用列表/标题样式，字体继承 Normal（宋体 11）。
    for inline in item.runs:
        _add_inline_run(paragraph, inline)


def _add_inline_run(paragraph, inline: InlineRun) -> None:
    text = sanitize_xml_text(inline.text)
    if not text:
        return
    run = paragraph.add_run(text)
    if inline.subscript:
        run.font.subscript = True
    elif inline.superscript:
        run.font.superscript = True