from __future__ import annotations

from html.parser import HTMLParser
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

from ..xmlutil import XML_SPACE, w
from ._common import clean_text

_MAX_SPAN = 100


class TableHtmlError(ValueError):
    """模型输出的表格 HTML 无法确定性转换为原生 w:tbl。"""


def parse_table_html(html_text: str) -> List[List[Dict[str, Any]]]:
    parser = _TableHtmlParser()
    try:
        parser.feed(html_text or "")
        parser.close()
    except TableHtmlError:
        raise
    except Exception as exc:
        raise TableHtmlError(f"表格 HTML 解析失败: {exc}") from exc
    if not parser.saw_table:
        raise TableHtmlError("缺少 <table> 标签")
    if parser.depth != 0:
        raise TableHtmlError("表格 HTML 标签未闭合")
    rows = []
    for row in parser.rows:
        cells = [
            {
                "text": clean_text("".join(cell["parts"]))
                .replace("\r\n", "\n")
                .replace("\r", "\n"),
                "colspan": int(cell["colspan"]),
                "rowspan": int(cell["rowspan"]),
            }
            for cell in row
        ]
        if cells:
            rows.append(cells)
    if not rows:
        raise TableHtmlError("表格 HTML 中没有有效行")
    return rows


def table_html_to_ooxml(html_text: str) -> etree._Element:
    """将无嵌套 HTML 表格确定性转换为带 colspan/rowspan 的原生 w:tbl。"""
    rows = parse_table_html(html_text)
    row_count = len(rows)
    covered: Dict[Tuple[int, int], Tuple[int, int]] = {}
    origin_cells: Dict[Tuple[int, int], Dict[str, Any]] = {}
    max_cols = 0

    for row_index, row in enumerate(rows):
        column = 0
        for cell in row:
            while (row_index, column) in covered:
                column += 1
            colspan = max(1, min(int(cell["colspan"]), _MAX_SPAN))
            rowspan = max(
                1, min(int(cell["rowspan"]), _MAX_SPAN, row_count - row_index)
            )
            for dr in range(rowspan):
                for dc in range(colspan):
                    key = (row_index + dr, column + dc)
                    if key in covered:
                        raise TableHtmlError("表格单元格跨度重叠")
                    covered[key] = (row_index, column)
            origin_cells[(row_index, column)] = {
                "text": str(cell["text"]),
                "colspan": colspan,
                "rowspan": rowspan,
            }
            column += colspan
            max_cols = max(max_cols, column)
    for _r, column in covered:
        max_cols = max(max_cols, column + 1)
    if max_cols <= 0:
        raise TableHtmlError("表格 HTML 没有列")

    table = etree.Element(w("tbl"))
    table_width = etree.SubElement(
        etree.SubElement(table, w("tblPr")), w("tblW")
    )
    table_width.set(w("w"), "0")
    table_width.set(w("type"), "auto")
    grid = etree.SubElement(table, w("tblGrid"))
    for _ in range(max_cols):
        etree.SubElement(grid, w("gridCol")).set(w("w"), "2400")

    for row_index in range(row_count):
        tr = etree.SubElement(table, w("tr"))
        column = 0
        while column < max_cols:
            origin = covered.get((row_index, column))
            if origin is None:
                tr.append(_make_tc(""))
                column += 1
                continue
            info = origin_cells[origin]
            colspan = int(info["colspan"])
            if origin == (row_index, column):
                vmerge = "restart" if int(info["rowspan"]) > 1 else None
                tr.append(
                    _make_tc(str(info["text"]), colspan=colspan, vmerge=vmerge)
                )
            else:
                tr.append(_make_tc("", colspan=colspan, vmerge="continue"))
            column += colspan
    return table


def _parse_span(raw: Any) -> int:
    try:
        value = int(str(raw).strip())
    except (TypeError, ValueError):
        return 1
    return max(1, min(value, _MAX_SPAN))


class _TableHtmlParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.depth = 0
        self.saw_table = False
        self.rows: List[List[Dict[str, Any]]] = []
        self.current_row: Optional[List[Dict[str, Any]]] = None
        self.current_cell: Optional[Dict[str, Any]] = None

    def _line_break(self) -> None:
        if self.current_cell is not None:
            parts = self.current_cell["parts"]
            if parts and not "".join(parts).endswith("\n"):
                parts.append("\n")

    def handle_starttag(
        self, tag: str, attrs: List[Tuple[str, Optional[str]]]
    ) -> None:
        name = tag.lower()
        if name == "table":
            if self.depth >= 1:
                raise TableHtmlError("不支持嵌套表格 HTML")
            self.depth += 1
            self.saw_table = True
            return
        if self.depth != 1:
            return
        if name == "tr":
            self.current_cell = None
            self.current_row = []
            self.rows.append(self.current_row)
        elif name in ("td", "th"):
            if self.current_row is None:
                self.current_row = []
                self.rows.append(self.current_row)
            attr_map = {str(key).lower(): value for key, value in attrs}
            cell = {
                "parts": [],
                "colspan": _parse_span(attr_map.get("colspan")),
                "rowspan": _parse_span(attr_map.get("rowspan")),
            }
            self.current_row.append(cell)
            self.current_cell = cell
        elif name == "br":
            if self.current_cell is not None:
                self.current_cell["parts"].append("\n")
        elif name in ("p", "div", "li"):
            self._line_break()

    def handle_endtag(self, tag: str) -> None:
        name = tag.lower()
        if name == "table":
            self.depth = max(0, self.depth - 1)
            self.current_cell = self.current_row = None
        elif self.depth == 1:
            if name in ("td", "th"):
                self.current_cell = None
            elif name == "tr":
                self.current_cell = self.current_row = None
            elif name in ("p", "div", "li"):
                self._line_break()

    def handle_data(self, data: str) -> None:
        if self.depth == 1 and self.current_cell is not None:
            self.current_cell["parts"].append(data)


def _paragraph_with_text(text: str) -> etree._Element:
    paragraph = etree.Element(w("p"))
    run = etree.SubElement(paragraph, w("r"))
    for index, line in enumerate(text.split("\n")):
        if index:
            etree.SubElement(run, w("br"))
        node = etree.SubElement(run, w("t"))
        if line[:1].isspace() or line[-1:].isspace():
            node.set(XML_SPACE, "preserve")
        node.text = line
    return paragraph


def _cell_paragraphs(text: str) -> List[etree._Element]:
    content_lines = [line.strip() for line in text.split("\n") if line.strip()]
    if not content_lines:
        return [etree.Element(w("p"))]
    return [_paragraph_with_text(line) for line in content_lines]


def _make_tc(
    text: str,
    *,
    colspan: int = 1,
    vmerge: Optional[str] = None,
) -> etree._Element:
    tc = etree.Element(w("tc"))
    if colspan > 1 or vmerge is not None:
        tcpr = etree.SubElement(tc, w("tcPr"))
        if colspan > 1:
            etree.SubElement(tcpr, w("gridSpan")).set(w("val"), str(colspan))
        if vmerge == "continue":
            etree.SubElement(tcpr, w("vMerge"))
        elif vmerge == "restart":
            etree.SubElement(tcpr, w("vMerge")).set(w("val"), "restart")
    if vmerge == "continue":
        etree.SubElement(tc, w("p"))
    else:
        for paragraph in _cell_paragraphs(text):
            tc.append(paragraph)
    return tc
