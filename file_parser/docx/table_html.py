from __future__ import annotations

from html import escape
from typing import Callable, Dict, Iterator, List, Optional

from lxml import etree

from ..xmlutil import local_name, w
from ._common import choose_alternate, clean_text


def table_to_html(
    table: etree._Element,
    *,
    image_renderer: Optional[ImageRenderer] = None,
) -> str:
    rows = [
        child for child in _iter_block_children(table) if child.tag == w("tr")
    ]
    parsed_rows = [_row_cells(row) for row in rows]
    active: Dict[int, Dict[str, object]] = {}

    for cells in parsed_rows:
        _expand_hmerge_spans(cells)
        touched = set()
        for cell in cells:
            if cell["skip"]:
                continue
            column = int(cell["col"])
            span = int(cell["span"])
            columns = range(column, column + span)
            touched.update(columns)
            vmerge = cell["vmerge"]
            if (
                vmerge == "continue"
                and column in active
                and active[column]["span"] == span
            ):
                active[column]["rowspan"] = int(active[column]["rowspan"]) + 1
                cell["skip"] = True
                continue
            if vmerge == "restart":
                for col in columns:
                    active[col] = cell
            else:
                for col in columns:
                    active.pop(col, None)
        for col in list(active):
            if col not in touched:
                del active[col]

    row_parts: List[str] = []
    for cells in parsed_rows:
        cell_parts: List[str] = []
        for cell in cells:
            if cell["skip"]:
                continue
            attrs = ""
            span = int(cell["span"])
            rowspan = int(cell["rowspan"])
            if span > 1:
                attrs += f' colspan="{span}"'
            if rowspan > 1:
                attrs += f' rowspan="{rowspan}"'
            content = _cell_html(cell["element"], image_renderer)
            cell_parts.append(f"<td{attrs}>{content}</td>")
        row_parts.append("<tr>" + "".join(cell_parts) + "</tr>")
    return "<table>" + "".join(row_parts) + "</table>"


def table_html_stats(table: etree._Element) -> tuple[int, int]:
    rows = [
        child for child in _iter_block_children(table) if child.tag == w("tr")
    ]
    column_count = max(
        (sum(int(cell["span"]) for cell in _row_cells(row)) for row in rows),
        default=0,
    )
    return len(rows), column_count


ImageRenderer = Callable[[etree._Element], List[str]]


def _iter_block_children(container: etree._Element) -> Iterator[etree._Element]:
    for child in container:
        if not isinstance(child.tag, str):
            continue
        if child.tag == w("sdt"):
            content = child.find(w("sdtContent"))
            if content is not None:
                yield from _iter_block_children(content)
        elif child.tag == w("customXml"):
            yield from _iter_block_children(child)
        else:
            yield child


def _escape_text(text: str) -> str:
    normalized = clean_text(text).replace("\r\n", "\n").replace("\r", "\n")
    return escape(normalized, quote=False).replace("\n", "<br/>")


def _paragraph_html(
    paragraph: etree._Element,
    image_renderer: Optional[ImageRenderer] = None,
) -> str:
    pieces: List[str] = []

    def walk(node: etree._Element) -> None:
        for child in node:
            if not isinstance(child.tag, str):
                continue
            tag = child.tag
            if tag == w("tbl"):
                continue
            if image_renderer is not None:
                if tag in (w("drawing"), w("pict")):
                    rendered = image_renderer(child)
                    if rendered:
                        pieces.extend(rendered)
                        continue
                elif local_name(tag) == "AlternateContent":
                    chosen = choose_alternate(child)
                    if chosen is not None:
                        walk(chosen)
                    continue
            if tag == w("t"):
                pieces.append(_escape_text(child.text or ""))
            elif tag == w("tab"):
                pieces.append("\t")
            elif tag in (w("br"), w("cr")):
                pieces.append("<br/>")
            else:
                walk(child)

    walk(paragraph)
    return "".join(pieces)


def _cell_html(
    cell: etree._Element,
    image_renderer: Optional[ImageRenderer] = None,
) -> str:
    pieces: List[str] = []
    previous_kind: Optional[str] = None

    for child in _iter_block_children(cell):
        if child.tag == w("p"):
            kind, value = "text", _paragraph_html(child, image_renderer)
        elif child.tag == w("tbl"):
            kind = "table"
            value = table_to_html(child, image_renderer=image_renderer)
        else:
            continue
        if not value:
            continue
        if kind == "text" and previous_kind == "text":
            pieces.append("<br/>")
        pieces.append(value)
        previous_kind = kind
    return "".join(pieces)


def _int_attr(element: Optional[etree._Element], default: int = 1) -> int:
    if element is None:
        return default
    try:
        return max(1, int(element.get(w("val"), str(default))))
    except (TypeError, ValueError):
        return default


def _merge_value(element: Optional[etree._Element]) -> Optional[str]:
    if element is None:
        return None
    raw = element.get(w("val"))
    if raw is None or not raw.strip():
        return "continue"
    value = raw.strip().lower()
    if value in ("restart", "continue"):
        return value
    return None


def _cell_has_meaningful_content(cell: etree._Element) -> bool:
    for node in cell.iter():
        if not isinstance(node.tag, str):
            continue
        if node.tag == w("tbl"):
            return True
        if node.tag == w("t") and (node.text or "").strip():
            return True
        if local_name(node.tag) in (
            "drawing", "pict", "object", "oMath", "oMathPara", "instrText",
        ):
            return True
    return False


def _expand_hmerge_spans(cells: List[Dict[str, object]]) -> None:
    for index, cell in enumerate(cells):
        if cell["hmerge"] != "restart":
            continue
        cursor = index + 1
        extra_span = 0
        while cursor < len(cells) and cells[cursor]["hmerge"] == "continue":
            continuation = cells[cursor]
            if _cell_has_meaningful_content(continuation["element"]):
                break
            extra_span += int(continuation["span"])
            continuation["skip"] = True
            cursor += 1
        if extra_span:
            cell["span"] = int(cell["span"]) + extra_span


def _row_cells(row: etree._Element) -> List[Dict[str, object]]:
    cells: List[Dict[str, object]] = []
    column = 0
    for child in _iter_block_children(row):
        if child.tag != w("tc"):
            continue
        tcpr = child.find(w("tcPr"))
        span = 1
        vmerge: Optional[str] = None
        hmerge: Optional[str] = None
        if tcpr is not None:
            span = _int_attr(tcpr.find(w("gridSpan")), 1)
            vmerge = _merge_value(tcpr.find(w("vMerge")))
            hmerge = _merge_value(tcpr.find(w("hMerge")))
        cells.append(
            {
                "element": child,
                "col": column,
                "span": span,
                "vmerge": vmerge,
                "hmerge": hmerge,
                "skip": False,
                "rowspan": 1,
            }
        )
        column += span
    return cells
