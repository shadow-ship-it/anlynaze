from __future__ import annotations

import shutil
from html import escape
from pathlib import Path
from typing import Dict, Iterator, List, Optional

from lxml import etree

from .models import (
    DocxSolverError,
    NestedTableRecord,
    NestedTableReport,
    NestedTableResult,
)
from .ooxml import (
    XML_NS,
    inspect_package,
    parse_xml,
    rewrite_package,
    serialize_xml,
    w,
)

_XML_SPACE = f"{{{XML_NS}}}space"


def _iter_block_children(container: etree._Element) -> Iterator[etree._Element]:
    for child in container:
        if child.tag == w("sdt"):
            content = child.find(w("sdtContent"))
            if content is not None:
                yield from _iter_block_children(content)
        elif child.tag == w("customXml"):
            yield from _iter_block_children(child)
        else:
            yield child


def _escape_text(text: str) -> str:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return escape(normalized, quote=False).replace("\n", "<br/>")


def _paragraph_html(paragraph: etree._Element) -> str:
    pieces: List[str] = []

    def walk(node: etree._Element) -> None:
        for child in node:
            tag = child.tag
            if tag == w("tbl"):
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


def _cell_html(tc: etree._Element) -> str:
    pieces: List[str] = []
    previous_kind: Optional[str] = None

    def add(kind: str, value: str) -> None:
        nonlocal previous_kind
        if not value:
            return
        if kind == "text" and previous_kind == "text":
            pieces.append("<br/>")
        pieces.append(value)
        previous_kind = kind

    for child in _iter_block_children(tc):
        if child.tag == w("p"):
            add("text", _paragraph_html(child))
        elif child.tag == w("tbl"):
            add("table", _table_html(child))
    return "".join(pieces)


def _int_attr(element: Optional[etree._Element], default: int = 1) -> int:
    if element is None:
        return default
    try:
        return max(1, int(element.get(w("val"), str(default))))
    except (TypeError, ValueError):
        return default


def _row_cells(row: etree._Element) -> List[Dict[str, object]]:
    cells: List[Dict[str, object]] = []
    column = 0
    for child in _iter_block_children(row):
        if child.tag != w("tc"):
            continue
        tcpr = child.find(w("tcPr"))
        span = 1
        vmerge: Optional[str] = None
        if tcpr is not None:
            span = _int_attr(tcpr.find(w("gridSpan")), 1)
            vmerge_node = tcpr.find(w("vMerge"))
            if vmerge_node is not None:
                value = vmerge_node.get(w("val"))
                vmerge = "restart" if value == "restart" else "continue"
        cells.append(
            {
                "element": child,
                "col": column,
                "span": span,
                "vmerge": vmerge,
                "skip": False,
                "rowspan": 1,
            }
        )
        column += span
    return cells


def _table_html(table: etree._Element) -> str:
    rows = [
        child
        for child in _iter_block_children(table)
        if child.tag == w("tr")
    ]
    parsed_rows = [_row_cells(row) for row in rows]
    active: Dict[int, Dict[str, object]] = {}

    for cells in parsed_rows:
        touched = set()
        for cell in cells:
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
            content = _cell_html(cell["element"])  # type: ignore[arg-type]
            cell_parts.append(f"<td{attrs}>{content}</td>")
        row_parts.append("<tr>" + "".join(cell_parts) + "</tr>")
    return "<table>" + "".join(row_parts) + "</table>"


def _top_level_tables(root: etree._Element) -> List[etree._Element]:
    tables: List[etree._Element] = []
    for table in root.iter(w("tbl")):
        parent = table.getparent()
        nested = False
        while parent is not None:
            if parent.tag == w("tbl"):
                nested = True
                break
            parent = parent.getparent()
        if not nested:
            tables.append(table)
    return tables


def _html_paragraph(html_text: str) -> etree._Element:
    paragraph = etree.Element(w("p"))
    run = etree.SubElement(paragraph, w("r"))
    text_node = etree.SubElement(run, w("t"))
    if html_text[:1].isspace() or html_text[-1:].isspace():
        text_node.set(_XML_SPACE, "preserve")
    text_node.text = html_text
    return paragraph


def _table_stats(table: etree._Element) -> tuple[int, int]:
    rows = [
        child
        for child in _iter_block_children(table)
        if child.tag == w("tr")
    ]
    column_count = 0
    for row in rows:
        columns = sum(
            int(cell["span"]) for cell in _row_cells(row)
        )
        column_count = max(column_count, columns)
    return len(rows), column_count


def convert_nested_tables_to_html(
    source: Path,
    output: Optional[Path] = None,
    *,
    overwrite: bool = True,
) -> NestedTableResult:
    source = Path(source).expanduser()
    _names, parts = inspect_package(source)
    source = source.resolve()
    output = (
        Path(output).expanduser()
        if output is not None
        else source.with_name(source.stem + "_nested_tables_html.docx")
    ).resolve()
    if output.suffix.lower() != ".docx":
        raise DocxSolverError("输出路径必须以 .docx 结尾")
    if output.exists() and not overwrite:
        raise DocxSolverError(f"目标文件已存在: {output}")

    doc_root = parse_xml(parts["word/document.xml"], "word/document.xml")
    report = NestedTableReport()
    replacements: Dict[str, bytes] = {}

    top_tables = _top_level_tables(doc_root)
    report.tables_scanned = len(top_tables)
    for table_index, table in enumerate(top_tables, start=1):
        nested_count = sum(1 for _ in table.iter(w("tbl"))) - 1
        if nested_count <= 0:
            continue
        rows, columns = _table_stats(table)
        html_text = _table_html(table)
        parent = table.getparent()
        if parent is None:
            continue
        position = parent.index(table)
        parent.remove(table)
        parent.insert(position, _html_paragraph(html_text))
        report.converted.append(
            NestedTableRecord(
                table_index=table_index,
                rows=rows,
                columns=columns,
                nested_tables=nested_count,
                html_length=len(html_text),
            )
        )

    if report.converted:
        new_document = serialize_xml(doc_root)
        parse_xml(new_document, "word/document.xml")
        replacements["word/document.xml"] = new_document

    if replacements:
        rewrite_package(source, output, replacements)
    elif output != source:
        output.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, output)
    return NestedTableResult(source=source, output=output, report=report)
