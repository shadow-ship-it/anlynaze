from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Union

from lxml import html as lxml_html

from doc2llm.xml_text import sanitize_xml_text

MAX_NESTING_DEPTH = 3
MAX_SPAN = 50
WARN_LIMIT = 20
MAX_TABLE_HTML_CHARS = 2_000_000
_MAX_DOM_DEPTH = 128
_MAX_LIST_DEPTH = 32

_ALLOWED_TAGS = {
    "table",
    "thead",
    "tbody",
    "tfoot",
    "tr",
    "th",
    "td",
    "caption",
    "p",
    "br",
    "ul",
    "ol",
    "li",
    "b",
    "strong",
    "i",
    "em",
    "u",
    "sup",
    "sub",
    "span",
    "img",
}
_DROP_TAGS = {
    "script",
    "style",
    "template",
    "iframe",
    "object",
    "embed",
    "link",
    "meta",
    "noscript",
    "colgroup",
    "col",
    "svg",
    "math",
}
_SPAN_TAGS = {"td", "th"}
_BOLD_TAGS = {"b", "strong"}
_ITALIC_TAGS = {"i", "em"}
_UNDERLINE_TAGS = {"u"}
_ALIGNS = {"left", "center", "right", "justify"}
_WS_RE = re.compile(r"[ \t\r\n\f\v]+")
_IMAGE_ID_RE = re.compile(r"^img-p\d+-\d+$")
# 候选块编号（layout 生成的 p7-11 形式）被模型误写进单元格时整段丢弃。
_BLOCK_ID_ONLY_RE = re.compile(r"^p\d{1,3}-\d{1,3}$")

WarningNote = Tuple[str, str]


class TableParseError(ValueError):
    pass


@dataclass
class InlineRun:
    text: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    superscript: bool = False
    subscript: bool = False


@dataclass
class CellParagraph:
    runs: List[InlineRun] = field(default_factory=list)
    align: Optional[str] = None
    list_style: Optional[str] = None
    level: int = 0


@dataclass
class CellImage:
    image_id: str


@dataclass
class TableCell:
    items: List[Union[CellParagraph, CellImage, "TableNode"]] = field(
        default_factory=list
    )
    rowspan: int = 1
    colspan: int = 1
    is_header: bool = False
    align: Optional[str] = None

    def text(self) -> str:
        parts: List[str] = []
        for item in self.items:
            if isinstance(item, CellParagraph):
                text = "".join(run.text for run in item.runs)
            elif isinstance(item, TableNode):
                text = item.text()
            else:
                continue
            if text.strip():
                parts.append(text)
        return "\n".join(parts)


@dataclass
class TableRow:
    cells: List[TableCell] = field(default_factory=list)


@dataclass
class TableNode:
    rows: List[TableRow] = field(default_factory=list)
    header_rows: int = 0
    caption: Optional[str] = None
    warnings: List[WarningNote] = field(default_factory=list)

    def text(self) -> str:
        return "\n".join(
            "\t".join(cell.text() for cell in row.cells) for row in self.rows
        )


def _warn(warnings: List[WarningNote], code: str, message: str) -> None:
    if len(warnings) >= WARN_LIMIT:
        return
    note = (code, message)
    if note not in warnings:
        warnings.append(note)


def _tag(element) -> str:
    return element.tag.lower() if isinstance(element.tag, str) else ""


def ensure_table_html_size(html: str) -> None:
    """Reject pathological table HTML before handing it to lxml."""
    if not isinstance(html, str) or len(html) > MAX_TABLE_HTML_CHARS:
        raise TableParseError(
            f"表格 HTML 超过上限 {MAX_TABLE_HTML_CHARS} 字符，已拒绝解析"
        )


def _clean_text(text: Optional[str]) -> str:
    return _WS_RE.sub(" ", text or "").strip()


def _clean_element(
    element, warnings: List[WarningNote], depth: int = 0
) -> None:
    tag = _tag(element)
    if tag in _DROP_TAGS:
        element.drop_tree()
        return

    if depth >= _MAX_DOM_DEPTH:
        _warn(
            warnings,
            "TABLE_NESTING_TRUNCATED",
            f"表格 HTML 嵌套超过 {_MAX_DOM_DEPTH} 层，已截断深层内容",
        )
        element.clear(keep_tail=True)
        return

    for child in list(element):
        _clean_element(child, warnings, depth + 1)

    if tag not in _ALLOWED_TAGS:
        _warn(warnings, "TABLE_TAG_DROPPED", f"表格中已移除非白名单标签 <{tag}>")
        element.drop_tag()
        return

    if tag == "img":
        src = str(element.get("src") or "").strip()
        if not _IMAGE_ID_RE.match(src):
            _warn(
                warnings,
                "TABLE_IMAGE_DROPPED",
                f"表格图片 src={src!r} 不是本页图片候选编号，已移除",
            )
            element.drop_tree()
            return

    for attribute in list(element.attrib):
        keep = (
            (tag == "table" and attribute == "data-caption")
            or (tag in _SPAN_TAGS and attribute in ("colspan", "rowspan", "align"))
            or (tag == "img" and attribute in ("src", "alt"))
        )
        if not keep:
            del element.attrib[attribute]
            _warn(
                warnings,
                "TABLE_ATTR_DROPPED",
                f"表格中已移除属性 {attribute}（<{tag}>）",
            )


def _normalize_span(
    element, attribute: str, warnings: List[WarningNote]
) -> None:
    raw = element.get(attribute)
    if raw is None:
        return
    try:
        value = int(str(raw).strip())
    except (TypeError, ValueError):
        value = 1
        _warn(warnings, "TABLE_INVALID_SPAN", f"非法 {attribute}={raw!r}，已按 1 处理")
    if value < 1:
        value = 1
        _warn(warnings, "TABLE_INVALID_SPAN", f"非法 {attribute}={raw!r}，已按 1 处理")
    elif value > MAX_SPAN:
        value = MAX_SPAN
        _warn(
            warnings,
            "TABLE_SPAN_TRUNCATED",
            f"{attribute}={raw!r} 超过上限，已截断为 {MAX_SPAN}",
        )
    if value == 1:
        element.attrib.pop(attribute, None)
    else:
        element.set(attribute, str(value))


def _normalize_attributes(table, warnings: List[WarningNote]) -> None:
    for element in table.iter():
        tag = _tag(element)
        if tag == "table":
            caption = element.get("data-caption")
            if caption is not None:
                element.set("data-caption", _clean_text(caption))
        if tag not in _SPAN_TAGS:
            continue
        _normalize_span(element, "colspan", warnings)
        _normalize_span(element, "rowspan", warnings)
        align = element.get("align")
        if align is not None:
            normalized = align.strip().lower()
            if normalized in _ALIGNS:
                element.set("align", normalized)
            else:
                element.attrib.pop("align", None)
                _warn(
                    warnings,
                    "TABLE_ATTR_DROPPED",
                    f"非法对齐方式 {align!r}，已移除",
                )


def _normalize_dom(html: str) -> Tuple[object, List[WarningNote]]:
    ensure_table_html_size(html)
    html = sanitize_xml_text(html)
    warnings: List[WarningNote] = []
    try:
        wrapper = lxml_html.fragment_fromstring(html, create_parent="div")
    except Exception as exc:
        raise TableParseError(f"表格 HTML 无法解析: {exc}") from exc

    table = next(wrapper.iter("table"), None)
    if table is None:
        raise TableParseError("表格 HTML 缺少 <table> 元素")

    for child in list(wrapper):
        _clean_element(child, warnings)

    table = next(wrapper.iter("table"), None)
    if table is None:
        raise TableParseError("表格 HTML 清理后不再包含 <table> 元素")
    _normalize_attributes(table, warnings)
    return table, warnings


def normalize_table_html(html: str) -> Tuple[str, List[WarningNote]]:
    table, warnings = _normalize_dom(html)
    return lxml_html.tostring(table, encoding="unicode"), warnings


def parse_table_dom(
    html: str,
    header_rows: Optional[int] = None,
    caption: Optional[str] = None,
) -> Tuple[object, TableNode]:
    """Sanitize and parse once, returning both the lxml table and the node.

    Callers that need the DOM (e.g. header HTML) and the parsed structure can
    avoid parsing the same table HTML twice.
    """
    table, warnings = _normalize_dom(html)
    node = _parse_table(table, 1, header_rows, caption, warnings)
    node.warnings = warnings
    return table, node


def analyze_table_html(
    html: str, header_rows: Optional[int] = None
) -> Tuple[str, TableNode]:
    """Sanitize and parse in one pass, returning HTML and structural warnings."""
    table, node = parse_table_dom(html, header_rows)
    normalized = lxml_html.tostring(table, encoding="unicode")
    return normalized, node


def top_rows(table) -> List:
    rows = []
    for row in table.iter("tr"):
        parent = row.getparent()
        while parent is not None and parent.tag != "table":
            parent = parent.getparent()
        if parent is table:
            rows.append(row)
    return rows


def direct_cells(row) -> List:
    return [child for child in row if _tag(child) in _SPAN_TAGS]


def _has_ancestor(element, tag: str, stop) -> bool:
    parent = element.getparent()
    while parent is not None and parent is not stop:
        if parent.tag == tag:
            return True
        parent = parent.getparent()
    return False


def _resolve_header_rows(table, rows: List, explicit: Optional[int]) -> int:
    if explicit is not None:
        return max(0, min(int(explicit), len(rows)))
    thead_rows = sum(
        1 for row in rows if _has_ancestor(row, "thead", table)
    )
    if thead_rows:
        return min(thead_rows, len(rows))
    count = 0
    for row in rows:
        cells = direct_cells(row)
        if cells and all(_tag(cell) == "th" for cell in cells):
            count += 1
        else:
            break
    return count


def _metadata_caption(table) -> Optional[str]:
    data_caption = _clean_text(table.get("data-caption"))
    if data_caption:
        return data_caption
    for child in table:
        if _tag(child) == "caption":
            text = _clean_text(" ".join(child.itertext()))
            if text:
                return text
    return None


def _text_of(element) -> str:
    return _clean_text(" ".join(element.itertext()))


def _int_attr(element, name: str) -> int:
    raw = element.get(name)
    try:
        value = int(str(raw).strip()) if raw is not None else 1
    except (TypeError, ValueError):
        return 1
    return max(1, min(value, MAX_SPAN))


def _parse_table(
    table,
    depth: int,
    header_rows: Optional[int],
    caption: Optional[str],
    warnings: List[WarningNote],
) -> TableNode:
    rows = top_rows(table)
    node = TableNode(
        header_rows=_resolve_header_rows(table, rows, header_rows),
        caption=(
            _clean_text(sanitize_xml_text(caption))
            if caption
            else _metadata_caption(table)
        ),
    )
    for row in rows:
        parsed = TableRow()
        for cell in direct_cells(row):
            parsed.cells.append(_parse_cell(cell, depth, warnings))
        if parsed.cells:
            node.rows.append(parsed)
    if not node.rows:
        _warn(warnings, "TABLE_EMPTY", "表格没有有效行")
    return node


def _parse_cell(cell, depth: int, warnings: List[WarningNote]) -> TableCell:
    is_header = _tag(cell) == "th"
    align = _clean_text(cell.get("align")).lower() or None
    if align is None and is_header:
        align = "center"
    items = _parse_cell_items(cell, depth, is_header, align, warnings)
    return TableCell(
        items=items,
        rowspan=_int_attr(cell, "rowspan"),
        colspan=_int_attr(cell, "colspan"),
        is_header=is_header,
        align=align,
    )


def _parse_cell_items(
    cell,
    depth: int,
    is_header: bool,
    align: Optional[str],
    warnings: List[WarningNote],
) -> List[Union[CellParagraph, CellImage, TableNode]]:
    items: List[Union[CellParagraph, CellImage, TableNode]] = []
    flow: List[Union[str, object]] = []

    def append_cell_paragraph(runs: List[InlineRun]) -> None:
        if not _has_text(runs):
            return
        # 模型偶尔把候选块编号（如 p7-11）整段写进单元格，直接丢弃。
        joined = "".join(run.text for run in runs).strip()
        if _BLOCK_ID_ONLY_RE.match(joined):
            return
        items.append(CellParagraph(runs=runs, align=align))

    def flush() -> None:
        if not flow:
            return
        append_cell_paragraph(_inline_runs(flow, base_bold=is_header))
        flow.clear()

    if cell.text:
        flow.append(cell.text)

    for child in cell:
        tag = _tag(child)
        if tag == "p":
            flush()
            append_cell_paragraph(_inline_runs([child], base_bold=is_header))
            for image in child.iter("img"):
                image_id = str(image.get("src") or "").strip()
                if _IMAGE_ID_RE.match(image_id):
                    items.append(CellImage(image_id=image_id))
        elif tag == "img":
            flush()
            image_id = str(child.get("src") or "").strip()
            if _IMAGE_ID_RE.match(image_id):
                items.append(CellImage(image_id=image_id))
        elif tag == "table":
            flush()
            if depth >= MAX_NESTING_DEPTH:
                _warn(
                    warnings,
                    "TABLE_NESTING_TRUNCATED",
                    f"嵌套表超过 {MAX_NESTING_DEPTH} 层，已拍平为文本",
                )
                text = _text_of(child)
                if text:
                    items.append(
                        CellParagraph(runs=[InlineRun(text=text)], align=align)
                    )
            else:
                items.append(_parse_table(child, depth + 1, None, None, warnings))
        elif tag in ("ul", "ol"):
            flush()
            _parse_list(child, 0, is_header, align, items, warnings)
        else:
            flow.append(child)
        if child.tail:
            flow.append(child.tail)

    flush()
    if not items:
        items.append(CellParagraph(runs=[], align=align))
    return items


def _parse_list(
    list_element,
    level: int,
    is_header: bool,
    align: Optional[str],
    items: List[Union[CellParagraph, CellImage, TableNode]],
    warnings: List[WarningNote],
    depth: int = 0,
) -> None:
    ordered = _tag(list_element) == "ol"
    style = "List Number" if ordered else "List Bullet"
    level = min(level, 2)
    if depth >= _MAX_LIST_DEPTH:
        text = _text_of(list_element)
        if text:
            items.append(
                CellParagraph(
                    runs=[InlineRun(text=text)],
                    align=align,
                    list_style=style,
                    level=level,
                )
            )
        return
    for item in list_element:
        if _tag(item) != "li":
            continue
        nodes: List[Union[str, object]] = []
        nested_lists = []
        if item.text:
            nodes.append(item.text)
        for child in item:
            tag = _tag(child)
            if tag in ("ul", "ol"):
                nested_lists.append(child)
            elif tag == "table":
                _warn(
                    warnings,
                    "TABLE_UNSUPPORTED_CONTENT",
                    "列表项中的嵌套表已拍平为文本",
                )
                text = _text_of(child)
                if text:
                    nodes.append(text)
            else:
                nodes.append(child)
            if child.tail:
                nodes.append(child.tail)
        runs = _inline_runs(nodes, base_bold=is_header)
        if _has_text(runs):
            items.append(
                CellParagraph(
                    runs=runs, align=align, list_style=style, level=level
                )
            )
        for nested in nested_lists:
            _parse_list(
                nested,
                level + 1,
                is_header,
                align,
                items,
                warnings,
                depth + 1,
            )


def _inline_runs(nodes, base_bold: bool = False) -> List[InlineRun]:
    runs: List[InlineRun] = []

    def add(text: str, bold, italic, underline, superscript, subscript) -> None:
        if text != "\n":
            text = _WS_RE.sub(" ", text or "")
        if not text:
            return
        if (
            runs
            and runs[-1].bold == bold
            and runs[-1].italic == italic
            and runs[-1].underline == underline
            and runs[-1].superscript == superscript
            and runs[-1].subscript == subscript
        ):
            runs[-1].text += text
            return
        runs.append(
            InlineRun(
                text=text,
                bold=bold,
                italic=italic,
                underline=underline,
                superscript=superscript,
                subscript=subscript,
            )
        )

    def walk(value, style, depth: int = 0) -> None:
        if isinstance(value, str):
            add(value, *style)
            return
        if depth >= _MAX_DOM_DEPTH:
            add(" ".join(value.itertext()), *style)
            return
        tag = _tag(value)
        bold, italic, underline, superscript, subscript = style
        if tag in _BOLD_TAGS:
            bold = True
        if tag in _ITALIC_TAGS:
            italic = True
        if tag in _UNDERLINE_TAGS:
            underline = True
        if tag == "sup":
            superscript = True
        if tag == "sub":
            subscript = True
        if tag == "br":
            add("\n", bold, italic, underline, superscript, subscript)
            return
        if tag in ("table", "img"):
            return
        if value.text:
            add(value.text, bold, italic, underline, superscript, subscript)
        for child in value:
            walk(child, (bold, italic, underline, superscript, subscript), depth + 1)
            if child.tail:
                add(child.tail, bold, italic, underline, superscript, subscript)

    base_style = (base_bold, False, False, False, False)
    for node in nodes:
        walk(node, base_style)

    # Trim leading blanks in one slice instead of repeated ``pop(0)`` (O(n²)).
    start = 0
    while (
        start < len(runs)
        and not runs[start].text.strip()
        and runs[start].text != "\n"
    ):
        start += 1
    if start:
        del runs[:start]
    if runs:
        runs[0].text = runs[0].text.lstrip()
    while runs and not runs[-1].text.strip() and runs[-1].text != "\n":
        runs.pop()
    if runs:
        runs[-1].text = runs[-1].text.rstrip()
    return runs


def _has_text(runs: List[InlineRun]) -> bool:
    return any(run.text.strip() or run.text == "\n" for run in runs)


def parse_table_html(
    html: str,
    header_rows: Optional[int] = None,
    caption: Optional[str] = None,
) -> TableNode:
    return parse_table_dom(html, header_rows, caption)[1]