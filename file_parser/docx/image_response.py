from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

from ._common import clean_text, extract_json_object
from .image_content import _collapse_text, _make_text_paragraph
from .table_rebuild import TableHtmlError, table_html_to_ooxml

_GENERAL_KINDS = {"photo", "diagram", "chart", "formula", "table", "text"}
_PAGE_KINDS = {"photo", "text", "table", "mixed"}

_GENERAL_PROMPT = (
    "请识别这张正文图片，仅输出一个 JSON 对象，不要输出额外文字或 markdown。\n"
    '格式：{"content_kind":"photo|diagram|chart|formula|table|text",'
    '"summary":"简短摘要（必填）",'
    '"ocr_text":"图中文字（必填，无文字时为空字符串）",'
    '"formula":"LaTeX 公式（仅公式图片）",'
    '"table_html":"<table>...</table>（仅表格截图，单层 table，可含 colspan/rowspan）"}\n'
    "规则：所有正文图片都必须同时给出 summary 和 ocr_text；"
    "表格截图 content_kind 必须是 table，优先重建 table_html，同时给出 ocr_text，"
    "不得只给 diagram 摘要；公式图片 content_kind=formula 并给出 formula；"
    "文字截图 content_kind=text 并给出 ocr_text；普通照片/示意图/图表分别用 photo/diagram/chart。"
)

_WHOLE_PAGE_PROMPT = (
    "这是一张整页扫描图，请识别整页内容并仅输出一个 JSON 对象，"
    "不要输出额外文字或 markdown。\n"
    '格式：{"content_kind":"photo|text|table|mixed",'
    '"summary":"整页摘要",'
    '"blocks":[{"type":"heading","text":"..."},'
    '{"type":"paragraph","text":"..."},'
    '{"type":"table","html":"<table>...</table>"}]}\n'
    "规则：photo 表示整页是照片/图片，仅给 summary，不要给 blocks；"
    "text/table/mixed 必须按阅读顺序给出 blocks，表格使用单层 <table> 和 "
    "tr/td/th（可含 colspan/rowspan），不要嵌套表格；标题块 type=heading。"
)


class _ModelResponseError(ValueError):
    pass


def _parse_general_response(raw: str) -> Dict[str, Any]:
    try:
        data = extract_json_object(raw, _ModelResponseError)
    except _ModelResponseError:
        text = _collapse_text(raw)
        if not text:
            raise _ModelResponseError("模型返回为空")
        return {
            "content_kind": "diagram",
            "summary": text,
            "ocr_text": "",
            "formula": "",
            "table_html": "",
        }
    kind = _normalize_general_kind(
        data.get("content_kind", data.get("kind", data.get("type")))
    )
    summary = _collapse_text(data.get("summary", data.get("description", "")))
    ocr_text = _collapse_text(data.get("ocr_text", data.get("ocr", data.get("text", ""))))
    formula = _collapse_text(
        data.get("formula", data.get("latex", data.get("formula_latex", "")))
    )
    raw_table_html = data.get("table_html", data.get("html", ""))
    table_html = str(raw_table_html).strip() if isinstance(raw_table_html, str) else ""
    if kind == "formula" and not formula:
        formula = summary or ocr_text
    if kind == "text" and not ocr_text:
        ocr_text = summary
    if kind == "table" and not (summary or ocr_text or table_html):
        raise _ModelResponseError("表格截图结果缺少摘要、OCR 或 table_html")
    if kind in ("photo", "diagram", "chart") and not (summary or ocr_text):
        raise _ModelResponseError("图片摘要结果为空")
    return {
        "content_kind": kind,
        "summary": summary,
        "ocr_text": ocr_text,
        "formula": formula,
        "table_html": table_html,
    }


def _parse_page_response(raw: str) -> Dict[str, Any]:
    data = extract_json_object(raw, _ModelResponseError)
    kind = _normalize_page_kind(
        data.get("content_kind", data.get("kind", data.get("type")))
    )
    summary = _collapse_text(data.get("summary", data.get("description", "")))
    ocr_text = _collapse_text(data.get("ocr_text", data.get("ocr", "")))
    if kind == "photo":
        text = summary or ocr_text
        if not text:
            raise _ModelResponseError("整页照片结果缺少摘要")
        return {"content_kind": "photo", "summary": text, "blocks": []}
    blocks = _normalize_page_blocks(data.get("blocks"))
    if not blocks:
        html = data.get("html", data.get("table_html"))
        if kind == "table" and isinstance(html, str) and html.strip():
            blocks = [{"type": "table", "html": html.strip()}]
        elif isinstance(data.get("text"), str):
            text = clean_text(data["text"]).strip()
            if text:
                blocks = [{"type": "paragraph", "text": text}]
    if not blocks:
        raise _ModelResponseError("整页还原结果缺少有效 blocks")
    return {"content_kind": kind, "summary": summary, "blocks": blocks}


def _blocks_to_elements(
    blocks: List[Dict[str, Any]]
) -> Tuple[List[etree._Element], List[Dict[str, Any]]]:
    elements: List[etree._Element] = []
    block_records: List[Dict[str, Any]] = []
    for block in blocks:
        kind = block.get("type")
        if kind == "heading":
            text = str(block.get("text") or "")
            level = block.get("level")
            elements.append(_make_text_paragraph(text, heading=True))
            block_records.append(
                {"type": "heading", "text": text, "level": level}
            )
        elif kind == "paragraph":
            text = str(block.get("text") or "")
            elements.append(_make_text_paragraph(text))
            block_records.append({"type": "paragraph", "text": text})
        elif kind == "table":
            try:
                table = table_html_to_ooxml(str(block.get("html") or ""))
            except TableHtmlError as exc:
                raise _ModelResponseError(f"表格 HTML 转换失败: {exc}") from exc
            elements.append(table)
            block_records.append({"type": "table"})
        else:
            raise _ModelResponseError(f"不支持的 block 类型: {kind!r}")
    if not elements:
        raise _ModelResponseError("整页还原结果为空")
    return elements, block_records


def _general_texts(parsed: Dict[str, Any]) -> Tuple[str, str]:
    ocr_body = parsed["ocr_text"] or parsed["formula"] or "（无文字）"
    summary_body = (
        parsed["summary"]
        or parsed["formula"]
        or parsed["ocr_text"]
        or "（见下方重建表格）"
    )
    return (
        "图片OCR：" + _collapse_text(ocr_body),
        "图片摘要：" + _collapse_text(summary_body),
    )


def _normalize_general_kind(raw: Any) -> str:
    value = str(raw or "").strip().lower()
    value = {
        "table_screenshot": "table",
        "table screenshot": "table",
        "text_screenshot": "text",
        "text screenshot": "text",
        "formula_image": "formula",
        "chart_image": "chart",
    }.get(value, value)
    if value in _GENERAL_KINDS:
        return value
    for kind, keywords in (
        ("formula", ("formula", "公式")),
        ("table", ("table", "表格")),
        ("chart", ("chart", "图表")),
        ("text", ("text", "文字")),
        ("diagram", ("diagram", "图示", "示意")),
    ):
        if any(word in value for word in keywords):
            return kind
    return "photo"


def _normalize_page_kind(raw: Any) -> str:
    value = str(raw or "").strip().lower()
    value = {
        "table_screenshot": "table",
        "text_screenshot": "text",
        "text_page": "text",
        "photo_page": "photo",
        "image": "photo",
    }.get(value, value)
    if value in _PAGE_KINDS:
        return value
    for kind, keywords in (
        ("mixed", ("mixed", "混合")),
        ("table", ("table", "表格")),
        ("text", ("text", "文字", "文本")),
        ("photo", ("photo", "照片", "图片")),
    ):
        if any(word in value for word in keywords):
            return kind
    raise _ModelResponseError(f"整页图片 content_kind 非法: {raw!r}")


def _normalize_page_blocks(raw_blocks: Any) -> List[Dict[str, Any]]:
    if not isinstance(raw_blocks, list):
        return []
    blocks: List[Dict[str, Any]] = []
    for raw in raw_blocks:
        if not isinstance(raw, dict):
            continue
        raw_kind = str(raw.get("type", raw.get("kind", "")) or "").strip().lower()
        text = clean_text(raw.get("text", raw.get("content", "")) or "").strip()
        if raw_kind in ("heading", "title", "headline"):
            if not text:
                continue
            try:
                parsed_level = int(raw.get("level"))
            except (TypeError, ValueError):
                parsed_level = None
            level: Optional[int] = (
                parsed_level if parsed_level is not None and 1 <= parsed_level <= 9 else None
            )
            blocks.append({"type": "heading", "text": text, "level": level})
        elif raw_kind in ("paragraph", "text", "body", "list", "list_item"):
            if text:
                blocks.append({"type": "paragraph", "text": text})
        elif raw_kind == "table":
            html = raw.get("html", raw.get("table_html", raw.get("content", "")))
            if not isinstance(html, str) or not html.strip():
                raise _ModelResponseError("表格 block 缺少 html")
            blocks.append({"type": "table", "html": html.strip()})
        else:
            html = raw.get("html")
            if isinstance(html, str) and html.strip():
                blocks.append({"type": "table", "html": html.strip()})
            elif text:
                blocks.append({"type": "paragraph", "text": text})
    return blocks
