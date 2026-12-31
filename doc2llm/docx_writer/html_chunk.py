from __future__ import annotations

import base64
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import html as lxml_html

from doc2llm.logger import get_logger
from doc2llm.tables.parser import TableParseError, normalize_table_html
from doc2llm.xml_text import sanitize_xml_text

log = get_logger()

_HTML_STYLE = """
body { font-family: "SimSun", "宋体", serif; font-size: 10.5pt; }
table { border-collapse: collapse; width: 100%; margin: 0; }
th, td { border: 1px solid #000000; padding: 4px 6px; vertical-align: top; }
th { background-color: #F2F2F2; font-weight: bold; }
caption { caption-side: top; text-align: left; font-weight: bold; padding-bottom: 4px; }
p { margin: 0; }
"""


def _strip_caption(table_html: str) -> str:
    wrapper = lxml_html.fragment_fromstring(table_html, create_parent="div")
    table = next(wrapper.iter("table"), None)
    if table is None:
        return table_html
    for caption in list(table.findall(".//caption")):
        caption.drop_tree()
    return lxml_html.tostring(table, encoding="unicode")


def _inline_images(table_html: str, image_paths: Dict[str, str]) -> str:
    """Replace candidate-id image sources with data URIs so altChunk can show them."""
    wrapper = lxml_html.fragment_fromstring(table_html, create_parent="div")
    table = next(wrapper.iter("table"), None)
    if table is None:
        return table_html
    for image in list(table.iter("img")):
        image_id = str(image.get("src") or "").strip()
        path = image_paths.get(image_id)
        suffix = Path(path).suffix.lower() if path else ""
        if not path or not Path(path).is_file():
            image.drop_tree()
            continue
        try:
            payload = Path(path).read_bytes()
        except OSError:
            image.drop_tree()
            continue
        if len(payload) > 10 * 1024 * 1024:
            log.warning("表格图片 {} 超过 10MB，HTML 表格中已跳过", image_id)
            image.drop_tree()
            continue
        mime = "image/jpeg" if suffix in (".jpg", ".jpeg") else "image/png"
        encoded = base64.b64encode(payload).decode("ascii")
        image.set("src", f"data:{mime};base64,{encoded}")
    return lxml_html.tostring(table, encoding="unicode")


def _html_document(table_html: str) -> str:
    return (
        "<!DOCTYPE html>"
        '<html><head><meta charset="utf-8">'
        f"<style>{_HTML_STYLE}</style></head>"
        f"<body>{table_html}</body></html>"
    )


def add_html_table(
    doc,
    table_html: str,
    chunk_index: int,
    strip_caption: bool = False,
    image_paths: Optional[Dict[str, str]] = None,
) -> Tuple[bool, List[Tuple[str, str]]]:
    """Embed a sanitized table as an HTML altChunk instead of a native w:tbl."""
    table_html = sanitize_xml_text(table_html)
    try:
        normalized, warnings = normalize_table_html(table_html)
        if strip_caption:
            normalized = _strip_caption(normalized)
        if image_paths or "<img" in normalized.lower():
            normalized = _inline_images(normalized, image_paths or {})
    except TableParseError as exc:
        log.warning("表格 HTML 清理失败，无法嵌入 HTML 表格: {}", exc)
        return False, []

    partname = PackURI(f"/word/afchunk-{chunk_index}.html")
    part = Part(
        partname,
        "text/html",
        _html_document(normalized).encode("utf-8"),
        doc.part.package,
    )
    rel_id = doc.part.relate_to(part, RT.A_F_CHUNK)
    alt_chunk = OxmlElement("w:altChunk")
    alt_chunk.set(qn("r:id"), rel_id)
    doc.element.body.insert_element_before(alt_chunk, "w:sectPr")
    return True, warnings