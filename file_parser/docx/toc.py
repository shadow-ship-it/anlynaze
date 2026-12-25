from __future__ import annotations

from typing import Any, Dict, Optional

from lxml import etree

from ..xmlutil import w
from ._common import hash_text
from .heading_structure import (
    HeadingParagraph,
    HeadingStructure,
    _BODY_STYLE_KEYS,
    _norm_style_name,
    build_heading_paragraphs,
    match_score,
    normalize_match_text,
)
from .toc_detect import detect_toc
from .toc_styles import StyleCatalog

__all__ = [
    "HeadingParagraph",
    "HeadingStructure",
    "StyleCatalog",
    "hash_paragraph_text",
    "heading_profile",
    "match_score",
    "normalize_match_text",
    "scan_heading_structure",
]

hash_paragraph_text = hash_text


def scan_heading_structure(
    body: etree._Element,
    styles_root: Optional[etree._Element] = None,
) -> HeadingStructure:
    catalog = StyleCatalog(
        styles_root if styles_root is not None else _default_styles_root()
    )
    paragraphs, body_size = build_heading_paragraphs(body, catalog)
    elements = [paragraph.element for paragraph in paragraphs]
    toc_kind, toc_entries, toc_region = detect_toc(paragraphs, elements, catalog)
    return HeadingStructure(
        paragraphs=paragraphs,
        toc_kind=toc_kind,
        toc_entries=toc_entries,
        toc_region=toc_region,
        catalog=catalog,
        body_size=body_size,
    )


def heading_profile(
    structure: HeadingStructure,
) -> Dict[int, Dict[str, Any]]:
    """文档实际使用过的标题层级画像：level -> 最多使用的 style_id。"""
    catalog = structure.catalog
    counts: Dict[int, Dict[str, int]] = {}
    if catalog is not None:
        normal_id = catalog.normal_style_id()
        for paragraph in structure.paragraphs:
            level = paragraph.heading_level
            style_id = paragraph.style_id
            if level is None or not style_id or not 1 <= level <= 9:
                continue
            if style_id == normal_id:
                continue
            info = catalog.get(style_id)
            if info is None or _norm_style_name(info.name) in _BODY_STYLE_KEYS:
                continue
            bucket = counts.setdefault(level, {})
            bucket[style_id] = bucket.get(style_id, 0) + 1
    profile: Dict[int, Dict[str, Any]] = {}
    for level, bucket in counts.items():
        style_id = max(bucket.items(), key=lambda item: item[1])[0]
        info = catalog.get(style_id) if catalog is not None else None
        profile[level] = {
            "style_id": style_id,
            "style_name": info.name if info is not None else "",
            "count": bucket[style_id],
        }
    return profile


def _default_styles_root(nsmap: Optional[Dict[str, str]] = None) -> etree._Element:
    if nsmap:
        root = etree.Element(w("styles"), nsmap=nsmap)
    else:
        root = etree.Element(w("styles"))
    normal = etree.SubElement(root, w("style"))
    normal.set(w("type"), "paragraph")
    normal.set(w("default"), "1")
    normal.set(w("styleId"), "Normal")
    etree.SubElement(normal, w("name")).set(w("val"), "Normal")
    return root
