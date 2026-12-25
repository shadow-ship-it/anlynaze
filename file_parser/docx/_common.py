from __future__ import annotations

import hashlib
import json
import re
from typing import Any, Dict, Iterator, List

from lxml import etree

from ..xmlutil import local_name, w

WRAPPER_TAGS = frozenset({w("sdt"), w("sdtContent"), w("customXml")})
_PPR_TAIL_TAGS = frozenset({w("rPr"), w("sectPr"), w("pPrChange")})
_JSON_DECODER = json.JSONDecoder()


def clean_text(text: Any) -> str:
    return "".join(
        ch
        for ch in str(text or "")
        if ch in "\t\n\r"
        or 0x20 <= ord(ch) <= 0xD7FF
        or 0xE000 <= ord(ch) <= 0xFFFD
        or 0x10000 <= ord(ch) <= 0x10FFFF
    )


def normalize_text(text: str) -> str:
    return " ".join((text or "").replace("\u00a0", " ").split())


def hash_text(text: str) -> str:
    normalized = normalize_text(text)
    return f"sha1:{hashlib.sha1(normalized.encode('utf-8')).hexdigest()}"


def extract_json_object(raw: Any, error_cls: type) -> Dict[str, Any]:
    text = str(raw or "").strip()
    if not text:
        raise error_cls("模型返回为空")
    fenced = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", text)
    fenced = re.sub(r"\s*```$", "", fenced).strip()
    start = fenced.find("{")
    if start < 0:
        raise error_cls("模型返回缺少 JSON 对象")
    try:
        obj, _end = _JSON_DECODER.raw_decode(fenced[start:])
    except ValueError as exc:
        raise error_cls(f"模型返回 JSON 解析失败: {exc}") from exc
    if not isinstance(obj, dict):
        raise error_cls("模型返回 JSON 顶层不是对象")
    return obj


def iter_tagged(
    container: etree._Element,
    target_tag: str,
    wrappers: frozenset = WRAPPER_TAGS,
) -> Iterator[etree._Element]:
    for child in container:
        if not isinstance(child.tag, str):
            continue
        if child.tag == target_tag:
            yield child
        elif child.tag in wrappers:
            yield from iter_tagged(child, target_tag, wrappers)


def paragraph_style_id(paragraph: etree._Element) -> str:
    ppr = paragraph.find(w("pPr"))
    pstyle = ppr.find(w("pStyle")) if ppr is not None else None
    return (pstyle.get(w("val")) or "").strip() if pstyle is not None else ""


def insert_ppr_child(ppr: etree._Element, child: etree._Element) -> None:
    for index, existing in enumerate(ppr):
        if existing.tag in _PPR_TAIL_TAGS:
            ppr.insert(index, child)
            return
    ppr.append(child)


def normalize_path_list(value: Any) -> List[List[int]]:
    if not isinstance(value, (list, tuple)):
        return []
    result: List[List[int]] = []
    for step in value:
        if isinstance(step, (list, tuple)) and len(step) == 2:
            try:
                result.append([int(step[0]), int(step[1])])
                continue
            except (TypeError, ValueError):
                pass
        result.append([-1, -1])
    return result


def ensure_cell_trailing_paragraph(cell: etree._Element) -> None:
    blocks = [
        child for child in cell
        if isinstance(child.tag, str) and child.tag != w("tcPr")
    ]
    if blocks and blocks[-1].tag == w("p"):
        return
    cell.append(etree.Element(w("p")))


def ensure_ancestor_cell_trailing_paragraph(element: etree._Element) -> None:
    current: Any = element
    while current is not None:
        tag = getattr(current, "tag", None)
        if tag == w("tc"):
            ensure_cell_trailing_paragraph(current)
            return
        if tag == w("body"):
            return
        current = current.getparent()


def int_or_none(value: Any) -> Any:
    if value is None:
        return None
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def choose_alternate(alternate: etree._Element) -> etree._Element:
    fallback = None
    for branch in alternate:
        if not isinstance(branch.tag, str):
            continue
        name = local_name(branch.tag)
        if name == "Choice":
            return branch
        if name == "Fallback" and fallback is None:
            fallback = branch
    return fallback
