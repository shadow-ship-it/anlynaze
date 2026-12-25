from __future__ import annotations

from typing import Any, Dict, List

from lxml import etree

from ..models import PassResult, SkippedItem
from ..xmlutil import W14_NS, w
from ._common import insert_ppr_child
from .heading_structure import HeadingParagraph, HeadingStructure

_RUN_FORMAT_TAGS = {
    w("rFonts"),
    w("b"),
    w("bCs"),
    w("i"),
    w("iCs"),
    w("color"),
    w("sz"),
    w("szCs"),
    w("highlight"),
    w("shd"),
}


class _TargetError(ValueError):
    def __init__(self, kind: str, reason: str) -> None:
        super().__init__(reason)
        self.kind = kind
        self.reason = reason


def _resolve_paragraph(
    structure: HeadingStructure, locator: Dict[str, Any]
) -> HeadingParagraph:
    kind = locator.get("kind")
    if kind not in (None, "", "paragraph"):
        raise _TargetError("invalid_locator", f"非段落定位 kind: {kind!r}")
    if bool(locator.get("in_table")):
        raise _TargetError("in_table", "表格内段落不作为标题处理")
    expected_hash = str(locator.get("text_hash") or "")
    expected_para_id = str(locator.get("para_id") or "")
    direct = structure.paragraph(locator.get("index"))
    if direct is not None:
        actual_hash = direct.text_hash
        actual_para_id = direct.element.get(f"{{{W14_NS}}}paraId") or ""
        if expected_hash and actual_hash != expected_hash:
            if not (expected_para_id and actual_para_id == expected_para_id):
                direct = None
        elif (
            expected_para_id
            and actual_para_id
            and actual_para_id != expected_para_id
            and not (expected_hash and actual_hash == expected_hash)
        ):
            direct = None
        if direct is not None:
            return direct
    candidates: List[HeadingParagraph] = []
    if expected_para_id:
        candidates = [
            paragraph
            for paragraph in structure.by_para_id(expected_para_id)
            if not expected_hash or paragraph.text_hash == expected_hash
        ]
    if not candidates and expected_hash:
        candidates = list(structure.by_text_hash(expected_hash))
    if len(candidates) == 1:
        return candidates[0]
    if len(candidates) > 1:
        raise _TargetError("ambiguous", "按段落指纹找到多个候选段落")
    if structure.paragraph(locator.get("index")) is not None:
        raise _TargetError("fingerprint_mismatch", "段落文本指纹与检测记录不一致")
    raise _TargetError("not_found", "未找到检测记录对应的段落")


def _set_paragraph_heading(
    paragraph: etree._Element,
    style_id: str,
    level: int,
    *,
    clear_direct_formatting: bool,
) -> None:
    ppr = paragraph.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        paragraph.insert(0, ppr)
    pstyle = ppr.find(w("pStyle"))
    if pstyle is None:
        pstyle = etree.Element(w("pStyle"))
        ppr.insert(0, pstyle)
    pstyle.set(w("val"), style_id)
    if clear_direct_formatting:
        for tag in ("ind", "spacing", "jc"):
            node = ppr.find(w(tag))
            if node is not None:
                ppr.remove(node)
        paragraph_mark_rpr = ppr.find(w("rPr"))
        if paragraph_mark_rpr is not None:
            _strip_run_properties(paragraph_mark_rpr)
    outline = ppr.find(w("outlineLvl"))
    if outline is None:
        outline = etree.Element(w("outlineLvl"))
        insert_ppr_child(ppr, outline)
    outline.set(w("val"), str(level - 1))
    if clear_direct_formatting:
        for run in paragraph.iter(w("r")):
            rpr = run.find(w("rPr"))
            if rpr is None:
                continue
            _strip_run_properties(rpr)
            if len(rpr) == 0 and not rpr.attrib:
                run.remove(rpr)


def skip_target(
    target: Dict[str, Any],
    result: PassResult,
    *,
    status: str,
    reason: str,
    unresolved: bool = False,
) -> None:
    record = target["record"]
    record["disposition"] = "unprocessed"
    record["status"] = status
    record["reason"] = reason
    item = SkippedItem(
        reason=reason,
        category=target["issue"].category,
        location=target["issue"].location,
        detail={
            "paragraph": record.get("paragraph"),
            "text": record.get("text", ""),
        },
    )
    if unresolved:
        result.unresolved.append(item)
    else:
        result.skipped.append(item)


def _user_element_id(paragraph: HeadingParagraph) -> str:
    return str(
        paragraph.element.get(f"{{{W14_NS}}}paraId")
        or f"p:{paragraph.index}"
    )


def _strip_run_properties(rpr: etree._Element) -> None:
    for child in list(rpr):
        if child.tag in _RUN_FORMAT_TAGS:
            rpr.remove(child)
