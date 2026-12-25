from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from lxml import etree

from ..models import Mutation
from ..xmlutil import XML_SPACE, w
from ._common import clean_text
from .image_scan import BodyImage

_SUMMARY_PREFIX = "_DxsImgSum_"
_SCAN_PREFIX = "_DxsImgScan_"
_TOKEN_SAFE_RE = re.compile(r"[^A-Za-z0-9]+")
_SPACE_RE = re.compile(r"\s+")
_VECTOR_EXTS = {"emf", "wmf"}
_VECTOR_MIMES = {"image/x-emf", "image/x-wmf"}


def _collapse_text(text: Any) -> str:
    return _SPACE_RE.sub(" ", clean_text(text).strip())


def _token_for(sha: str, rel_id: str) -> str:
    basis = (sha or rel_id or "image")[:12]
    return _TOKEN_SAFE_RE.sub("", basis) or "image"


def _make_text_paragraph(
    text: str,
    *,
    bookmark_id: Optional[int] = None,
    bookmark_name: str = "",
    heading: bool = False,
) -> etree._Element:
    paragraph = etree.Element(w("p"))
    mark = bookmark_id is not None and bool(bookmark_name)

    def bookmark(tag: str) -> None:
        node = etree.SubElement(paragraph, w(tag))
        node.set(w("id"), str(bookmark_id))
        if tag == "bookmarkStart":
            node.set(w("name"), bookmark_name)

    if mark:
        bookmark("bookmarkStart")
    cleaned = clean_text(text).replace("\r\n", "\n").replace("\r", "\n")
    run = etree.SubElement(paragraph, w("r"))
    if heading:
        rpr = etree.SubElement(run, w("rPr"))
        etree.SubElement(rpr, w("b"))
        etree.SubElement(rpr, w("bCs"))
        etree.SubElement(rpr, w("sz")).set(w("val"), "32")
        etree.SubElement(rpr, w("szCs")).set(w("val"), "32")
    for index, line in enumerate(cleaned.split("\n")):
        if index:
            etree.SubElement(run, w("br"))
        node = etree.SubElement(run, w("t"))
        if line[:1].isspace() or line[-1:].isspace():
            node.set(XML_SPACE, "preserve")
        node.text = line
    if mark:
        bookmark("bookmarkEnd")
    return paragraph


def _mark_first_element(
    elements: List[etree._Element], bookmark_id: int, bookmark_name: str
) -> None:
    first = elements[0]
    target = first if first.tag == w("p") else next(first.iter(w("p")), None)
    if target is None:
        target = etree.SubElement(first, w("p"))
    start = etree.Element(w("bookmarkStart"))
    start.set(w("id"), str(bookmark_id))
    start.set(w("name"), bookmark_name)
    target.insert(0, start)
    end = etree.Element(w("bookmarkEnd"))
    end.set(w("id"), str(bookmark_id))
    target.append(end)


def _generated_group_marker(element: etree._Element) -> str:
    if not isinstance(element.tag, str) or element.tag not in (w("p"), w("tbl")):
        return ""
    for node in element.iter(w("bookmarkStart")):
        name = node.get(w("name")) or ""
        if name.startswith(_SUMMARY_PREFIX):
            return name
    return ""


def _find_summary_marker(paragraph: etree._Element, token: str) -> str:
    base = f"{_SUMMARY_PREFIX}{token}"
    sibling = paragraph.getnext()
    while sibling is not None:
        name = _generated_group_marker(sibling)
        if not name:
            break
        if name == base or name.startswith(base + "_"):
            return name
        sibling = sibling.getnext()
    return ""


def _insertion_anchor(paragraph: etree._Element) -> etree._Element:
    anchor = paragraph
    sibling = paragraph.getnext()
    while sibling is not None and _generated_group_marker(sibling):
        anchor = sibling
        sibling = sibling.getnext()
    return anchor


def _location_label(occurrence: BodyImage) -> str:
    if occurrence.table_index is not None and occurrence.cell_path:
        steps = " > ".join(
            f"第{int(step[0]) + 1}行第{int(step[1]) + 1}列"
            for step in occurrence.cell_path
        )
        return (
            f"表格 {occurrence.table_index + 1} {steps}"
            f"（第 {occurrence.paragraph_index + 1} 段）图片"
        )
    return f"第 {occurrence.paragraph_index + 1} 段图片"


def _is_vector(path: Path, mime: str, media_part: str) -> bool:
    if mime in _VECTOR_MIMES:
        return True
    return any(
        candidate.lower().lstrip(".") in _VECTOR_EXTS
        for candidate in (path.suffix, Path(media_part).suffix)
    )


def _record_unprocessed(
    base: Dict[str, Any], *, status: str, reason: str
) -> Dict[str, Any]:
    record = dict(base)
    record.update({"disposition": "unprocessed", "status": status, "reason": reason})
    return record


def _target_record(
    occ: BodyImage, locator_item: Dict[str, Any]
) -> Dict[str, Any]:
    return {
        "rel_id": occ.rel_id,
        "media_part": occ.media_part,
        "paragraph": occ.paragraph_index,
        "run": occ.run_index,
        "occurrence": occ.occurrence,
        "element": occ.element,
        "cell_path": (
            [list(step) for step in occ.cell_path]
            if occ.cell_path is not None
            else None
        ),
        "table_index": occ.table_index,
        "nested_table_path": list(occ.nested_table_path or []),
        "whole_page": bool(locator_item.get("whole_page")),
        "content_kind": "",
        "marker": "",
    }


def _image_mutation(
    locator_item: Dict[str, Any],
    action: str,
    location: str,
    occ: BodyImage,
    image_id: str,
    sha: str,
    info: Dict[str, Any],
    *,
    whole_page: bool,
    after: Dict[str, Any],
) -> Mutation:
    return Mutation(
        element_id=str(locator_item.get("element_id") or ""),
        action=action,
        location=location,
        category="word_images",
        before={
            "paragraph": occ.paragraph_index,
            "rel_id": occ.rel_id,
            "media_part": occ.media_part,
            "image_id": image_id,
            "whole_page": whole_page,
        },
        after=after,
        provenance={
            "source": "image_pass",
            "version": "v2",
            "image_id": image_id,
            "sha256": sha,
            "rel_id": occ.rel_id,
            "media_part": occ.media_part,
            "asset": info.get("path", ""),
            "whole_page": whole_page,
        },
    )
