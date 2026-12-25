from __future__ import annotations

import copy
import hashlib
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple

from lxml import etree

from ..models import ElementRecord, LocateOutcome
from ..ooxml import OoxmlPackage
from ..xmlutil import W14_NS, W_NS, local_name, parse_xml, w, w14
from ._common import (
    WRAPPER_TAGS as _WRAPPER_TAGS,
    hash_text,
    normalize_path_list as _normalize_path_list,
    normalize_text,
    paragraph_style_id,
)

_STRUCTURAL_KEYS = (
    "in_table",
    "index",
    "table_index",
    "cell_path",
    "nested_table_index",
    "nested_table_path",
)
_W_PREFIX = f"{{{W_NS}}}"
_W_P = w("p")
_W_BODY = w("body")
_W_TBL = w("tbl")
_W_TR = w("tr")
_W_TC = w("tc")
_W_T = w("t")
_W_TAB = w("tab")
_W_BR = w("br")
_W_CR = w("cr")
_W_TXBXCONTENT = w("txbxContent")
_PARA_SKIP_TAGS = frozenset({_W_P, _W_TXBXCONTENT})
_PARA_ID_ATTRS = frozenset({f"{{{W14_NS}}}paraId", f"{{{W14_NS}}}textId"})


def paragraph_text(paragraph: etree._Element) -> str:
    parts: List[str] = []
    stack = list(reversed(list(paragraph)))
    while stack:
        child = stack.pop()
        tag = child.tag
        if not isinstance(tag, str) or tag in _PARA_SKIP_TAGS:
            continue
        if tag == _W_T:
            parts.append(child.text or "")
        elif tag == _W_TAB:
            parts.append("\t")
        elif tag == _W_BR or tag == _W_CR:
            parts.append("\n")
        else:
            stack.extend(reversed(list(child)))
    return "".join(parts)


def table_text(table: etree._Element) -> str:
    parts = [paragraph_text(paragraph) for paragraph in table.iter(w("p"))]
    return "\n".join(part for part in parts if part)


def element_fingerprint(element: etree._Element) -> str:
    raw = etree.tostring(
        _strip_volatile(element), method="c14n", exclusive=False, with_comments=False
    )
    return "sha1:" + hashlib.sha1(raw).hexdigest()


def scan_root(root: etree._Element) -> List[ElementRecord]:
    """扫描 document.xml 中正文流 w:p / w:tbl，返回无 element_id 的记录。"""
    records: List[ElementRecord] = []
    body = root.find(_W_BODY)
    if body is None:
        return records
    state = {"body_para": 0, "top_tbl": 0}
    paragraph_texts: Dict[etree._Element, str] = {}

    def cached_paragraph_text(paragraph: etree._Element) -> str:
        key = paragraph
        text = paragraph_texts.get(key)
        if text is None:
            text = paragraph_text(paragraph)
            paragraph_texts[key] = text
        return text

    def cached_table_text(table: etree._Element) -> str:
        return "\n".join(
            part
            for part in (
                cached_paragraph_text(paragraph)
                for paragraph in table.iter(w("p"))
            )
            if part
        )

    def emit(
        element: etree._Element,
        kind: str,
        tokens: List[List[Any]],
        locator: Dict[str, Any],
        text: str,
        para_id: Optional[str],
        style_id: str,
    ) -> None:
        records.append(
            ElementRecord(
                element_id="",
                kind=kind,
                path_tokens=_copy_path(tokens),
                locator=locator,
                fingerprint=element_fingerprint(element),
                text_hash=hash_text(text),
                para_id=para_id,
                origin="",
                pass_name="",
                text_preview=normalize_text(text)[:80],
                style_id=style_id,
            )
        )

    def record_paragraph(
        paragraph: etree._Element,
        tokens: List[List[Any]],
        ctx: Optional[Dict[str, Any]],
    ) -> None:
        if ctx is None:
            locator = {
                "kind": "paragraph", "part": "document",
                "in_table": False, "index": state["body_para"],
            }
            state["body_para"] += 1
        else:
            locator = {
                "kind": "paragraph", "part": "document", "in_table": True,
                "table_index": ctx["top_table_index"],
                "cell_path": _copy_path(ctx["cell_path"]),
                "nested_table_path": list(ctx["nested_table_path"]),
                "index": ctx["para_index"],
            }
            ctx["para_index"] += 1
        text = cached_paragraph_text(paragraph)
        emit(
            paragraph,
            "paragraph",
            tokens,
            locator,
            text,
            paragraph.get(w14("paraId")),
            paragraph_style_id(paragraph),
        )

    def record_table(
        table: etree._Element,
        tokens: List[List[Any]],
        ctx: Optional[Dict[str, Any]],
    ) -> None:
        if ctx is None:
            top_index = state["top_tbl"]
            state["top_tbl"] += 1
            base_cell_path: List[List[int]] = []
            nested_path: List[int] = []
            locator = {
                "kind": "table", "part": "document",
                "table_index": top_index, "cell_path": [],
                "nested_table_index": None, "nested_table_path": [],
            }
        else:
            top_index = ctx["top_table_index"]
            base_cell_path = _copy_path(ctx["cell_path"])
            nested_index = ctx["nested_table_index"]
            ctx["nested_table_index"] += 1
            nested_path = list(ctx["nested_table_path"]) + [nested_index]
            locator = {
                "kind": "table", "part": "document",
                "table_index": top_index,
                "cell_path": _copy_path(base_cell_path),
                "nested_table_index": nested_index,
                "nested_table_path": list(nested_path),
            }
        text = cached_table_text(table)
        emit(table, "table", tokens, locator, text, None, "")
        for row_index, (row, row_tokens) in enumerate(
            _iter_tagged(table, _W_TR, tokens)
        ):
            for cell_index, (cell, cell_tokens) in enumerate(
                _iter_tagged(row, _W_TC, row_tokens)
            ):
                scan_blocks(
                    cell,
                    cell_tokens,
                    {
                        "top_table_index": top_index,
                        "cell_path": _copy_path(base_cell_path)
                        + [[row_index, cell_index]],
                        "nested_table_path": list(nested_path),
                        "para_index": 0,
                        "nested_table_index": 0,
                    },
                )

    def scan_blocks(
        container: etree._Element,
        tokens: List[List[Any]],
        ctx: Optional[Dict[str, Any]],
        *,
        skip_wrapped_tables: bool = False,
    ) -> None:
        for index, child in enumerate(container):
            if not isinstance(child.tag, str):
                continue
            child_tokens = tokens + [[local_name(child.tag), index]]
            if child.tag == _W_P:
                record_paragraph(child, child_tokens, ctx)
            elif child.tag == _W_TBL:
                if ctx is None and skip_wrapped_tables:
                    continue
                record_table(child, child_tokens, ctx)
            elif child.tag in _WRAPPER_TAGS:
                scan_blocks(
                    child, child_tokens, ctx,
                    skip_wrapped_tables=skip_wrapped_tables or ctx is None,
                )

    scan_blocks(body, [], None)
    return records


def scan_elements(path: Path) -> List[ElementRecord]:
    package = OoxmlPackage(path, allow_signed=True)
    root = parse_xml(package.read("word/document.xml"), "word/document.xml")
    return scan_root(root)


def resolve_path(
    root: etree._Element, path_tokens: Sequence[Sequence[Any]]
) -> Optional[etree._Element]:
    node = root.find(w("body"))
    if node is None:
        return None
    for step in path_tokens:
        if not isinstance(step, (list, tuple)) or len(step) != 2:
            return None
        tag, raw_index = step
        try:
            index = int(raw_index)
        except (TypeError, ValueError):
            return None
        if index < 0 or index >= len(node):
            return None
        child = node[index]
        if not isinstance(child.tag, str) or local_name(child.tag) != tag:
            return None
        node = child
    return node


def _record_for_element(
    element: etree._Element,
    kind: str,
    path_tokens: Sequence[Sequence[Any]],
    locator: Optional[Dict[str, Any]] = None,
) -> ElementRecord:
    if kind == "paragraph":
        text = paragraph_text(element)
        para_id = element.get(w14("paraId"))
        style_id = paragraph_style_id(element)
    else:
        text = table_text(element)
        para_id = None
        style_id = ""
    return ElementRecord(
        element_id="",
        kind=kind,
        path_tokens=_copy_path(path_tokens),
        locator=copy.deepcopy(locator) if isinstance(locator, dict) else {},
        fingerprint=element_fingerprint(element),
        text_hash=hash_text(text),
        para_id=para_id,
        origin="",
        pass_name="",
        text_preview=normalize_text(text)[:80],
        style_id=style_id,
    )


def locate_element(
    root: etree._Element, locator: Optional[Dict[str, Any]], *,
    inventory: Optional[Sequence[ElementRecord]] = None,
    element_id: Optional[str] = None,
) -> LocateOutcome:
    """按 locator + 元素清单定位正文流段落/表格；歧义/失效不猜测。"""
    if not isinstance(locator, dict):
        locator = {}
    raw_kind = locator.get("kind")
    kind = {"p": "paragraph", "tbl": "table"}.get(raw_kind, raw_kind)
    part = locator.get("part")
    if part not in (None, "", "document", "word/document.xml"):
        return LocateOutcome("unsupported_part", reason=f"不支持的定位部件: {part!r}")

    raw_records: Optional[List[ElementRecord]] = None

    def scan_records() -> List[ElementRecord]:
        nonlocal raw_records
        if raw_records is None:
            raw_records = scan_root(root)
        return raw_records

    requested_id = element_id or locator.get("element_id")
    if requested_id and inventory:
        inv_record = next(
            (item for item in inventory if item.element_id == requested_id), None)
        if inv_record is None:
            return LocateOutcome(
                "not_found", reason=f"element_id 不在元素清单中: {requested_id}")
        expected_tag = (
            w("p") if inv_record.kind == "paragraph"
            else w("tbl") if inv_record.kind == "table" else None
        )
        direct_element = (
            resolve_path(root, inv_record.path_tokens)
            if expected_tag is not None else None
        )
        if direct_element is not None and direct_element.tag == expected_tag:
            record = _record_for_element(
                direct_element, inv_record.kind, inv_record.path_tokens,
                inv_record.locator,
            )
            if record.fingerprint != inv_record.fingerprint:
                return LocateOutcome(
                    "fingerprint_mismatch", record=record,
                    reason="元素指纹与清单不一致")
        else:
            records = scan_records()
            same_path = [
                item for item in records
                if item.kind == inv_record.kind
                and item.path_tokens == inv_record.path_tokens
            ]
            if len(same_path) == 1:
                record = same_path[0]
                if record.fingerprint != inv_record.fingerprint:
                    return LocateOutcome(
                        "fingerprint_mismatch", record=record,
                        reason="元素指纹与清单不一致")
            else:
                same_fp = [
                    item for item in records
                    if item.kind == inv_record.kind
                    and item.fingerprint == inv_record.fingerprint
                ]
                if len(same_fp) > 1:
                    return LocateOutcome(
                        "ambiguous", reason="element_id 对应元素指纹存在多个候选")
                if not same_fp:
                    return LocateOutcome(
                        "not_found", reason="element_id 对应元素不存在于当前文档")
                record = same_fp[0]
        if kind and record.kind != kind:
            return LocateOutcome(
                "not_found", record=record,
                reason="element_id 与 locator.kind 不一致")
        mismatch = _check_expected(record, locator)
        if mismatch is not None:
            return mismatch
        return _resolve_record(root, record)

    if kind not in ("paragraph", "table"):
        return LocateOutcome("invalid_locator", reason=f"定位 kind 非法: {raw_kind!r}")

    para_id = locator.get("para_id")
    if kind == "paragraph" and para_id:
        kind_records = [item for item in scan_records() if item.kind == kind]
        same_para = [
            item for item in kind_records if item.para_id == str(para_id)
        ]
        if len(same_para) == 1:
            expected_hash = locator.get("text_hash")
            expected_fp = locator.get("fingerprint")
            if (
                (not expected_hash or same_para[0].text_hash == expected_hash)
                and (not expected_fp or same_para[0].fingerprint == expected_fp)
            ):
                return _resolve_record(root, same_para[0])

    path_tokens = locator.get("path_tokens")
    if isinstance(path_tokens, (list, tuple)) and path_tokens:
        normalized = [
            [str(step[0]), int(step[1])] for step in path_tokens
            if isinstance(step, (list, tuple)) and len(step) == 2
        ]
        element = resolve_path(root, normalized) if normalized else None
        expected_tag = w("p") if kind == "paragraph" else w("tbl")
        if element is None or element.tag != expected_tag:
            return LocateOutcome("not_found", reason="定位路径不存在")
        record = _record_for_element(element, kind, normalized)
        mismatch = _check_expected(record, locator)
        if mismatch is not None:
            return mismatch
        return LocateOutcome("ok", element=element, record=record)

    kind_records = [item for item in scan_records() if item.kind == kind]

    structural_keys = [
        key for key in _STRUCTURAL_KEYS
        if key in locator and locator.get(key) is not None
    ]
    if structural_keys:
        candidates = [
            item for item in kind_records
            if all(
                key in item.locator and
                _same_value(key, locator[key], item.locator.get(key))
                for key in structural_keys
            )
        ]
    elif locator.get("text_hash"):
        candidates = [
            item for item in kind_records
            if item.text_hash == locator.get("text_hash")
        ]
    else:
        candidates = list(kind_records)

    if para_id and len(candidates) > 1:
        narrowed = [
            item for item in candidates if item.para_id == str(para_id)
        ]
        if narrowed:
            candidates = narrowed

    if not candidates:
        return LocateOutcome("not_found", reason="未找到匹配的定位元素")
    if len(candidates) > 1:
        return LocateOutcome(
            "ambiguous", reason=f"定位存在 {len(candidates)} 个候选，无法唯一确定")
    record = candidates[0]
    mismatch = _check_expected(record, locator)
    if mismatch is not None:
        return mismatch
    return _resolve_record(root, record)


def _strip_volatile(element: etree._Element) -> etree._Element:
    clone = copy.deepcopy(element)
    w_prefix_len = len(_W_PREFIX)
    for node in clone.iter():
        if not isinstance(node.tag, str):
            continue
        for attr in list(node.attrib):
            if attr in _PARA_ID_ATTRS:
                del node.attrib[attr]
            elif (attr.startswith(_W_PREFIX)
                  and attr[w_prefix_len:].lower().startswith("rsid")):
                del node.attrib[attr]
    return clone


def _iter_tagged(
    container: etree._Element, target_tag: str, tokens: List[List[Any]]
) -> Iterator[Tuple[etree._Element, List[List[Any]]]]:
    for index, child in enumerate(container):
        if not isinstance(child.tag, str):
            continue
        child_tokens = tokens + [[local_name(child.tag), index]]
        if child.tag == target_tag:
            yield child, child_tokens
        elif child.tag in _WRAPPER_TAGS:
            yield from _iter_tagged(child, target_tag, child_tokens)


def _copy_path(value: Sequence[Sequence[int]]) -> List[List[int]]:
    return [list(step) for step in value]


def _same_value(key: str, wanted: Any, have: Any) -> bool:
    if key in ("cell_path", "nested_table_path"):
        return _normalize_path_list(wanted) == _normalize_path_list(have)
    return wanted == have


def _resolve_record(root: etree._Element, record: ElementRecord) -> LocateOutcome:
    element = resolve_path(root, record.path_tokens)
    if element is None:
        return LocateOutcome(
            "not_found", record=record, reason="元素路径在当前文档中已失效")
    expected_tag = w("p") if record.kind == "paragraph" else w("tbl")
    if element.tag != expected_tag:
        return LocateOutcome(
            "not_found", record=record, reason="路径定位到的元素类型不匹配")
    return LocateOutcome("ok", element=element, record=record)


def _check_expected(
    record: ElementRecord, locator: Dict[str, Any]
) -> Optional[LocateOutcome]:
    expected_hash = locator.get("text_hash")
    if expected_hash and record.text_hash != expected_hash:
        return LocateOutcome(
            "fingerprint_mismatch", record=record, reason="文本指纹不一致")
    expected_fp = locator.get("fingerprint")
    if expected_fp and record.fingerprint != expected_fp:
        return LocateOutcome(
            "fingerprint_mismatch", record=record, reason="元素指纹不一致")
    return None
