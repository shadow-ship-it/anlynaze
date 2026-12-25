from __future__ import annotations

import copy
import hashlib
import re
from dataclasses import dataclass, field
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple

from lxml import etree

from ..models import ElementRecord, Issue
from ..xmlutil import XML_SPACE, w
from ._common import (
    ensure_cell_trailing_paragraph as _ensure_cell_trailing_paragraph,
    iter_tagged as _iter_tagged,
    normalize_path_list as _norm_path_list,
)

_HTML_MARKER_RE = re.compile(r"^_DxsTblHtml(\d+)(?:_\d+)?$")


@dataclass
class _ExtractedTable:
    element: etree._Element
    nested_path: List[int]
    cell_path: List[List[int]]
    parent_table_id: str
    parent_locator: Dict[str, Any]
    label: str
    depth: int
    inserted_after_parent: bool = True
    child_table_id: str = ""

    def to_relation(self) -> Dict[str, Any]:
        return {
            "parent_table_id": self.parent_table_id,
            "parent_locator": copy.deepcopy(self.parent_locator),
            "cell_path": [list(step) for step in self.cell_path],
            "nested_table_path": list(self.nested_path),
            "depth": self.depth,
            "label": self.label,
            "inserted_after_parent": self.inserted_after_parent,
        }


@dataclass
class _TableWork:
    top_index: int
    table: etree._Element
    nested_issues: List[Issue] = field(default_factory=list)
    cross_issues: List[Issue] = field(default_factory=list)
    exists_issues: List[Issue] = field(default_factory=list)


def _table_rows(table: etree._Element) -> List[etree._Element]:
    return list(_iter_tagged(table, w("tr")))


def _row_cells(row: etree._Element) -> List[etree._Element]:
    return list(_iter_tagged(row, w("tc")))


def _top_level_tables(root: etree._Element) -> List[etree._Element]:
    body = root.find(w("body"))
    if body is None:
        return []
    return [
        child for child in body
        if isinstance(child.tag, str) and child.tag == w("tbl")
    ]


def _table_digest(table: etree._Element) -> str:
    chunks = [
        node.text or "" for node in table.iter(w("t"))
        if isinstance(node.tag, str)
    ]
    compact = "".join(
        ch for ch in "".join(chunks)
        if not ch.isspace() and ord(ch) >= 32
    )
    if not compact:
        return ""
    return "sha1:" + hashlib.sha1(compact.encode("utf-8")).hexdigest()


def _cell_nested_tables(cell: etree._Element) -> List[etree._Element]:
    return list(_iter_tagged(cell, w("tbl")))


def _iter_nested_tables(
    table: etree._Element,
    base_nested_path: Optional[List[int]] = None,
    base_cell_path: Optional[List[List[int]]] = None,
) -> Iterator[Tuple[etree._Element, List[int], List[List[int]]]]:
    nested_prefix = list(base_nested_path or [])
    cell_prefix = [list(step) for step in (base_cell_path or [])]
    for row_index, row in enumerate(_table_rows(table)):
        for cell_index, cell in enumerate(_row_cells(row)):
            cell_chain = cell_prefix + [[row_index, cell_index]]
            nested_counter = 0
            for child in _cell_nested_tables(cell):
                nested_path = nested_prefix + [nested_counter]
                nested_counter += 1
                yield child, nested_path, cell_chain
                yield from _iter_nested_tables(
                    child, nested_path, cell_chain
                )


def _table_key(
    cell_path: Sequence[Sequence[int]], nested_path: Sequence[int]
) -> Tuple[Tuple[Tuple[int, int], ...], Tuple[int, ...]]:
    cells = tuple((int(step[0]), int(step[1])) for step in cell_path)
    return cells, tuple(int(item) for item in nested_path)


def _table_id_index(
    elements: Sequence[ElementRecord],
) -> Dict[Tuple[Any, ...], str]:
    index: Dict[Tuple[Any, ...], str] = {}
    for record in elements or []:
        if record.kind != "table" or not record.element_id:
            continue
        locator = record.locator or {}
        try:
            cells = tuple(
                (step[0], step[1])
                for step in _norm_path_list(locator.get("cell_path"))
            )
            nested = tuple(
                int(item)
                for item in (locator.get("nested_table_path") or [])
            )
            index.setdefault(
                (locator.get("table_index"), cells, nested),
                record.element_id,
            )
        except (TypeError, ValueError):
            continue
    return index


def _lookup_table_id(
    index: Dict[Tuple[Any, ...], str],
    top_index: int,
    cell_path: Sequence[Sequence[int]],
    nested_path: Sequence[int],
) -> str:
    try:
        cells = tuple(
            (step[0], step[1]) for step in _norm_path_list(cell_path)
        )
        key = (top_index, cells, tuple(int(item) for item in nested_path))
    except (TypeError, ValueError):
        return ""
    return index.get(key, "")


def _html_text_markers(root: etree._Element) -> set[int]:
    markers: set[int] = set()
    for node in root.iter(w("bookmarkStart")):
        name = node.get(w("name")) or ""
        match = _HTML_MARKER_RE.match(name)
        if match is not None:
            markers.add(int(match.group(1)))
    return markers


def _original_table_index(
    current_index: int, markers: set[int], current_count: int
) -> int:
    if current_index < 0 or current_index >= current_count:
        return current_index
    original = current_index
    for marker in sorted(markers):
        if marker > original:
            break
        original += 1
    return original


def _make_html_paragraph(
    html_text: str, *, bookmark_id: int, bookmark_name: str
) -> etree._Element:
    paragraph = etree.Element(w("p"))
    start = etree.SubElement(paragraph, w("bookmarkStart"))
    start.set(w("id"), str(bookmark_id))
    start.set(w("name"), bookmark_name)
    run = etree.SubElement(paragraph, w("r"))
    node = etree.SubElement(run, w("t"))
    if html_text[:1].isspace() or html_text[-1:].isspace():
        node.set(XML_SPACE, "preserve")
    node.text = html_text
    end = etree.SubElement(paragraph, w("bookmarkEnd"))
    end.set(w("id"), str(bookmark_id))
    return paragraph


def _extract_nested_tables(
    table: etree._Element,
    *,
    top_index: int,
    top_no: int,
    table_ids: Dict[Tuple[Any, ...], str],
) -> Tuple[List[etree._Element], List[_ExtractedTable]]:
    def process(
        current: etree._Element,
        current_nested_path: List[int],
        current_cell_path: List[List[int]],
    ) -> Tuple[List[etree._Element], List[_ExtractedTable]]:
        local_items: List[etree._Element] = []
        local_extracted: List[_ExtractedTable] = []
        parent_cell_path = [list(step) for step in current_cell_path]
        parent_table_id = _lookup_table_id(
            table_ids, top_index, current_cell_path, current_nested_path)
        parent_locator = {
            "kind": "table", "part": "document",
            "table_index": top_index, "cell_path": parent_cell_path,
            "nested_table_path": list(current_nested_path),
        }
        for row_index, row in enumerate(_table_rows(current)):
            for cell_index, cell in enumerate(_row_cells(row)):
                cell_chain = parent_cell_path + [[row_index, cell_index]]
                children = _cell_nested_tables(cell)
                for nested_counter, child in enumerate(children):
                    nested_path = list(current_nested_path) + [nested_counter]
                    child_items, child_extracted = process(
                        child, nested_path, cell_chain)
                    label = _format_path_label(top_no, cell_chain)
                    label_paragraph = _make_label_paragraph(label)
                    parent = child.getparent()
                    if parent is not None:
                        parent.remove(child)
                    _ensure_cell_trailing_paragraph(cell)
                    child_items = [label_paragraph, child] + child_items
                    rel = _ExtractedTable(
                        element=child, nested_path=nested_path,
                        cell_path=cell_chain, parent_table_id=parent_table_id,
                        parent_locator=parent_locator, label=label,
                        depth=len(nested_path),
                    )
                    local_items.extend(child_items)
                    local_extracted.append(rel)
                    local_extracted.extend(child_extracted)
        return local_items, local_extracted

    return process(table, [], [])


def _assemble_relations(
    extracted: Sequence[_ExtractedTable],
    table_ids: Dict[Tuple[Any, ...], str],
    top_index: int,
) -> List[Dict[str, Any]]:
    children_by_parent: Dict[Tuple[Any, ...], List[Dict[str, Any]]] = {}
    payloads: List[Tuple[Tuple[Any, ...], Dict[str, Any]]] = []
    for rel in extracted:
        child_id = _lookup_table_id(
            table_ids, top_index, rel.cell_path, rel.nested_path
        )
        rel.child_table_id = child_id
        payload = rel.to_relation()
        payload["child_table_id"] = child_id
        payload["children"] = []
        child_key = _table_key(rel.cell_path, rel.nested_path)
        parent_key = _table_key(
            rel.parent_locator.get("cell_path") or [],
            rel.parent_locator.get("nested_table_path") or [],
        )
        payloads.append((child_key, payload))
        children_by_parent.setdefault(parent_key, []).append(
            {
                "table_id": child_id,
                "cell_path": [list(step) for step in rel.cell_path],
                "nested_table_path": list(rel.nested_path),
                "depth": rel.depth, "label": rel.label,
            }
        )
    result: List[Dict[str, Any]] = []
    for child_key, payload in payloads:
        payload["children"] = children_by_parent.get(child_key, [])
        result.append(payload)
    return result


def _collect_html_relations(
    table: etree._Element,
    *,
    top_index: int,
    top_no: int,
    table_ids: Dict[Tuple[Any, ...], str],
) -> List[Dict[str, Any]]:
    extracted = [
        _ExtractedTable(
            element=child,
            nested_path=list(nested_path),
            cell_path=[list(step) for step in cell_chain],
            parent_table_id=_lookup_table_id(
                table_ids, top_index, cell_chain[:-1], nested_path[:-1]
            ),
            parent_locator={
                "kind": "table",
                "part": "document",
                "table_index": top_index,
                "cell_path": [list(step) for step in cell_chain[:-1]],
                "nested_table_path": list(nested_path[:-1]),
            },
            label=_format_path_label(top_no, cell_chain),
            depth=len(nested_path),
            inserted_after_parent=False,
        )
        for child, nested_path, cell_chain in _iter_nested_tables(table)
    ]
    if not extracted:
        return []
    return _assemble_relations(extracted, table_ids, top_index)


def _format_path_label(top_no: int, cell_chain: Sequence[Sequence[int]]) -> str:
    parts = [
        f"第 {int(step[0]) + 1} 行第 {int(step[1]) + 1} 列" for step in cell_chain
    ]
    return f"（表 {top_no} 内嵌表：{' > '.join(parts)}）"


def _make_label_paragraph(text: str) -> etree._Element:
    paragraph = etree.Element(w("p"))
    run = etree.SubElement(paragraph, w("r"))
    node = etree.SubElement(run, w("t"))
    node.text = text
    return paragraph
