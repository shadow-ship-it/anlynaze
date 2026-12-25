from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Sequence

from lxml import etree

from ..models import ElementRecord, Issue
from ._common import normalize_path_list as _norm_path_list
from .table_relations import _iter_nested_tables, _table_digest

_LOCATION_TABLE_RE = re.compile(r"表格\s*(\d+)")


class _TargetError(ValueError):
    pass


class _AlreadyProcessed(ValueError):
    def __init__(self, table_index: int) -> None:
        super().__init__(str(table_index))
        self.table_index = table_index


def _resolve_table_target(
    issue: Issue,
    top_tables: Sequence[etree._Element],
    inventory: Sequence[ElementRecord],
    *,
    category: str,
    markers: Optional[set[int]] = None,
    by_element_id: Optional[Dict[str, ElementRecord]] = None,
    digest_cache: Optional[Dict[int, str]] = None,
) -> int:
    locator = issue.locator if isinstance(issue.locator, dict) else {}
    part = locator.get("part")
    if part not in (None, "", "document", "word/document.xml"):
        raise _TargetError(f"不支持的定位部件: {part!r}")
    raw_kind = locator.get("kind")
    if raw_kind not in (None, "", "table", "tbl"):
        raise _TargetError(f"非表格定位 kind: {raw_kind!r}")

    table_index_raw = locator.get("table_index")
    nested_path_raw = locator.get("nested_table_path")
    nested_index_raw = locator.get("nested_table_index")
    cell_path_raw = _norm_path_list(locator.get("cell_path"))
    specific_nested = False

    element_id = locator.get("element_id")
    record: Optional[ElementRecord] = None
    if element_id:
        if by_element_id is not None:
            record = by_element_id.get(element_id)
        else:
            record = next(
                (r for r in (inventory or []) if r.element_id == element_id),
                None,
            )
        if record is None:
            raise _TargetError(f"element_id 不在元素清单中: {element_id}")
        if record.kind != "table":
            raise _TargetError(f"element_id 不是表格: {element_id}")
        rec_loc = record.locator or {}
        if table_index_raw is None:
            table_index_raw = rec_loc.get("table_index")
        if nested_path_raw is None:
            nested_path_raw = rec_loc.get("nested_table_path")
        if not cell_path_raw:
            cell_path_raw = _norm_path_list(rec_loc.get("cell_path"))

    if table_index_raw is None:
        match = _LOCATION_TABLE_RE.search(issue.location or "")
        if match is None:
            raise _TargetError(
                "缺少表格定位（locator.table_index 或 location='表格 N'）"
            )
        number = int(match.group(1))
        if number < 1:
            raise _TargetError(f"location 中的表格编号非法: {number}")
        table_index = number - 1
    else:
        table_index = _parse_int(table_index_raw, "table_index")
    if table_index < 0:
        raise _TargetError(
            f"表格索引越界: {table_index}（顶层表共 {len(top_tables)} 个）"
        )
    marker_set = markers or set()
    expected_digest = str(locator.get("table_fingerprint") or "").strip()
    if expected_digest:
        def digest_of(index: int) -> str:
            if digest_cache is None:
                return _table_digest(top_tables[index])
            if index not in digest_cache:
                digest_cache[index] = _table_digest(top_tables[index])
            return digest_cache[index]

        matches = [
            index for index in range(len(top_tables))
            if digest_of(index) == expected_digest
        ]
        if len(matches) > 1:
            if (
                0 <= table_index < len(top_tables)
                and digest_of(table_index) == expected_digest
            ):
                current_index = table_index
            else:
                raise _TargetError("表格指纹存在多个候选，无法唯一确定")
        elif not matches:
            if table_index in marker_set:
                raise _AlreadyProcessed(table_index)
            raise _TargetError("目标表格指纹与当前文档不一致")
        else:
            current_index = matches[0]
    else:
        if table_index >= len(top_tables):
            if table_index in marker_set:
                raise _AlreadyProcessed(table_index)
            raise _TargetError(
                f"表格索引越界: {table_index}（顶层表共 {len(top_tables)} 个）"
            )
        current_index = table_index
    table = top_tables[current_index]

    if nested_path_raw is not None:
        if not isinstance(nested_path_raw, (list, tuple)):
            raise _TargetError("nested_table_path 必须是整数列表")
        nested_path = [
            _parse_int(item, "nested_table_path") for item in nested_path_raw
        ]
        if any(item < 0 for item in nested_path):
            raise _TargetError("nested_table_path 不能包含负数")
        if nested_path:
            specific_nested = True
            exists = any(
                path == nested_path
                for _tbl, path, _cell in _iter_nested_tables(table)
            )
            if not exists:
                raise _TargetError(
                    f"未找到指定的嵌套表: {nested_path}"
                )
    elif nested_index_raw is not None:
        nested_index = _parse_int(nested_index_raw, "nested_table_index")
        if nested_index < 0:
            raise _TargetError("nested_table_index 不能为负数")
        specific_nested = True
        found = _locate_nested_path_by_locator(
            table, cell_path_raw, nested_index
        )
        if found is None:
            raise _TargetError("未找到指定的嵌套表")
    elif cell_path_raw and category == "cross_page_table":
        raise _TargetError("跨页表只支持顶层表定位")

    if category == "cross_page_table" and specific_nested:
        raise _TargetError("跨页表只支持顶层表定位")
    return current_index


def _parse_int(value: Any, label: str) -> int:
    if isinstance(value, bool):
        raise _TargetError(f"{label} 非法: {value!r}")
    try:
        return int(value)
    except (TypeError, ValueError) as exc:
        raise _TargetError(f"{label} 非法: {value!r}") from exc


def _locate_nested_path_by_locator(
    table: etree._Element,
    cell_path: List[List[int]],
    nested_index: int,
) -> Optional[List[int]]:
    matches: List[List[int]] = []
    for _child, nested_path, cell_chain in _iter_nested_tables(table):
        if nested_path[-1] != nested_index:
            continue
        if cell_path and _norm_path_list(cell_chain) != cell_path:
            continue
        matches.append(nested_path)
    if not matches:
        raise _TargetError("未找到指定的嵌套表")
    if len(matches) > 1:
        raise _TargetError("嵌套表定位存在多个候选")
    return matches[0]
