from __future__ import annotations

import copy
from typing import Any, Dict, List, Optional, Sequence, Tuple

from lxml import etree

from ..xmlutil import w
from .table_relations import (
    _iter_nested_tables,
    _lookup_table_id,
    _row_cells,
    _table_rows,
)

_TRPR_AFTER_TBLHEADER = {
    w("tblCellSpacing"),
    w("jc"),
    w("hidden"),
    w("ins"),
    w("del"),
    w("trPrChange"),
}


def _table_invariants(table: etree._Element) -> Dict[str, Any]:
    rows = _table_rows(table)
    content = tuple(
        (node.tag, node.text or "")
        for node in table.iter()
        if isinstance(node.tag, str)
        and node.tag in (
            w("t"), w("tbl"), w("drawing"), w("pict"),
            w("object"), w("oMath"), w("oMathPara"),
        )
    )
    grid = table.find(w("tblGrid"))
    return {
        "rows": len(rows),
        "cells": tuple(len(_row_cells(row)) for row in rows),
        "content": content,
        "grid_cols": len(grid.findall(w("gridCol"))) if grid is not None else 0,
        "headers": tuple(
            index for index, row in enumerate(rows) if _is_tbl_header_on(row)
        ),
    }


def _invariant_violation(
    before: Dict[str, Any], after: Dict[str, Any]
) -> str:
    if before["rows"] != after["rows"]:
        return f"表结构保护：行数变化（{before['rows']} -> {after['rows']}）"
    if before["cells"] != after["cells"]:
        return f"表结构保护：单元格数量变化（{before['cells']} -> {after['cells']}）"
    if before["content"] != after["content"]:
        return "表结构保护：单元格内容或内嵌对象发生变化"
    if after["grid_cols"] < before["grid_cols"]:
        return (
            "表结构保护：tblGrid 列数被裁剪"
            f"（{before['grid_cols']} -> {after['grid_cols']}）"
        )
    removed_headers = [
        index for index in before["headers"] if index not in after["headers"]
    ]
    if removed_headers:
        return f"表结构保护：已有 tblHeader 被移除（行 {removed_headers}）"
    return ""


def _restore_table(table: etree._Element, original: etree._Element) -> None:
    table.attrib.clear()
    table.attrib.update(original.attrib)
    for child in list(table):
        table.remove(child)
    for child in list(original):
        table.append(child)


def _normalize_table_structure(
    table: etree._Element, *, vetoes: Optional[List[str]] = None
) -> List[str]:
    before = _table_invariants(table)
    original = copy.deepcopy(table)
    changes: List[str] = []
    rows = _table_rows(table)
    for row in rows:
        changes.extend(_normalize_row_cells(row))
    changes.extend(_align_table_grid(table, rows))
    reason = _invariant_violation(before, _table_invariants(table))
    if reason:
        _restore_table(table, original)
        if vetoes is not None:
            vetoes.append(reason)
        return []
    return changes


def _normalize_table_tree(
    table: etree._Element, *, top_index: int,
    table_ids: Dict[Tuple[Any, ...], str],
    vetoes: Optional[List[str]] = None,
) -> List[Dict[str, Any]]:
    entries: List[Tuple[etree._Element, List[int], List[List[int]]]] = [
        (table, [], [])
    ]
    entries.extend(
        (nested, list(nested_path), [list(step) for step in cell_chain])
        for nested, nested_path, cell_chain in _iter_nested_tables(table)
    )
    records: List[Dict[str, Any]] = []
    for current, nested_path, cell_path in entries:
        changes = _normalize_table_structure(current, vetoes=vetoes)
        if not changes:
            continue
        records.append({
            "element_id": _lookup_table_id(
                table_ids, top_index, cell_path, nested_path),
            "table_index": top_index,
            "cell_path": [list(step) for step in cell_path],
            "nested_table_path": list(nested_path),
            "changes": list(changes),
        })
    return records


def _apply_tbl_header(
    table: etree._Element,
) -> Tuple[List[int], List[int]]:
    rows = _table_rows(table)
    if not rows:
        return [], []
    before = [i for i, row in enumerate(rows) if _is_tbl_header_on(row)]
    target_indices = [] if 0 in before else [0]
    after_now = {i for i in target_indices if _is_tbl_header_on(rows[i])}
    added = [i for i in target_indices if i not in after_now]
    for index in added:
        _set_tbl_header_on(rows[index])
    final = [i for i, row in enumerate(rows) if _is_tbl_header_on(row)]
    return final, added


def _normalize_row_cells(row: etree._Element) -> List[str]:
    changes: List[str] = []
    for cell in _row_cells(row):
        tcpr = cell.find(w("tcPr"))
        if tcpr is None:
            continue
        span_el = tcpr.find(w("gridSpan"))
        if span_el is not None:
            raw = span_el.get(w("val"))
            try:
                span = int((raw or "").strip())
            except (TypeError, ValueError):
                span = None
            if span is None or span <= 1:
                tcpr.remove(span_el)
                changes.append("remove_degenerate_gridSpan")
            else:
                normalized = str(span)
                if raw != normalized:
                    span_el.set(w("val"), normalized)
                    changes.append("normalize_gridSpan_value")
        vmerge = tcpr.find(w("vMerge"))
        if vmerge is not None:
            raw_val = vmerge.get(w("val"))
            if raw_val is None or not raw_val.strip():
                continue
            lowered = raw_val.strip().lower()
            if lowered == "continue":
                del vmerge.attrib[w("val")]
                changes.append("normalize_vMerge")
            elif lowered == "restart":
                if raw_val != "restart":
                    vmerge.set(w("val"), "restart")
                    changes.append("normalize_vMerge")
    return changes


def _align_table_grid(
    table: etree._Element, rows: Sequence[etree._Element]
) -> List[str]:
    changes: List[str] = []
    required = 0
    has_cells = False
    for row in rows:
        cells = _row_cells(row)
        if cells:
            has_cells = True
        span_total = sum(_cell_span(cell) for cell in cells)
        before = _trpr_int(row, "gridBefore")
        after = _trpr_int(row, "gridAfter")
        required = max(required, span_total + before + after)
    if not has_cells or required <= 0:
        return changes

    tbl_grid = table.find(w("tblGrid"))
    if tbl_grid is None:
        tbl_grid = etree.Element(w("tblGrid"))
        tbl_pr = table.find(w("tblPr"))
        position = table.index(tbl_pr) + 1 if tbl_pr is not None else 0
        table.insert(position, tbl_grid)
        changes.append("add_tblGrid")

    cols = tbl_grid.findall(w("gridCol"))
    if len(cols) < required:
        template = cols[-1] if cols else None
        for _ in range(required - len(cols)):
            new_col = etree.Element(w("gridCol"))
            if template is not None:
                width = template.get(w("w"))
                if width is not None:
                    new_col.set(w("w"), width)
            tbl_grid.append(new_col)
        changes.append("extend_tblGrid")
    return changes


def _trpr_int(row: etree._Element, name: str) -> int:
    trpr = row.find(w("trPr"))
    if trpr is None:
        return 0
    node = trpr.find(w(name))
    if node is None:
        return 0
    try:
        return max(0, int((node.get(w("val")) or "0").strip()))
    except (TypeError, ValueError):
        return 0


def _cell_span(cell: etree._Element) -> int:
    span = _grid_span_value(cell)
    if span is None or span <= 1:
        return 1
    return span


def _is_tbl_header_on(row: etree._Element) -> bool:
    trpr = row.find(w("trPr"))
    if trpr is None:
        return False
    node = trpr.find(w("tblHeader"))
    if node is None:
        return False
    raw = node.get(w("val"))
    if raw is None or not raw.strip():
        return True
    return raw.strip().lower() not in ("0", "false", "off")


def _set_tbl_header_on(row: etree._Element) -> bool:
    trpr = row.find(w("trPr"))
    if trpr is None:
        trpr = etree.Element(w("trPr"))
        header_ex = row.find(w("tblPrEx"))
        row.insert(1 if header_ex is not None else 0, trpr)
    node = trpr.find(w("tblHeader"))
    if node is not None:
        if _is_tbl_header_on(row):
            return False
        if w("val") in node.attrib:
            del node.attrib[w("val")]
        return True
    node = etree.Element(w("tblHeader"))
    position = len(trpr)
    for index, child in enumerate(trpr):
        if isinstance(child.tag, str) and child.tag in _TRPR_AFTER_TBLHEADER:
            position = index
            break
    trpr.insert(position, node)
    return True


def _grid_span_value(cell: etree._Element) -> Optional[int]:
    tcpr = cell.find(w("tcPr"))
    if tcpr is None:
        return None
    span_el = tcpr.find(w("gridSpan"))
    if span_el is None:
        return None
    raw = span_el.get(w("val"))
    try:
        return int((raw or "").strip())
    except (TypeError, ValueError):
        return None
