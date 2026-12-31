# -*- coding: utf-8 -*-
"""Excel 检测：合并单元格与表头位置。"""

from pathlib import Path
from typing import Any, List, Optional, Tuple

from .checks import Checks
from .deps import HAS_OPENPYXL, HAS_XLRD, openpyxl, xlrd
from .errors import CheckError
from .models import Issue
from .utils import _cell_ref, _not_empty


def _detect_header_row(rows: List[List[Any]], scan_limit: int = 40) -> Optional[int]:
    """返回疑似表头所在行（0 基），找不到返回 None。"""
    first = next(
        (index for index, row in enumerate(rows)
         if any(_not_empty(value) for value in row)),
        None,
    )
    if first is None:
        return None

    for index in range(first, min(len(rows), first + scan_limit)):
        values = [value for value in rows[index] if _not_empty(value)]
        if len(values) < 2:
            continue
        text_values = [value for value in values if isinstance(value, str)]
        if len(text_values) < max(2, int(len(values) * 0.6)):
            continue
        cleaned = [value.strip() for value in text_values if value.strip()]
        if len(cleaned) != len(text_values):
            continue
        if len(set(cleaned)) < len(cleaned):
            continue
        if any(len(value) > 40 for value in cleaned):
            continue
        following = next(
            (row_index for row_index in range(index + 1, len(rows))
             if any(_not_empty(value) for value in rows[row_index])),
            None,
        )
        if following is None:
            continue
        return index
    return None


def _header_issue(sheet_name: str, rows: List[List[Any]]) -> Optional[Issue]:
    header = _detect_header_row(rows)
    if header is None or header == 0:
        return None
    return Issue(
        category="header_not_first_row",
        location="工作表 %s" % sheet_name,
        detail="列名（表头）疑似位于第 %d 行，首行不是列名" % (header + 1),
    )


def _merged_issue(sheet_name: str, ranges: List[str]) -> Optional[Issue]:
    if not ranges:
        return None
    preview = "、".join(ranges[:10]) + ("…" if len(ranges) > 10 else "")
    return Issue(
        category="merged_cells",
        location="工作表 %s" % sheet_name,
        detail="存在 %d 个合并单元格区域：%s" % (len(ranges), preview),
    )


def inspect_xlsx(path: Path,
                 checks: Optional[Checks] = None) -> Tuple[List[Issue], List[str]]:
    if not HAS_OPENPYXL:
        raise CheckError("缺少 openpyxl，请运行 pip install openpyxl")
    if checks is None:
        checks = Checks()
    issues: List[Issue] = []
    workbook = openpyxl.load_workbook(str(path), data_only=True, read_only=False)
    try:
        for sheet in workbook.worksheets:
            max_row = min(sheet.max_row or 1, 200)
            max_col = min(sheet.max_column or 1, 100)
            rows: List[List[Any]] = []
            for row in sheet.iter_rows(min_row=1, max_row=max_row,
                                       max_col=max_col, values_only=True):
                rows.append(list(row))
            if checks.excel_header:
                header = _header_issue(sheet.title, rows)
                if header is not None:
                    issues.append(header)
            if checks.excel_merged:
                merged = _merged_issue(
                    sheet.title,
                    [str(item) for item in sheet.merged_cells.ranges])
                if merged is not None:
                    issues.append(merged)
    finally:
        workbook.close()
    return issues, []


def inspect_xls(path: Path,
                checks: Optional[Checks] = None) -> Tuple[List[Issue], List[str]]:
    if not HAS_XLRD:
        raise CheckError("缺少 xlrd，请运行 pip install xlrd")
    if checks is None:
        checks = Checks()
    issues: List[Issue] = []
    try:
        book = xlrd.open_workbook(str(path), formatting_info=True)
    except Exception:
        # 极少数 .xls 不支持读取格式信息，退化为纯值读取（合并单元格将无法检测）
        book = xlrd.open_workbook(str(path))
    for sheet in book.sheets():
        max_row = min(sheet.nrows, 200)
        max_col = min(sheet.ncols, 100)
        rows = [sheet.row_values(row_index, 0, max_col)
                for row_index in range(max_row)]
        if checks.excel_header:
            header = _header_issue(sheet.name, rows)
            if header is not None:
                issues.append(header)
        if checks.excel_merged:
            ranges: List[str] = []
            for rlo, rhi, clo, chi in sheet.merged_cells:
                if (rhi - rlo) * (chi - clo) <= 1:
                    continue
                ranges.append("%s:%s" % (_cell_ref(rlo, clo),
                                         _cell_ref(rhi - 1, chi - 1)))
            merged = _merged_issue(sheet.name, ranges)
            if merged is not None:
                issues.append(merged)
    return issues, []
