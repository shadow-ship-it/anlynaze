# -*- coding: utf-8 -*-
"""检测报告：JSON 完整结果 + 按状态分三张工作表的 xlsx。"""

import dataclasses
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .constants import (
    APP_NAME,
    SEVERITY_PROBLEM,
    STATUS_ISSUES,
    STATUS_OK,
    STATUS_UNSUPPORTED,
    __version__,
)
from .deps import HAS_OPENPYXL
from .logging_setup import LOG
from .models import FileResult, Issue


def _walk_results(results: Sequence[FileResult]):
    for item in results:
        yield item
        yield from _walk_results(item.members)


def _result_dict(item: FileResult) -> Dict[str, Any]:
    data: Dict[str, Any] = {
        "source": str(item.source),
        "relative": item.relative,
        "kind": item.kind,
        "status": item.status,
        "error": item.error,
        "notes": item.notes,
        "issues": [issue.as_dict() for issue in item.issues],
    }
    if item.extracted:
        data["extracted"] = item.extracted
    if item.detected_format:
        data["detected_format"] = item.detected_format
        data["detected_mime"] = item.detected_mime
        data["extension_mismatch"] = item.extension_mismatch
        data["format_warnings"] = item.format_warnings
        data["detection"] = item.detection
    if item.member_of:
        data["member_of"] = item.member_of
    if item.members:
        data["members"] = [_result_dict(member) for member in item.members]
    return data


def _report_rows(results: Sequence[FileResult],
                 parent_archive: str = ""):
    for item in results:
        yield item, parent_archive
        yield from _report_rows(item.members, str(item.source))


REPORT_COLUMNS = ["源文件", "相对路径", "类型", "状态", "问题类别",
                  "问题位置", "问题描述", "备注", "错误",
                  "所属压缩包", "解压路径", "角色", "处理动作"]

# 工作表顺序即 xlsx 中标签页的顺序。
REPORT_SHEETS = (
    ("有问题的", STATUS_ISSUES),
    ("没有问题的", STATUS_OK),
    ("不支持类型的", STATUS_UNSUPPORTED),
)


def _report_row(item: FileResult, issue: Optional[Issue] = None) -> List[str]:
    notes = "；".join(item.notes)
    if issue is None:
        return [str(item.source), item.relative, item.kind, item.status,
                "", "", "", notes, item.error, item.member_of,
                item.extracted, "", ""]
    return [str(item.source), item.relative, item.kind, item.status,
            issue.category, issue.location, issue.detail,
            notes, item.error, item.member_of, item.extracted,
            issue.role, issue.action]


def _collect_report_rows(
    results: Sequence[FileResult],
) -> Dict[str, List[List[str]]]:
    buckets: Dict[str, List[List[str]]] = {status: []
                                           for _, status in REPORT_SHEETS}
    for item, _parent in _report_rows(results):
        target = buckets.get(item.status, buckets[STATUS_UNSUPPORTED])
        if item.issues:
            for issue in item.issues:
                target.append(_report_row(item, issue))
        else:
            target.append(_report_row(item))
    return buckets


_ILLEGAL_XLSX_CHARS = re.compile(r"[\000-\010]|[\013-\014]|[\016-\037]")


def _xlsx_safe(value: Any) -> Any:
    """Drop control characters openpyxl refuses to write into cells."""
    if isinstance(value, str):
        return _ILLEGAL_XLSX_CHARS.sub(" ", value)
    return value


def _write_xlsx_report(path: Path,
                       buckets: Dict[str, List[List[str]]]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    workbook = Workbook()
    workbook.remove(workbook.active)
    header_font = Font(bold=True)
    widths = (46, 34, 10, 12, 16, 24, 56, 30, 30, 34, 40, 12, 30)
    for title, status in REPORT_SHEETS:
        sheet = workbook.create_sheet(title=title)
        sheet.append(REPORT_COLUMNS)
        for cell in sheet[1]:
            cell.font = header_font
        for row in buckets.get(status, []):
            sheet.append([_xlsx_safe(value) for value in row])
        sheet.freeze_panes = "A2"
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(index)].width = width
    workbook.save(str(path))


def write_reports(outdir: Path, inputs: Sequence[str],
                  results: Sequence[FileResult],
                  checks: Any = None) -> None:
    counts = {
        "total": len(results),
        "ok": sum(1 for item in results if item.status == STATUS_OK),
        "issues": sum(1 for item in results if item.status == STATUS_ISSUES),
        "unsupported": sum(1 for item in results
                           if item.status == STATUS_UNSUPPORTED),
    }
    members = [member for item in results
               for member in _walk_results(item.members)]
    member_counts = {
        "total": len(members),
        "ok": sum(1 for item in members if item.status == STATUS_OK),
        "issues": sum(1 for item in members if item.status == STATUS_ISSUES),
        "unsupported": sum(1 for item in members
                           if item.status == STATUS_UNSUPPORTED),
    }
    categories: Counter = Counter()
    for item in _walk_results(results):
        for issue in item.issues:
            if issue.severity == SEVERITY_PROBLEM:
                categories[issue.category] += 1

    checks_snapshot: Dict[str, bool] = {}
    if dataclasses.is_dataclass(checks):
        try:
            checks_snapshot = {
                str(key): bool(value)
                for key, value in dataclasses.asdict(checks).items()
            }
        except Exception:
            checks_snapshot = {}
    elif isinstance(checks, dict):
        checks_snapshot = {
            str(key): bool(value) for key, value in checks.items()
        }
    report = {
        "tool": APP_NAME,
        "version": __version__,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "outdir": str(outdir),
        "inputs": [str(Path(item).expanduser().resolve()) for item in inputs],
        "checks": checks_snapshot,
        "counts": counts,
        "member_counts": member_counts,
        "problem_categories": dict(categories),
        "files": [_result_dict(item) for item in results],
    }
    json_path = outdir / "inspection_report.json"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2),
                         encoding="utf-8")
    LOG.info("检测报告: %s", json_path)

    xlsx_path = outdir / "inspection_report.xlsx"
    if HAS_OPENPYXL:
        _write_xlsx_report(xlsx_path, _collect_report_rows(results))
        LOG.info("检测报告: %s", xlsx_path)
    else:
        LOG.warning("缺少 openpyxl，未生成 xlsx 报告（pip install openpyxl）: %s",
                    xlsx_path)
