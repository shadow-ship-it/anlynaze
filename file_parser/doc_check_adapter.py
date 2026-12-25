from __future__ import annotations

import dataclasses
import os
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Union

from .errors import FileParserError
from .layout import read_json
from .models import (
    CheckReport,
    Issue,
    ROLE_PROBLEM,
    ROLE_ROUTE,
    STATUS_ISSUES,
    STATUS_OK,
)

_ROUTE_CATEGORIES = {"scanned_pdf", "landscape_pdf"}


def _issue_from_object(raw: Any) -> Issue:
    if isinstance(raw, Issue):
        return raw
    if isinstance(raw, dict):
        category = str(raw.get("category") or "")
        role = raw.get("role")
        if not role:
            role = ROLE_ROUTE if category in _ROUTE_CATEGORIES else ROLE_PROBLEM
        return Issue(
            category=category,
            severity=str(raw.get("severity") or "problem"),
            location=str(raw.get("location") or ""),
            detail=str(raw.get("detail") or ""),
            locator=dict(raw.get("locator") or {}),
            role=str(role),
            action=str(raw.get("action") or ""),
            source=str(raw.get("source") or ""),
        )
    category = str(getattr(raw, "category", "") or "")
    role = getattr(raw, "role", None)
    if not role:
        role = ROLE_ROUTE if category in _ROUTE_CATEGORIES else ROLE_PROBLEM
    locator = getattr(raw, "locator", None)
    return Issue(
        category=category,
        severity=str(getattr(raw, "severity", "problem") or "problem"),
        location=str(getattr(raw, "location", "") or ""),
        detail=str(getattr(raw, "detail", "") or ""),
        locator=dict(locator) if isinstance(locator, dict) else {},
        role=str(role),
        action=str(getattr(raw, "action", "") or ""),
        source=str(getattr(raw, "source", "") or ""),
    )


def _report_from_file_dict(data: Dict[str, Any]) -> CheckReport:
    issues = [
        _issue_from_object(item) for item in (data.get("issues") or [])
    ]
    status = str(data.get("status") or "").lower()
    if not status:
        status = (
            STATUS_ISSUES
            if any(item.is_problem() for item in issues)
            else STATUS_OK
        )
    return CheckReport(
        status=status,
        issues=issues,
        notes=[str(item) for item in (data.get("notes") or [])],
        error=str(data.get("error") or ""),
        source=str(data.get("source") or ""),
        checks=dict(data.get("checks") or {}),
    )


def _report_from_object(obj: Any) -> CheckReport:
    issues = [
        _issue_from_object(item)
        for item in (getattr(obj, "issues", None) or [])
    ]
    status = str(getattr(obj, "status", "") or "").lower()
    if not status:
        status = (
            STATUS_ISSUES
            if any(item.is_problem() for item in issues)
            else STATUS_OK
        )
    raw_checks = getattr(obj, "checks", None)
    checks = dict(raw_checks) if isinstance(raw_checks, dict) else {}
    return CheckReport(
        status=status,
        issues=issues,
        notes=[str(item) for item in (getattr(obj, "notes", None) or [])],
        error=str(getattr(obj, "error", "") or ""),
        source=str(getattr(obj, "source", "") or ""),
        checks=checks,
    )


_CHECK_FIELD_ALIASES = {
    "heading": "headings",
    "image": "images",
    "table": "tables",
}


def resolve_checks(checks: Any = None, report_checks: Any = None) -> Any:
    """优先使用显式 checks，否则从检测报告快照恢复 doc_check.Checks。"""
    for candidate in (checks, report_checks):
        resolved = _coerce_checks(candidate)
        if resolved is not None:
            return resolved
    return None


def _coerce_checks(value: Any) -> Any:
    if value is None:
        return None
    from doc_check.checks import Checks

    if isinstance(value, Checks):
        return value
    if isinstance(value, dict):
        valid = {item.name for item in dataclasses.fields(Checks)}
        kwargs: Dict[str, bool] = {}
        for raw_key, raw_value in value.items():
            key = _CHECK_FIELD_ALIASES.get(str(raw_key), str(raw_key))
            if key in valid:
                kwargs[key] = bool(raw_value)
        if kwargs:
            return Checks(**kwargs)
        return None
    return value


def _iter_file_dicts(data: Dict[str, Any]) -> Iterable[Dict[str, Any]]:
    files = data.get("files")
    if not isinstance(files, list):
        return

    def walk(items: Iterable[Any]) -> Iterable[Dict[str, Any]]:
        for item in items:
            if not isinstance(item, dict):
                continue
            yield item
            members = item.get("members")
            if isinstance(members, list):
                yield from walk(members)

    yield from walk(files)


def _pick_file_entry(
    data: Dict[str, Any], source_docx: Optional[Path]
) -> Dict[str, Any]:
    entries = list(_iter_file_dicts(data))
    if not entries:
        raise FileParserError("检测报告中未找到文件条目")
    if source_docx is not None:
        target = Path(source_docx).expanduser()
        target_name = target.name
        target_resolved = None
        try:
            target_resolved = os.path.normcase(str(target.resolve()))
        except OSError:
            target_resolved = None
        for entry in entries:
            raw_source = entry.get("source")
            if not raw_source:
                continue
            try:
                norm = os.path.normcase(str(Path(str(raw_source)).expanduser().resolve()))
            except OSError:
                norm = ""
            if target_resolved and norm == target_resolved:
                return entry
        named = [
            entry
            for entry in entries
            if str(entry.get("source") or "").replace("\\", "/").endswith(
                "/" + target_name
            )
            or str(entry.get("source") or "") == target_name
            or str(entry.get("relative") or "").replace("\\", "/").endswith(
                "/" + target_name
            )
            or str(entry.get("relative") or "") == target_name
        ]
        if len(named) == 1:
            return named[0]
        if len(named) > 1:
            raise FileParserError(
                f"检测报告中存在多个同名文件条目: {target_name}"
            )
    if len(entries) == 1:
        return entries[0]
    raise FileParserError(
        "检测报告包含多个文件条目，请提供 source_docx 进行匹配"
    )


def load_check_report(
    source: Union[CheckReport, Path, str, Dict[str, Any], Any],
    *,
    source_docx: Optional[Path] = None,
) -> CheckReport:
    """把 doc_check JSON / 对象 / dict 统一转成 CheckReport。"""
    if isinstance(source, CheckReport):
        return source
    if isinstance(source, (str, Path)):
        data = read_json(Path(source))
        return load_check_report(data, source_docx=source_docx)
    if isinstance(source, dict):
        if "files" in source and isinstance(source.get("files"), list):
            entry = _pick_file_entry(source, source_docx)
            merged = dict(entry)
            top_checks = source.get("checks")
            if isinstance(top_checks, dict) and top_checks:
                checks = dict(top_checks)
                if isinstance(merged.get("checks"), dict):
                    checks.update(merged["checks"])
                merged["checks"] = checks
            return _report_from_file_dict(merged)
        return _report_from_file_dict(source)
    if hasattr(source, "issues"):
        return _report_from_object(source)
    raise FileParserError(
        f"无法识别的检测结果类型: {type(source).__name__}"
    )


class DocCheckRechecker:
    """调用现有 doc_check.word.inspect_word 做每趟产出后的复查。"""

    def __init__(
        self,
        checks: Any = None,
        word: Any = None,
        workdir: Optional[Path] = None,
    ) -> None:
        self._checks = _coerce_checks(checks)
        self._word = word
        self._workdir = Path(workdir).expanduser() if workdir else None
        self._temp_dir: Optional[Path] = None
        self._owns_word = False

    def recheck(self, version_path: Path) -> CheckReport:
        from doc_check.checks import Checks
        from doc_check.word import WordSession, inspect_word

        checks = self._checks or Checks()
        if self._word is None:
            self._word = WordSession()
            self._owns_word = True
        workdir = self._workdir
        if workdir is None:
            if self._temp_dir is None:
                self._temp_dir = Path(
                    tempfile.mkdtemp(prefix="file_parser_recheck_")
                )
            workdir = self._temp_dir
        workdir.mkdir(parents=True, exist_ok=True)
        try:
            raw_issues, notes = inspect_word(
                Path(version_path), workdir, self._word, checks
            )
        except Exception as exc:
            raise FileParserError(
                f"doc_check 复查失败: {type(exc).__name__}: {exc}"
            ) from exc
        issues = [_issue_from_object(item) for item in raw_issues]
        status = (
            STATUS_ISSUES
            if any(item.is_problem() for item in issues)
            else STATUS_OK
        )
        snapshot: Dict[str, Any] = {}
        if dataclasses.is_dataclass(checks):
            try:
                snapshot = dataclasses.asdict(checks)
            except Exception:
                snapshot = {}
        return CheckReport(
            status=status,
            issues=issues,
            notes=[str(item) for item in notes],
            source=str(Path(version_path)),
            checks=snapshot,
        )

    def close(self) -> None:
        if self._owns_word and self._word is not None:
            try:
                self._word.close()
            except Exception:
                pass
        self._word = None
        if self._temp_dir is not None:
            shutil.rmtree(self._temp_dir, ignore_errors=True)
            self._temp_dir = None
