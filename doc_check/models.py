# -*- coding: utf-8 -*-
"""检测结果数据结构。"""

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List

from .constants import (
    ROLE_INFO,
    ROLE_PROBLEM,
    ROLE_ROUTE,
    SEVERITY_PROBLEM,
    STATUS_ISSUES,
    STATUS_OK,
)
from .registry import get_category


@dataclass
class Issue:
    category: str
    location: str
    detail: str
    severity: str = SEVERITY_PROBLEM
    locator: Dict[str, Any] = field(default_factory=dict)
    role: str = ROLE_PROBLEM
    action: str = ""

    def __post_init__(self) -> None:
        spec = get_category(self.category)
        if spec is not None:
            self.role = spec.role
            if not self.action:
                self.action = spec.action
        elif self.role not in (ROLE_PROBLEM, ROLE_ROUTE, ROLE_INFO):
            self.role = ROLE_PROBLEM

    def as_dict(self) -> Dict[str, Any]:
        return {
            "category": self.category,
            "severity": self.severity,
            "location": self.location,
            "detail": self.detail,
            "locator": dict(self.locator or {}),
            "role": self.role,
            "action": self.action,
        }


@dataclass
class FileResult:
    source: Path
    relative: str
    kind: str
    status: str = STATUS_OK
    issues: List[Issue] = field(default_factory=list)
    error: str = ""
    notes: List[str] = field(default_factory=list)
    extracted: str = ""
    member_of: str = ""
    members: List["FileResult"] = field(default_factory=list)
    detected_format: str = ""
    detected_mime: str = ""
    extension_mismatch: bool = False
    format_warnings: List[Dict[str, Any]] = field(default_factory=list)
    detection: Dict[str, Any] = field(default_factory=dict)

    def finish(self) -> "FileResult":
        if any(issue.severity == SEVERITY_PROBLEM for issue in self.issues):
            self.status = STATUS_ISSUES
        else:
            self.status = STATUS_OK
        return self


def _error_reason(exc: BaseException) -> str:
    """异常消息为空时至少记录异常类型，避免报告里出现空原因。"""
    message = str(exc).strip()
    return message or type(exc).__name__


def _append_error(result: FileResult, message: str) -> None:
    result.error = "；".join(item for item in (result.error, message) if item)
