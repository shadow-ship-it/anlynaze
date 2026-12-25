from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, Iterable, Iterator, List, Optional, Tuple

SEVERITY_PROBLEM = "problem"
ROLE_PROBLEM = "problem"
ROLE_ROUTE = "route"
ROLE_INFO = "info"
STATUS_OK = "ok"
STATUS_ISSUES = "issues"
STATUS_UNSUPPORTED = "unsupported"


@dataclass
class Issue:
    category: str
    severity: str = SEVERITY_PROBLEM
    location: str = ""
    detail: str = ""
    locator: Dict[str, Any] = field(default_factory=dict)
    role: str = ROLE_PROBLEM
    action: str = ""
    source: str = ""

    def is_problem(self) -> bool:
        return self.severity == SEVERITY_PROBLEM and self.role == ROLE_PROBLEM

    def to_dict(self) -> Dict[str, Any]:
        return {
            "category": self.category,
            "severity": self.severity,
            "location": self.location,
            "detail": self.detail,
            "locator": dict(self.locator or {}),
            "role": self.role,
            "action": self.action,
            "source": self.source,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "Issue":
        category = str(data.get("category") or "")
        role = str(data.get("role") or ROLE_PROBLEM)
        return cls(
            category=category,
            severity=str(data.get("severity") or SEVERITY_PROBLEM),
            location=str(data.get("location") or ""),
            detail=str(data.get("detail") or ""),
            locator=dict(data.get("locator") or {}),
            role=role,
            action=str(data.get("action") or ""),
            source=str(data.get("source") or ""),
        )


class IssueSet:
    """检测问题集合，供 Pass.enabled 与处理趟筛选使用。"""

    def __init__(self, issues: Iterable[Issue]) -> None:
        self.issues: List[Issue] = list(issues)

    def __iter__(self) -> Iterator[Issue]:
        return iter(self.issues)

    def __len__(self) -> int:
        return len(self.issues)

    def problems(self) -> List[Issue]:
        return [item for item in self.issues if item.is_problem()]

    def filter(
        self,
        *,
        category: Optional[str] = None,
        role: Optional[str] = None,
        categories: Optional[Iterable[str]] = None,
    ) -> List[Issue]:
        wanted = set(categories) if categories is not None else None
        result: List[Issue] = []
        for item in self.issues:
            if category is not None and item.category != category:
                continue
            if wanted is not None and item.category not in wanted:
                continue
            if role is not None and item.role != role:
                continue
            result.append(item)
        return result

    def by_category(self, category: str) -> List[Issue]:
        return self.filter(category=category)

    def has(self, *categories: str) -> bool:
        wanted = set(categories)
        return any(
            item.is_problem() and item.category in wanted
            for item in self.issues
        )

    def categories(self, *, role: Optional[str] = None) -> set:
        return {
            item.category
            for item in self.issues
            if role is None or item.role == role
        }


@dataclass
class CheckReport:
    status: str = STATUS_ISSUES
    issues: List[Issue] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)
    error: str = ""
    source: str = ""
    checks: Dict[str, Any] = field(default_factory=dict)

    @property
    def issue_set(self) -> IssueSet:
        return IssueSet(self.issues)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "status": self.status,
            "issues": [item.to_dict() for item in self.issues],
            "notes": list(self.notes),
            "error": self.error,
            "source": self.source,
            "checks": dict(self.checks or {}),
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "CheckReport":
        raw_issues = data.get("issues") or []
        issues = [
            item if isinstance(item, Issue) else Issue.from_dict(item)
            for item in raw_issues
        ]
        return cls(
            status=str(data.get("status") or "").lower() or _derive_status(issues),
            issues=issues,
            notes=[str(item) for item in (data.get("notes") or [])],
            error=str(data.get("error") or ""),
            source=str(data.get("source") or ""),
            checks=dict(data.get("checks") or {}),
        )


def _derive_status(issues: List[Issue]) -> str:
    return STATUS_ISSUES if any(item.is_problem() for item in issues) else STATUS_OK


@dataclass
class ElementRecord:
    element_id: str = ""
    kind: str = ""
    path_tokens: List[List[Any]] = field(default_factory=list)
    locator: Dict[str, Any] = field(default_factory=dict)
    fingerprint: str = ""
    text_hash: str = ""
    para_id: Optional[str] = None
    origin: str = "v0"
    pass_name: str = ""
    text_preview: str = ""
    style_id: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "element_id": self.element_id,
            "kind": self.kind,
            "path_tokens": [list(step) for step in self.path_tokens],
            "locator": dict(self.locator or {}),
            "fingerprint": self.fingerprint,
            "text_hash": self.text_hash,
            "para_id": self.para_id,
            "origin": self.origin,
            "pass_name": self.pass_name,
            "text_preview": self.text_preview,
            "style_id": self.style_id,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "ElementRecord":
        return cls(
            element_id=str(data.get("element_id") or ""),
            kind=str(data.get("kind") or ""),
            path_tokens=[
                list(step) for step in (data.get("path_tokens") or [])
            ],
            locator=dict(data.get("locator") or {}),
            fingerprint=str(data.get("fingerprint") or ""),
            text_hash=str(data.get("text_hash") or ""),
            para_id=(
                str(data["para_id"])
                if data.get("para_id") is not None
                else None
            ),
            origin=str(data.get("origin") or "v0"),
            pass_name=str(data.get("pass_name") or ""),
            text_preview=str(data.get("text_preview") or ""),
            style_id=str(data.get("style_id") or ""),
        )


@dataclass
class LocateOutcome:
    status: str
    element: Any = None
    record: Optional[ElementRecord] = None
    reason: str = ""

    @property
    def ok(self) -> bool:
        return self.status == "ok" and self.element is not None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "status": self.status,
            "reason": self.reason,
            "element_id": self.record.element_id if self.record else "",
            "record": self.record.to_dict() if self.record else None,
        }


@dataclass
class Mutation:
    element_id: str = ""
    action: str = ""
    location: str = ""
    category: str = ""
    before: Any = None
    after: Any = None
    provenance: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "element_id": self.element_id,
            "action": self.action,
            "location": self.location,
            "category": self.category,
            "before": self.before,
            "after": self.after,
            "provenance": dict(self.provenance or {}),
        }


@dataclass
class SkippedItem:
    reason: str
    category: str = ""
    location: str = ""
    element_id: str = ""
    detail: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "reason": self.reason,
            "category": self.category,
            "location": self.location,
            "element_id": self.element_id,
            "detail": dict(self.detail or {}),
        }


@dataclass
class ModelCallStats:
    calls: int = 0
    failures: int = 0
    cache_hits: int = 0
    duration_seconds: float = 0.0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "calls": self.calls,
            "failures": self.failures,
            "cache_hits": self.cache_hits,
            "duration_seconds": self.duration_seconds,
        }


@dataclass
class PassResult:
    changed: bool = False
    mutations: List[Mutation] = field(default_factory=list)
    skipped: List[SkippedItem] = field(default_factory=list)
    unresolved: List[SkippedItem] = field(default_factory=list)
    model_calls: ModelCallStats = field(default_factory=ModelCallStats)
    issues_consumed: List[Dict[str, Any]] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)
    extra: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "changed": self.changed,
            "mutations": [item.to_dict() for item in self.mutations],
            "skipped": [item.to_dict() for item in self.skipped],
            "unresolved": [item.to_dict() for item in self.unresolved],
            "model_calls": self.model_calls.to_dict(),
            "issues_consumed": list(self.issues_consumed),
            "notes": list(self.notes),
            "extra": dict(self.extra or {}),
        }


@dataclass
class QualityGateResult:
    accepted: bool = True
    reasons: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "accepted": self.accepted,
            "reasons": list(self.reasons),
        }


@dataclass
class BaselineResult:
    """v0 基线生成结果（PDF 分支由调用方注入生成器时使用）。"""

    changed: bool = True
    details: Dict[str, Any] = field(default_factory=dict)
    notes: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "changed": self.changed,
            "details": dict(self.details or {}),
            "notes": list(self.notes),
        }


@dataclass
class VersionRecord:
    version_id: str
    path: str
    sha256: str
    parent: Optional[str] = None
    pass_name: str = ""
    created_at: str = ""
    element_count: int = 0
    details: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "version_id": self.version_id,
            "path": self.path,
            "sha256": self.sha256,
            "parent": self.parent,
            "pass_name": self.pass_name,
            "created_at": self.created_at,
            "element_count": self.element_count,
            "details": dict(self.details or {}),
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "VersionRecord":
        return cls(
            version_id=str(data.get("version_id") or ""),
            path=str(data.get("path") or ""),
            sha256=str(data.get("sha256") or ""),
            parent=(
                str(data["parent"]) if data.get("parent") is not None else None
            ),
            pass_name=str(data.get("pass_name") or ""),
            created_at=str(data.get("created_at") or ""),
            element_count=int(data.get("element_count") or 0),
            details=dict(data.get("details") or {}),
        )


@dataclass
class VersionChainResult:
    final_docx: Path
    final_version: str
    versions: List[VersionRecord]
    manifest: Dict[str, Any]
    manifest_path: Path
    recheck_reports: Dict[str, CheckReport]
    skipped_reasons: List[str]
    stats: Dict[str, Any]
    report: Dict[str, Any]
    work_dir: Path
