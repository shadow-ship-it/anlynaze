from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .errors import FileParserError
from .layout import OutputLayout, read_json, write_json_atomic
from .models import (
    CheckReport,
    ElementRecord,
    VersionRecord,
)

MANIFEST_SCHEMA_VERSION = 1


def _now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


class ManifestStore:
    """读写 manifest.json，并管理元素清单与复查文件。"""

    def __init__(self, layout: OutputLayout, data: Dict[str, Any]) -> None:
        self.layout = layout
        self.data = data
        self._versions: List[VersionRecord] = [
            VersionRecord.from_dict(item)
            for item in (data.get("versions") or [])
        ]

    @classmethod
    def create(
        cls,
        layout: OutputLayout,
        *,
        source_path: Path,
        source_sha256: str,
        config_snapshot: Dict[str, Any],
        initial_report: CheckReport,
        created_at: Optional[str] = None,
    ) -> "ManifestStore":
        now = created_at or _now_iso()
        data: Dict[str, Any] = {
            "schema_version": MANIFEST_SCHEMA_VERSION,
            "tool": "file_parser",
            "created_at": now,
            "updated_at": now,
            "source": {
                "path": str(Path(source_path).expanduser().resolve()),
                "name": Path(source_path).name,
                "sha256": source_sha256,
            },
            "config": dict(config_snapshot or {}),
            "checks": dict(initial_report.checks or {}),
            "initial_check": initial_report.to_dict(),
            "preflight": {"ok": True, "reason": ""},
            "versions": [],
            "inventories": {},
            "element_seq": 0,
            "pass_outcomes": [],
            "skipped_reasons": [],
            "current_version": "",
            "final_version": "",
            "final_docx": "",
            "final_report": "report.json",
            "stats": {},
        }
        return cls(layout, data)

    @classmethod
    def load(cls, layout: OutputLayout) -> "ManifestStore":
        path = layout.manifest_path
        if not path.is_file():
            raise FileParserError(f"manifest 不存在，无法续跑: {path}")
        data = read_json(path)
        if not isinstance(data, dict):
            raise FileParserError(f"manifest 格式非法: {path}")
        if data.get("schema_version") != MANIFEST_SCHEMA_VERSION:
            raise FileParserError(
                "manifest schema_version 不兼容: "
                f"{data.get('schema_version')!r}"
            )
        return cls(layout, data)

    @property
    def versions(self) -> List[VersionRecord]:
        return list(self._versions)

    def set_preflight(self, *, ok: bool, reason: str) -> None:
        self.data["preflight"] = {"ok": bool(ok), "reason": reason or ""}

    def set_inventory(
        self, version_id: str, records: List[ElementRecord]
    ) -> None:
        self.data.setdefault("inventories", {})[version_id] = [
            record.to_dict() for record in records
        ]

    def get_inventory(self, version_id: str) -> List[ElementRecord]:
        raw = (self.data.get("inventories") or {}).get(version_id) or []
        return [
            ElementRecord.from_dict(item)
            for item in raw
            if isinstance(item, dict)
        ]

    def element_seq(self) -> int:
        try:
            return int(self.data.get("element_seq") or 0)
        except (TypeError, ValueError):
            return 0

    def set_element_seq(self, value: int) -> None:
        self.data["element_seq"] = int(value)

    def add_version(self, record: VersionRecord) -> None:
        self._versions.append(record)
        self.data["versions"] = [item.to_dict() for item in self._versions]

    def set_current(self, version_id: str, relative_path: str) -> None:
        self.data["current_version"] = version_id
        self.data["final_version"] = version_id
        self.data["final_docx"] = relative_path

    def add_outcome(self, outcome: Dict[str, Any]) -> None:
        self.data.setdefault("pass_outcomes", []).append(outcome)

    def add_skipped(
        self,
        reason: str,
        *,
        pass_name: str = "",
        version_id: str = "",
        stage: str = "",
        category: str = "",
        location: str = "",
        element_id: str = "",
    ) -> None:
        self.data.setdefault("skipped_reasons", []).append(
            {
                "reason": reason,
                "pass": pass_name,
                "version": version_id,
                "stage": stage,
                "category": category,
                "location": location,
                "element_id": element_id,
            }
        )

    def write_recheck(
        self,
        version_id: str,
        report: CheckReport,
        *,
        rejected: bool = False,
    ) -> Path:
        path = self.layout.recheck_path(version_id, rejected=rejected)
        write_json_atomic(path, report.to_dict())
        return path

    def read_recheck(self, version_id: str) -> Optional[CheckReport]:
        path = self.layout.recheck_path(version_id)
        if not path.is_file():
            return None
        data = read_json(path)
        if not isinstance(data, dict):
            return None
        return CheckReport.from_dict(data)

    def save(self, *, now: Optional[str] = None) -> None:
        stamp = now or _now_iso()
        self.data["updated_at"] = stamp
        write_json_atomic(self.layout.manifest_path, self.data, compact=True)
