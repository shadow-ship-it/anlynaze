from __future__ import annotations

import json
import os
import re
import tempfile
from pathlib import Path
from typing import Any, Optional

from .errors import FileParserError

_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]*$")


def validate_identifier(value: str, label: str = "标识") -> str:
    text = str(value or "")
    if not _SAFE_ID_RE.match(text):
        raise FileParserError(f"{label} 非法: {value!r}")
    return text


def write_json_atomic(path: Path, payload: Any, *, compact: bool = False) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    compact_data: Optional[bytes] = None
    if compact:
        compact_data = (
            json.dumps(
                payload,
                ensure_ascii=False,
                separators=(",", ":"),
                default=str,
            )
            + "\n"
        ).encode("utf-8")
    fd, tmp_name = tempfile.mkstemp(
        prefix=path.name + ".", suffix=".tmp", dir=str(path.parent)
    )
    tmp_path = Path(tmp_name)
    try:
        if compact_data is not None:
            with os.fdopen(fd, "wb") as handle:
                handle.write(compact_data)
        else:
            with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
                json.dump(payload, handle, ensure_ascii=False, indent=2, default=str)
                handle.write("\n")
        os.replace(tmp_path, path)
    except Exception:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise


def read_json(path: Path) -> Any:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise FileParserError(f"读取 JSON 失败 {path}: {exc}") from exc


class OutputLayout:
    """版本链输出目录约定（docx / 后续 PDF 分支共用）。"""

    def __init__(
        self,
        out_dir: Path,
        source: Path,
        *,
        per_source_subdir: bool = True,
    ) -> None:
        self.out_dir = Path(out_dir).expanduser().resolve()
        self.source = Path(source).expanduser()
        stem = self.source.stem or "document"
        self.work_dir = (
            (self.out_dir / stem) if per_source_subdir else self.out_dir
        )
        self.versions_dir = self.work_dir / "versions"
        self.assets_dir = self.work_dir / "assets"
        self.images_dir = self.assets_dir / "images"
        self.recheck_dir = self.work_dir / "recheck"
        self.manifest_path = self.work_dir / "manifest.json"
        self.report_path = self.work_dir / "report.json"
        self.media_index_path = self.assets_dir / "media_index.json"

    def ensure_dirs(self) -> None:
        for directory in (
            self.work_dir,
            self.versions_dir,
            self.assets_dir,
            self.images_dir,
            self.recheck_dir,
        ):
            directory.mkdir(parents=True, exist_ok=True)

    def version_path(self, version_id: str) -> Path:
        safe_id = validate_identifier(version_id, "版本号")
        return self.versions_dir / f"{safe_id}.docx"

    def recheck_path(self, version_id: str, *, rejected: bool = False) -> Path:
        safe_id = validate_identifier(version_id, "版本号")
        suffix = ".rejected.check.json" if rejected else ".check.json"
        return self.recheck_dir / f"{safe_id}{suffix}"

    def resolve_relative(self, relative_path: str) -> Path:
        path = (self.work_dir / relative_path).resolve()
        work = self.work_dir.resolve()
        try:
            path.relative_to(work)
        except ValueError as exc:
            raise FileParserError(f"路径越出输出目录: {relative_path}") from exc
        return path

    def relpath(self, path: Path) -> str:
        resolved = Path(path).resolve()
        work = self.work_dir.resolve()
        try:
            return resolved.relative_to(work).as_posix()
        except ValueError as exc:
            raise FileParserError(f"路径不在输出目录内: {path}") from exc
