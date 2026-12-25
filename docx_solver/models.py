from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional


class DocxSolverError(Exception):
    pass


class TocNotFoundError(DocxSolverError):
    pass


class InvalidDocxError(DocxSolverError):
    pass


class SignedDocxError(DocxSolverError):
    pass


@dataclass(frozen=True)
class HeadingStyleSpec:
    style_id: Optional[str] = None
    name: Optional[str] = None
    size_half_points: Optional[int] = None
    bold: bool = True


@dataclass
class DocxTocFixConfig:
    heading_styles: Dict[int, HeadingStyleSpec] = field(default_factory=dict)
    match_threshold: float = 0.8
    clear_direct_formatting: bool = True
    allow_signed_docx: bool = False

    def style_spec(self, level: int) -> HeadingStyleSpec:
        spec = self.heading_styles.get(level)
        if spec is not None:
            return spec
        size = {1: 32, 2: 26, 3: 24, 4: 22}.get(level, 22)
        return HeadingStyleSpec(
            style_id=f"Heading{level}",
            name=f"heading {level}",
            size_half_points=size,
            bold=True,
        )

    def is_explicit_style(self, level: int) -> bool:
        return level in self.heading_styles

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "DocxTocFixConfig":
        if not data:
            return cls()
        heading_styles: Dict[int, HeadingStyleSpec] = {}
        raw_styles = data.get("heading_styles") or {}
        if not isinstance(raw_styles, dict):
            raise DocxSolverError("配置项 heading_styles 必须是对象")
        for raw_level, raw_spec in raw_styles.items():
            try:
                level = int(raw_level)
            except (TypeError, ValueError) as exc:
                raise DocxSolverError(
                    f"标题层级配置错误: {raw_level!r}"
                ) from exc
            if not 1 <= level <= 9:
                raise DocxSolverError(f"标题层级必须在 1~9 之间，收到 {level}")
            if isinstance(raw_spec, str):
                raw_spec = {"style_id": raw_spec, "name": None}
            if not isinstance(raw_spec, dict):
                raise DocxSolverError(
                    f"层级 {level} 的标题样式配置必须是对象或字符串"
                )
            heading_styles[level] = HeadingStyleSpec(
                style_id=(
                    str(raw_spec["style_id"])
                    if raw_spec.get("style_id") not in (None, "")
                    else None
                ),
                name=(
                    str(raw_spec["name"])
                    if raw_spec.get("name") not in (None, "")
                    else None
                ),
                size_half_points=(
                    int(raw_spec["size_half_points"])
                    if raw_spec.get("size_half_points") is not None
                    else None
                ),
                bold=bool(raw_spec.get("bold", True)),
            )
        threshold = float(data.get("match_threshold", 0.8))
        return cls(
            heading_styles=heading_styles,
            match_threshold=threshold,
            clear_direct_formatting=bool(
                data.get("clear_direct_formatting", True)
            ),
            allow_signed_docx=bool(data.get("allow_signed_docx", False)),
        )


@dataclass
class HeadingMutation:
    paragraph_index: int
    title: str
    old_style: Optional[str]
    old_level: Optional[int]
    new_style: str
    new_level: int
    matched_by: str

    def to_dict(self) -> Dict[str, Any]:
        return {
            "paragraph_index": self.paragraph_index,
            "title": self.title,
            "old_style": self.old_style,
            "old_level": self.old_level,
            "new_style": self.new_style,
            "new_level": self.new_level,
            "matched_by": self.matched_by,
        }


@dataclass
class AlreadyOkHeading:
    paragraph_index: int
    title: str
    style: Optional[str]
    level: int
    matched_by: str

    def to_dict(self) -> Dict[str, Any]:
        return {
            "paragraph_index": self.paragraph_index,
            "title": self.title,
            "style": self.style,
            "level": self.level,
            "matched_by": self.matched_by,
        }


@dataclass
class UnmatchedTocEntry:
    title: str
    level: int
    reason: str

    def to_dict(self) -> Dict[str, Any]:
        return {"title": self.title, "level": self.level, "reason": self.reason}


@dataclass
class HeadingFixReport:
    toc_entries: int
    fixed: List[HeadingMutation] = field(default_factory=list)
    already_ok: List[AlreadyOkHeading] = field(default_factory=list)
    unmatched: List[UnmatchedTocEntry] = field(default_factory=list)
    created_styles: List[str] = field(default_factory=list)
    modified_existing_styles: List[str] = field(default_factory=list)
    toc_paragraph_count: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "toc_entries": self.toc_entries,
            "fixed_count": len(self.fixed),
            "already_ok_count": len(self.already_ok),
            "unmatched_count": len(self.unmatched),
            "fixed": [item.to_dict() for item in self.fixed],
            "already_ok": [item.to_dict() for item in self.already_ok],
            "unmatched": [item.to_dict() for item in self.unmatched],
            "created_styles": list(self.created_styles),
            "modified_existing_styles": list(self.modified_existing_styles),
            "toc_paragraph_count": self.toc_paragraph_count,
        }


@dataclass
class TocFixResult:
    source: Path
    output: Path
    report: HeadingFixReport


@dataclass
class TocAndSplitResult:
    fix: TocFixResult
    split_outputs: List[Path]


@dataclass
class NestedTableRecord:
    table_index: int
    rows: int
    columns: int
    nested_tables: int
    html_length: int

    def to_dict(self) -> Dict[str, Any]:
        return {
            "table_index": self.table_index,
            "rows": self.rows,
            "columns": self.columns,
            "nested_tables": self.nested_tables,
            "html_length": self.html_length,
        }


@dataclass
class NestedTableReport:
    tables_scanned: int = 0
    converted: List[NestedTableRecord] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "tables_scanned": self.tables_scanned,
            "converted_count": len(self.converted),
            "converted": [item.to_dict() for item in self.converted],
        }


@dataclass
class NestedTableResult:
    source: Path
    output: Path
    report: NestedTableReport
