from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field, fields
from pathlib import Path
from typing import Any, Dict, Optional

from .._env import EnvLookup, parse_bool
from ..errors import ConfigError

_DEFAULT_SIZES = {1: 32, 2: 26, 3: 24, 4: 22}

DOCX_FIELD_ENV_NAMES = {
    "docx_solvers_enabled": ("DOC2LLM_DOCX_SOLVERS_ENABLED",),
    "enable_tables": ("DOC2LLM_ENABLE_TABLES",),
    "process_nested_tables": ("DOC2LLM_PROCESS_NESTED_TABLES",),
    "process_cross_page_tables": ("DOC2LLM_PROCESS_CROSS_PAGE_TABLES",),
    "enable_images": ("DOC2LLM_ENABLE_IMAGES",),
    "enable_headings": ("DOC2LLM_ENABLE_HEADINGS",),
    "enable_toc_heading_levels": ("DOC2LLM_ENABLE_TOC_HEADING_LEVELS",),
    "enable_heading_rule_inference": ("DOC2LLM_ENABLE_HEADING_RULE_INFERENCE",),
    "clear_direct_formatting": ("DOC2LLM_CLEAR_DIRECT_FORMATTING",),
    "table_format": ("DOC2LLM_TABLE_FORMAT",),
    "html_image_mode": ("DOC2LLM_HTML_IMAGE_MODE",),
    "base64_max_bytes": ("DOC2LLM_BASE64_MAX_BYTES",),
    "image_summary_max_calls": ("DOC2LLM_IMAGE_SUMMARY_MAX_CALLS",),
    "heading_max_calls": ("DOC2LLM_HEADING_MAX_CALLS",),
    "recheck_enabled": ("DOC2LLM_RECHECK_ENABLED",),
    "match_threshold": ("DOC2LLM_MATCH_THRESHOLD",),
    "allow_signed_docx": ("DOC2LLM_ALLOW_SIGNED_DOCX",),
}


@dataclass
class HeadingStyleSpec:
    style_id: Optional[str] = None
    name: Optional[str] = None
    size_half_points: Optional[int] = None
    bold: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, raw: Any, *, level: int) -> "HeadingStyleSpec":
        if isinstance(raw, str):
            raw = {"style_id": raw, "name": None}
        if not isinstance(raw, dict):
            raise ConfigError(f"层级 {level} 的标题样式配置必须是对象或字符串")
        style_id = raw.get("style_id")
        name = raw.get("name")
        size = raw.get("size_half_points")
        if size is not None:
            try:
                size = int(size)
            except (TypeError, ValueError) as exc:
                raise ConfigError(f"层级 {level} 的 size_half_points 必须是整数") from exc
            if size <= 0:
                raise ConfigError(f"层级 {level} 的 size_half_points 必须大于 0")
        return cls(
            style_id=str(style_id) if style_id not in (None, "") else None,
            name=str(name) if name not in (None, "") else None,
            size_half_points=size,
            bold=bool(raw.get("bold", True)),
        )


@dataclass
class DocxSolverConfig:
    """DOCX 版本链配置；所有处理开关默认关闭。"""

    docx_solvers_enabled: bool = False
    enable_tables: bool = False
    process_nested_tables: bool = True
    process_cross_page_tables: bool = True
    enable_images: bool = False
    enable_headings: bool = False
    enable_toc_heading_levels: bool = False
    enable_heading_rule_inference: bool = False
    clear_direct_formatting: bool = True
    table_format: str = "native"
    html_image_mode: str = "placeholder"
    base64_max_bytes: int = 102400
    image_summary_max_calls: int = 50
    heading_max_calls: int = 50
    recheck_enabled: bool = True
    heading_styles: Dict[int, HeadingStyleSpec] = field(default_factory=dict)
    match_threshold: float = 0.8
    allow_signed_docx: bool = False

    def style_spec(self, level: int) -> HeadingStyleSpec:
        spec = self.heading_styles.get(level)
        if spec is not None:
            return spec
        return HeadingStyleSpec(
            style_id=f"Heading{level}",
            name=f"heading {level}",
            size_half_points=_DEFAULT_SIZES.get(level, 22),
            bold=True,
        )

    def to_dict(self) -> Dict[str, Any]:
        data = {item.name: getattr(self, item.name) for item in fields(self)}
        data["heading_styles"] = {
            str(level): spec.to_dict()
            for level, spec in sorted(self.heading_styles.items())
        }
        return data

    @classmethod
    def from_dict(
        cls,
        data: Optional[Dict[str, Any]],
        *,
        env_file: Optional[Path] = None,
    ) -> "DocxSolverConfig":
        if data is not None and not isinstance(data, dict):
            raise ConfigError("配置根节点必须是 JSON 对象")
        values: Dict[str, Any] = data or {}
        lookup = EnvLookup(env_file)

        def _raw(name: str, default: Any) -> Any:
            return lookup.raw(
                values, name, default, DOCX_FIELD_ENV_NAMES.get(name)
            )

        heading_styles: Dict[int, HeadingStyleSpec] = {}
        raw_styles = values.get("heading_styles") or {}
        if not isinstance(raw_styles, dict):
            raise ConfigError("配置项 heading_styles 必须是对象")
        for raw_level, raw_spec in raw_styles.items():
            try:
                level = int(raw_level)
            except (TypeError, ValueError) as exc:
                raise ConfigError(f"标题层级配置错误: {raw_level!r}") from exc
            if not 1 <= level <= 9:
                raise ConfigError(f"标题层级必须在 1~9 之间，收到 {level}")
            heading_styles[level] = HeadingStyleSpec.from_dict(raw_spec, level=level)

        table_format = str(_raw("table_format", "native")).strip()
        if table_format not in ("native", "html_text"):
            raise ConfigError(
                f"table_format 仅支持 native / html_text，收到 {table_format!r}"
            )
        html_image_mode = str(_raw("html_image_mode", "placeholder")).strip()
        if html_image_mode not in ("placeholder", "base64"):
            raise ConfigError(
                f"html_image_mode 仅支持 placeholder / base64，收到 {html_image_mode!r}"
            )
        raw_threshold = _raw("match_threshold", 0.8)
        if isinstance(raw_threshold, bool):
            raise ConfigError("match_threshold 必须是数字")
        try:
            match_threshold = float(raw_threshold)
        except (TypeError, ValueError) as exc:
            raise ConfigError("match_threshold 必须是数字") from exc
        if not 0 <= match_threshold <= 1:
            raise ConfigError("match_threshold 必须在 0~1 之间")

        def _int_field(name: str, default: int) -> int:
            raw = _raw(name, default)
            if isinstance(raw, bool):
                raise ConfigError(f"{name} 必须是整数")
            try:
                number = int(raw)
            except (TypeError, ValueError) as exc:
                raise ConfigError(f"{name} 必须是整数") from exc
            if number < 0:
                raise ConfigError(f"{name} 不能为负数")
            return number

        bool_fields = (
            ("docx_solvers_enabled", False),
            ("enable_tables", False),
            ("process_nested_tables", True),
            ("process_cross_page_tables", True),
            ("enable_images", False),
            ("enable_headings", False),
            ("enable_toc_heading_levels", False),
            ("enable_heading_rule_inference", False),
            ("clear_direct_formatting", True),
            ("recheck_enabled", True),
            ("allow_signed_docx", False),
        )
        int_fields = (
            ("base64_max_bytes", 102400),
            ("image_summary_max_calls", 50),
            ("heading_max_calls", 50),
        )
        return cls(
            **{
                name: parse_bool(_raw(name, default), name)
                for name, default in bool_fields
            },
            table_format=table_format,
            html_image_mode=html_image_mode,
            **{name: _int_field(name, default) for name, default in int_fields},
            heading_styles=heading_styles,
            match_threshold=match_threshold,
        )


def load_config(
    path: Optional[Path], *, env_file: Optional[Path] = None
) -> DocxSolverConfig:
    if path is None:
        return DocxSolverConfig.from_dict(None, env_file=env_file)
    path = Path(path).expanduser()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise ConfigError(f"读取配置失败: {exc}") from exc
    return DocxSolverConfig.from_dict(data, env_file=env_file)
