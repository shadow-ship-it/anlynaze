from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Optional, Sequence, Tuple

from .._env import EnvLookup, parse_bool
from ..errors import ConfigError

PDF_BASELINE_MODES = ("model", "code", "auto")
TABLE_STRATEGIES = ("strict", "model")
TABLE_FORMATS = ("native", "html_text")

PDF_FIELD_ENV_NAMES: Dict[str, Tuple[str, ...]] = {
    "pdf_baseline": ("DOC2LLM_PDF_BASELINE",),
    "pdf_baseline_strict": ("DOC2LLM_PDF_BASELINE_STRICT",),
    "pdf_baseline_table_strategy": ("DOC2LLM_PDF_BASELINE_TABLE_STRATEGY",),
    "pdf_baseline_cross_page_strategy": (
        "DOC2LLM_PDF_BASELINE_CROSS_PAGE_STRATEGY",
    ),
    "enable_tables": ("DOC2LLM_ENABLE_TABLES",),
    "enable_images": ("DOC2LLM_ENABLE_IMAGES",),
    "enable_headings": ("DOC2LLM_ENABLE_HEADINGS",),
    "enable_toc_heading_levels": ("DOC2LLM_ENABLE_TOC_HEADING_LEVELS",),
    "relevel_b_pages": ("DOC2LLM_RELEVEL_B_PAGES",),
    "figure_ocr_text": ("DOC2LLM_FIGURE_OCR_TEXT",),
    "image_summary_max_calls": ("DOC2LLM_IMAGE_SUMMARY_MAX_CALLS",),
    "heading_max_calls": ("DOC2LLM_HEADING_MAX_CALLS",),
    "figure_concurrency": ("DOC2LLM_FIGURE_CONCURRENCY",),
    "match_threshold": ("DOC2LLM_MATCH_THRESHOLD",),
    "table_format": ("DOC2LLM_TABLE_FORMAT",),
    "image_dpi": ("DOC2LLM_IMAGE_DPI",),
    "recheck_enabled": ("DOC2LLM_RECHECK_ENABLED",),
    "clear_direct_formatting": ("DOC2LLM_CLEAR_DIRECT_FORMATTING",),
    "allow_signed_docx": ("DOC2LLM_ALLOW_SIGNED_DOCX",),
    "pdf_baseline_mineru": ("DOC2LLM_PDF_BASELINE_MINERU",),
    "pdf_baseline_mineru_url": (
        "DOC2LLM_MINERU_URL",
        "DOC2LLM_PDF_BASELINE_MINERU_URL",
    ),
    "pdf_baseline_mineru_timeout": ("DOC2LLM_PDF_BASELINE_MINERU_TIMEOUT",),
    "pdf_baseline_mineru_retries": ("DOC2LLM_PDF_BASELINE_MINERU_RETRIES",),
    "pdf_baseline_mineru_group_contiguous": (
        "DOC2LLM_PDF_BASELINE_MINERU_GROUP_CONTIGUOUS",
    ),
    "pdf_baseline_mineru_min_chars": ("DOC2LLM_PDF_BASELINE_MINERU_MIN_CHARS",),
    "pdf_baseline_mineru_version": (
        "DOC2LLM_MINERU_VERSION",
        "DOC2LLM_PDF_BASELINE_MINERU_VERSION",
    ),
    "pdf_baseline_mineru_model": (
        "DOC2LLM_MINERU_MODEL",
        "DOC2LLM_PDF_BASELINE_MINERU_MODEL",
    ),
    "pdf_baseline_merge_paragraphs": (
        "DOC2LLM_PDF_BASELINE_MERGE_PARAGRAPHS",
    ),
}


@dataclass
class PdfSolverConfig:
    pdf_baseline: str = "auto"
    pdf_baseline_strict: bool = False
    pdf_baseline_table_strategy: str = "strict"
    pdf_baseline_cross_page_strategy: str = "model"
    enable_tables: bool = False
    enable_images: bool = False
    enable_headings: bool = False
    enable_toc_heading_levels: bool = False
    relevel_b_pages: bool = False
    figure_ocr_text: bool = False
    image_summary_max_calls: int = 50
    heading_max_calls: int = 50
    figure_concurrency: int = 1
    match_threshold: float = 0.8
    table_format: str = "native"
    image_dpi: int = 150
    recheck_enabled: bool = True
    clear_direct_formatting: bool = True
    allow_signed_docx: bool = False
    pdf_baseline_mineru: bool = False
    pdf_baseline_mineru_url: str = ""
    pdf_baseline_mineru_timeout: float = 120.0
    pdf_baseline_mineru_retries: int = 1
    pdf_baseline_mineru_group_contiguous: bool = False
    pdf_baseline_mineru_min_chars: int = 20
    pdf_baseline_mineru_version: str = ""
    pdf_baseline_mineru_model: str = ""
    pdf_baseline_merge_paragraphs: bool = False

    def to_dict(self) -> Dict[str, Any]:
        return {
            "pdf_baseline": self.pdf_baseline,
            "pdf_baseline_strict": self.pdf_baseline_strict,
            "pdf_baseline_table_strategy": self.pdf_baseline_table_strategy,
            "pdf_baseline_cross_page_strategy": (
                self.pdf_baseline_cross_page_strategy
            ),
            "enable_tables": self.enable_tables,
            "enable_images": self.enable_images,
            "enable_headings": self.enable_headings,
            "enable_toc_heading_levels": self.enable_toc_heading_levels,
            "relevel_b_pages": self.relevel_b_pages,
            "figure_ocr_text": self.figure_ocr_text,
            "image_summary_max_calls": self.image_summary_max_calls,
            "heading_max_calls": self.heading_max_calls,
            "figure_concurrency": self.figure_concurrency,
            "match_threshold": self.match_threshold,
            "table_format": self.table_format,
            "image_dpi": self.image_dpi,
            "recheck_enabled": self.recheck_enabled,
            "clear_direct_formatting": self.clear_direct_formatting,
            "allow_signed_docx": self.allow_signed_docx,
            "pdf_baseline_mineru": self.pdf_baseline_mineru,
            "pdf_baseline_mineru_url": self.pdf_baseline_mineru_url,
            "pdf_baseline_mineru_timeout": self.pdf_baseline_mineru_timeout,
            "pdf_baseline_mineru_retries": self.pdf_baseline_mineru_retries,
            "pdf_baseline_mineru_group_contiguous": (
                self.pdf_baseline_mineru_group_contiguous
            ),
            "pdf_baseline_mineru_min_chars": self.pdf_baseline_mineru_min_chars,
            "pdf_baseline_mineru_version": self.pdf_baseline_mineru_version,
            "pdf_baseline_mineru_model": self.pdf_baseline_mineru_model,
            "pdf_baseline_merge_paragraphs": self.pdf_baseline_merge_paragraphs,
        }

    @classmethod
    def from_dict(
        cls,
        data: Optional[Dict[str, Any]],
        *,
        env_file: Optional[Path] = None,
    ) -> "PdfSolverConfig":
        if data is not None and not isinstance(data, dict):
            raise ConfigError("配置根节点必须是 JSON 对象")
        values: Dict[str, Any] = data or {}
        lookup = EnvLookup(env_file)

        def _raw(name: str, default: Any, aliases: Sequence[str] = ()) -> Any:
            env_names: Sequence[str] = PDF_FIELD_ENV_NAMES.get(name, ())
            if aliases:
                env_names = tuple(aliases)
            return lookup.raw(values, name, default, env_names)

        def _bool_field(name: str, default: bool) -> bool:
            return parse_bool(_raw(name, default), name)

        def _str_field(name: str, default: str = "") -> str:
            return str(_raw(name, default)).strip()

        baseline = str(_raw("pdf_baseline", "auto") or "auto").strip().lower()
        if baseline not in PDF_BASELINE_MODES:
            raise ConfigError(
                "pdf_baseline 仅支持 model / code / auto，收到 "
                f"{baseline!r}"
            )
        table_strategy = str(
            _raw("pdf_baseline_table_strategy", "strict")
        ).strip().lower()
        if table_strategy not in TABLE_STRATEGIES:
            raise ConfigError(
                "pdf_baseline_table_strategy 仅支持 strict / model，收到 "
                f"{table_strategy!r}"
            )
        cross_strategy = str(
            _raw("pdf_baseline_cross_page_strategy", "model")
        ).strip().lower()
        if cross_strategy not in TABLE_STRATEGIES:
            raise ConfigError(
                "pdf_baseline_cross_page_strategy 仅支持 strict / model，收到 "
                f"{cross_strategy!r}"
            )
        table_format = _str_field("table_format", "native")
        if table_format not in TABLE_FORMATS:
            raise ConfigError(
                f"table_format 仅支持 native / html_text，收到 {table_format!r}"
            )
        raw_dpi = _raw("image_dpi", 150)
        if isinstance(raw_dpi, bool):
            raise ConfigError("image_dpi 必须是整数")
        try:
            image_dpi = int(raw_dpi)
        except (TypeError, ValueError) as exc:
            raise ConfigError("image_dpi 必须是整数") from exc
        if not 36 <= image_dpi <= 600:
            raise ConfigError("image_dpi 必须在 36~600 之间")

        def _int_field(
            name: str, default: int, *, minimum: int = 0
        ) -> int:
            value = _raw(name, default)
            if isinstance(value, bool):
                raise ConfigError(f"{name} 必须是整数")
            try:
                number = int(value)
            except (TypeError, ValueError) as exc:
                raise ConfigError(f"{name} 必须是整数") from exc
            if number < minimum:
                raise ConfigError(
                    f"{name} 不能小于 {minimum}，收到 {number}"
                )
            return number

        image_summary_max_calls = _int_field(
            "image_summary_max_calls", 50
        )
        heading_max_calls = _int_field("heading_max_calls", 50)
        figure_concurrency = _int_field(
            "figure_concurrency", 1, minimum=1
        )
        raw_threshold = _raw("match_threshold", 0.8)
        if isinstance(raw_threshold, bool):
            raise ConfigError("match_threshold 必须是数值")
        try:
            match_threshold = float(raw_threshold)
        except (TypeError, ValueError) as exc:
            raise ConfigError("match_threshold 必须是数值") from exc
        if not 0.0 <= match_threshold <= 1.0:
            raise ConfigError(
                f"match_threshold 必须在 0~1 之间，收到 {match_threshold!r}"
            )
        raw_timeout = _raw("pdf_baseline_mineru_timeout", 120.0)
        if isinstance(raw_timeout, bool):
            raise ConfigError("pdf_baseline_mineru_timeout 必须是数值")
        try:
            mineru_timeout = float(raw_timeout)
        except (TypeError, ValueError) as exc:
            raise ConfigError("pdf_baseline_mineru_timeout 必须是数值") from exc
        if not 0.1 <= mineru_timeout <= 3600.0:
            raise ConfigError("pdf_baseline_mineru_timeout 必须在 0.1~3600 之间")

        return cls(
            pdf_baseline=baseline,
            pdf_baseline_strict=_bool_field("pdf_baseline_strict", False),
            pdf_baseline_table_strategy=table_strategy,
            pdf_baseline_cross_page_strategy=cross_strategy,
            enable_tables=_bool_field("enable_tables", False),
            enable_images=_bool_field("enable_images", False),
            enable_headings=_bool_field("enable_headings", False),
            enable_toc_heading_levels=_bool_field(
                "enable_toc_heading_levels", False
            ),
            relevel_b_pages=_bool_field("relevel_b_pages", False),
            figure_ocr_text=_bool_field("figure_ocr_text", False),
            image_summary_max_calls=image_summary_max_calls,
            heading_max_calls=heading_max_calls,
            figure_concurrency=figure_concurrency,
            match_threshold=match_threshold,
            table_format=table_format,
            image_dpi=image_dpi,
            recheck_enabled=_bool_field("recheck_enabled", True),
            clear_direct_formatting=_bool_field(
                "clear_direct_formatting", True
            ),
            allow_signed_docx=_bool_field("allow_signed_docx", False),
            pdf_baseline_mineru=_bool_field("pdf_baseline_mineru", False),
            pdf_baseline_mineru_url=_str_field("pdf_baseline_mineru_url"),
            pdf_baseline_mineru_timeout=mineru_timeout,
            pdf_baseline_mineru_retries=_int_field(
                "pdf_baseline_mineru_retries", 1
            ),
            pdf_baseline_mineru_group_contiguous=_bool_field(
                "pdf_baseline_mineru_group_contiguous", False
            ),
            pdf_baseline_mineru_min_chars=_int_field(
                "pdf_baseline_mineru_min_chars", 20
            ),
            pdf_baseline_mineru_version=_str_field(
                "pdf_baseline_mineru_version"
            ),
            pdf_baseline_mineru_model=_str_field(
                "pdf_baseline_mineru_model"
            ),
            pdf_baseline_merge_paragraphs=_bool_field(
                "pdf_baseline_merge_paragraphs", False
            ),
        )


def load_pdf_config(
    path: Optional[Path], *, env_file: Optional[Path] = None
) -> PdfSolverConfig:
    if path is None:
        return PdfSolverConfig.from_dict(None, env_file=env_file)
    path = Path(path).expanduser()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise ConfigError(f"读取配置失败: {exc}") from exc
    return PdfSolverConfig.from_dict(data, env_file=env_file)
