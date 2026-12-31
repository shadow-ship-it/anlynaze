from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Tuple

from doc2llm.exceptions import ConfigError, LLMConfigError, PDFParseError
from doc2llm.formats import INPUT_SUFFIXES

VALID_MODES = ("auto", "hybrid", "vision")
VALID_ON_PAGE_ERROR = ("abort", "image", "code", "placeholder")
VALID_FIGURE_TEXT_MODES = ("caption", "paragraph", "both")
VALID_TABLE_FORMATS = ("native", "html", "html_text")
VALID_TABLE_REGION_SOURCES = ("auto", "model", "code")
VALID_HEADING_LEVEL_STRATEGIES = ("model", "hybrid")

_STEM_SANITIZE_RE = re.compile(r"[^\w.\-]+")
_QWEN3_RE = re.compile(r"qwen[-_ ]?3", re.IGNORECASE)
_QWEN3_DEFAULT_MAX_TOKENS = 8192


def is_qwen3_model(model: str) -> bool:
    """Detect Qwen3-family names, including vendor-prefixed deployments."""
    return bool(_QWEN3_RE.search((model or "").strip()))


def _safe_run_stem(stem: str) -> str:
    """Sanitize a PDF stem without allowing ``.``/``..`` as a path component."""
    cleaned = _STEM_SANITIZE_RE.sub("_", stem) or "document"
    if cleaned in (".", ".."):
        return "document"
    return cleaned


@dataclass
class Config:
    pdf_path: Path
    output_path: Optional[Path] = None
    model: str = ""
    base_url: Optional[str] = None
    api_key: Optional[str] = None
    mode: str = "auto"
    dpi: int = 150
    max_image_side: int = 2048
    pages: Optional[str] = None
    batch_pages: bool = True
    merge_images: bool = False
    max_input_tokens: int = 32000
    input_paths: Tuple[Path, ...] = ()
    workdir: Optional[Path] = None
    resume: bool = False
    dry_run: bool = False
    on_page_error: str = "abort"
    figure_text_mode: str = "caption"
    figure_ocr_text: bool = False
    figure_concurrency: int = 3
    table_format: str = "native"
    decompose: bool = False
    table_region_source: str = "auto"
    heading_level_strategy: str = "model"
    toc_heading_levels: bool = False
    title_heading: bool = False
    image_heading_plan_b: bool = True
    code_table_html: bool = False
    split_levels: Optional[Tuple[int, ...]] = None
    split_output_dir: Optional[Path] = None
    split_include_front_matter: bool = True
    cache: bool = True
    preflight: bool = False
    preflight_assume_yes: bool = False
    log_llm_prompts: bool = False
    llm_call_metrics: bool = False
    retries: int = 3
    timeout: float = 120.0
    max_tokens: Optional[int] = None
    enable_thinking: Optional[bool] = None
    verbose: bool = False

    def __post_init__(self) -> None:
        self.pdf_path = Path(self.pdf_path).expanduser()
        if self.input_paths:
            self.input_paths = tuple(
                Path(item).expanduser() for item in self.input_paths
            )
        if self.output_path is not None:
            self.output_path = Path(self.output_path).expanduser()
        if self.workdir is not None:
            self.workdir = Path(self.workdir).expanduser()
        if self.split_output_dir is not None:
            self.split_output_dir = Path(self.split_output_dir).expanduser()
        if self.split_levels is not None:
            if isinstance(self.split_levels, int):
                self.split_levels = (self.split_levels,)
            else:
                self.split_levels = tuple(self.split_levels)
        if self.base_url is not None:
            self.base_url = self.base_url.strip() or None
        # Qwen3 hybrid-reasoning deployments often default to thinking mode and
        # a small output cap. Structured extraction needs neither.
        if self.max_tokens is None and is_qwen3_model(self.model):
            self.max_tokens = _QWEN3_DEFAULT_MAX_TOKENS

    @property
    def thinking_disabled(self) -> bool:
        """Resolve the tri-state ``enable_thinking`` setting to a decision."""
        if self.enable_thinking is not None:
            return not self.enable_thinking
        return is_qwen3_model(self.model)

    @property
    def all_input_paths(self) -> Tuple[Path, ...]:
        if self.input_paths:
            return tuple(self.input_paths)
        return (self.pdf_path,)

    def validate(self) -> None:
        paths = self.all_input_paths
        if not paths:
            raise PDFParseError("没有输入文件")
        for path in paths:
            if not path.is_file():
                raise PDFParseError(f"输入文件不存在或不是文件: {path}")
            if path.suffix.lower() not in INPUT_SUFFIXES:
                raise PDFParseError(
                    f"仅支持 PDF/图片输入（{', '.join(INPUT_SUFFIXES)}）: "
                    f"{path}"
                )
        if len(paths) > 1 and any(
            path.suffix.lower() == ".pdf" for path in paths
        ):
            raise ConfigError("多输入合并仅支持图片文件")
        if self.mode not in VALID_MODES:
            raise ConfigError(f"mode 必须是 {VALID_MODES} 之一，收到 {self.mode!r}")
        if self.on_page_error not in VALID_ON_PAGE_ERROR:
            raise ConfigError(
                f"on_page_error 必须是 {VALID_ON_PAGE_ERROR} 之一，收到 {self.on_page_error!r}"
            )
        if self.figure_text_mode not in VALID_FIGURE_TEXT_MODES:
            raise ConfigError(
                "figure_text_mode 必须是 "
                f"{VALID_FIGURE_TEXT_MODES} 之一，收到 {self.figure_text_mode!r}"
            )
        if self.table_format not in VALID_TABLE_FORMATS:
            raise ConfigError(
                "table_format 必须是 "
                f"{VALID_TABLE_FORMATS} 之一，收到 {self.table_format!r}"
            )
        if self.table_region_source not in VALID_TABLE_REGION_SOURCES:
            raise ConfigError(
                "table_region_source 必须是 "
                f"{VALID_TABLE_REGION_SOURCES} 之一，"
                f"收到 {self.table_region_source!r}"
            )
        if self.heading_level_strategy not in VALID_HEADING_LEVEL_STRATEGIES:
            raise ConfigError(
                "heading_level_strategy 必须是 "
                f"{VALID_HEADING_LEVEL_STRATEGIES} 之一，"
                f"收到 {self.heading_level_strategy!r}"
            )
        if self.split_levels is not None:
            if not self.split_levels:
                raise ConfigError("split_levels 不能为空")
            if any(level < 1 or level > 6 for level in self.split_levels):
                raise ConfigError(
                    f"split_levels 必须在 1~6 之间，收到 {self.split_levels!r}"
                )
        if not 72 <= self.dpi <= 300:
            raise ConfigError("dpi 取值范围为 72~300")
        if not 512 <= self.max_image_side <= 8192:
            raise ConfigError("max_image_side 取值范围为 512~8192")
        if not 4096 <= self.max_input_tokens <= 2000000:
            raise ConfigError("max_input_tokens 取值范围为 4096~2000000")
        if not 1 <= self.figure_concurrency <= 8:
            raise ConfigError("figure_concurrency 取值范围为 1~8")
        if not 1 <= self.retries <= 10:
            raise ConfigError("retries 取值范围为 1~10")
        if not 10 <= self.timeout <= 600:
            raise ConfigError("timeout 取值范围为 10~600 秒")
        if self.max_tokens is not None and self.max_tokens < 256:
            raise ConfigError("max_tokens 不能小于 256")
        if self.output_path is not None and self.output_path.suffix.lower() != ".docx":
            raise ConfigError("输出文件必须是 .docx")

    def require_runtime(self) -> None:
        if self.dry_run:
            return
        if not self.model:
            raise LLMConfigError(
                "缺少模型名称：请传 --model 或设置环境变量 DOC2LLM_MODEL"
            )
        if not self.api_key:
            raise LLMConfigError(
                "缺少 API key：请传 --api-key 或设置环境变量 DOC2LLM_API_KEY"
            )

    @property
    def run_dir(self) -> Path:
        if self.workdir is not None:
            return self.workdir
        return Path(".doc2llm") / _safe_run_stem(self.pdf_path.stem)

    def safe_run_dir(self) -> Path:
        """Return a resolved run directory that cannot escape the cwd default.

        An explicit ``workdir`` may point anywhere. The implicit default must
        stay under the current working directory; a symlinked ``.doc2llm``
        that resolves outside requires an explicit ``--workdir``.
        """
        if self.workdir is not None:
            return Path(self.workdir).expanduser().resolve(strict=False)
        from doc2llm.exceptions import WritePathError
        from doc2llm.fsutil import ensure_within

        try:
            return ensure_within(self.run_dir, Path.cwd())
        except WritePathError as exc:
            raise ConfigError(
                f"默认运行目录超出当前工作目录: {self.run_dir}；"
                "请使用 --workdir 明确指定"
            ) from exc


def parse_page_spec(spec: str, total_pages: int) -> List[int]:
    """Parse ``"1-3,5"`` into a deduplicated 1-based page list.

    Pages outside ``1..total_pages`` raise :class:`ConfigError`.
    """
    if total_pages < 1:
        raise ConfigError("PDF 没有可用页面")
    pages: List[int] = []
    seen = set()
    for chunk in spec.split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        try:
            if "-" in chunk:
                start_s, end_s = chunk.split("-", 1)
                start, end = int(start_s), int(end_s)
            else:
                start = end = int(chunk)
        except ValueError as exc:
            raise ConfigError(f"页码格式错误: {chunk!r}") from exc
        if start > end:
            raise ConfigError(f"页码范围错误: {chunk!r}")
        if start < 1 or end > total_pages:
            raise ConfigError(
                f"页码超出范围: {chunk!r}（文档共 {total_pages} 页）"
            )
        for page_no in range(start, end + 1):
            if page_no not in seen:
                seen.add(page_no)
                pages.append(page_no)
    if not pages:
        raise ConfigError("页码列表为空")
    return pages