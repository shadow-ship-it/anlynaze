from __future__ import annotations

import dataclasses
from pathlib import Path
from typing import Any, List, Optional, Sequence, Union

from ..doc_check_adapter import DocCheckRechecker, load_check_report, resolve_checks
from ..engine import VersionChainEngine
from ..errors import FileParserError
from ..models import VersionChainResult
from ..protocols import DocumentCodec, ModelClient, Rechecker, Renderer
from .codec import DocxCodec
from .config import DocxSolverConfig
from .heading_pass import HeadingPass
from .image_pass import ImagePass
from .table_pass import TablePass


def default_passes() -> List[Any]:
    return [TablePass(), ImagePass(), HeadingPass()]


def process_docx(
    source_docx: Union[Path, str],
    check_result: Any,
    config: Any = None,
    out_dir: Optional[Union[Path, str]] = None,
    model_client: Optional[ModelClient] = None,
    renderer: Optional[Renderer] = None,
    *,
    checks: Any = None,
    rechecker: Optional[Rechecker] = None,
    codec: Optional[DocumentCodec] = None,
    passes: Optional[Sequence[Any]] = None,
    resume_from: Optional[str] = None,
    per_source_subdir: bool = True,
    word: Any = None,
    workdir: Optional[Union[Path, str]] = None,
    real_format_detection: Optional[bool] = None,
) -> VersionChainResult:
    """DOCX 版本链统一入口：检测结果 → v1 表格 → v2 图片 → v3 标题。

    ``config.docx_solvers_enabled`` 为总开关；关闭时不执行任何处理趟，
    v0 原件作为最终版本，行为与未启用版本链一致。
    """
    from ..real_format import stage_input_for_format

    original_source = Path(source_docx).expanduser()
    if not original_source.is_file():
        raise FileParserError(f"源文件不存在: {original_source}")
    report = load_check_report(check_result, source_docx=original_source)
    resolved_checks = resolve_checks(checks, report.checks)
    rf_enabled = (
        bool(real_format_detection)
        if real_format_detection is not None
        else bool(getattr(resolved_checks, "real_format_detection", False))
    )
    cfg = _resolve_config(config)
    resolved_out = (
        Path(out_dir).expanduser()
        if out_dir is not None
        else Path.cwd() / "file_parser_output"
    )
    source = original_source
    if rf_enabled:
        from ingestion.detection import get_cached_detection

        det = get_cached_detection(original_source)
        if not det.content_valid or det.encrypted or det.format != "docx":
            raise FileParserError(
                f"真实格式预检不通过（期望 DOCX，识别为 {det.format}，"
                f"content_valid={det.content_valid}，encrypted={det.encrypted}）: "
                f"{original_source}"
            )
        source = stage_input_for_format(original_source, ".docx", resolved_out)
    elif original_source.suffix.lower() != ".docx":
        raise FileParserError(f"仅支持 .docx 输入: {original_source}")
    if (
        bool(getattr(cfg, "enable_heading_rule_inference", False))
        and resolved_checks is not None
        and dataclasses.is_dataclass(resolved_checks)
        and hasattr(resolved_checks, "heading_rule_inference")
        and not getattr(resolved_checks, "heading_rule_inference")
    ):
        resolved_checks = dataclasses.replace(
            resolved_checks, heading_rule_inference=True
        )

    if passes is None:
        passes_to_run = default_passes() if cfg.docx_solvers_enabled else []
    else:
        passes_to_run = list(passes)

    resolved_codec = codec or DocxCodec(allow_signed=bool(cfg.allow_signed_docx))

    own_rechecker: Optional[DocCheckRechecker] = None
    if rechecker is None and bool(getattr(cfg, "recheck_enabled", True)):
        own_rechecker = DocCheckRechecker(
            checks=resolved_checks,
            word=word,
            workdir=Path(workdir) if workdir is not None else None,
        )
        rechecker = own_rechecker

    engine = VersionChainEngine(
        source,
        report,
        cfg,
        out_dir=resolved_out,
        passes=passes_to_run,
        codec=resolved_codec,
        rechecker=rechecker,
        model_client=model_client,
        renderer=renderer,
        resume_from=resume_from,
        per_source_subdir=per_source_subdir,
    )
    try:
        return engine.run()
    finally:
        if own_rechecker is not None:
            own_rechecker.close()


def _resolve_config(config: Any) -> DocxSolverConfig:
    if config is None:
        return DocxSolverConfig()
    if isinstance(config, dict):
        return DocxSolverConfig.from_dict(config)
    if not isinstance(config, DocxSolverConfig):
        raise FileParserError(
            f"config 必须是 DocxSolverConfig 或 dict，收到 {type(config).__name__}"
        )
    return config
