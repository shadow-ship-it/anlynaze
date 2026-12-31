from __future__ import annotations

from pathlib import Path
from typing import Any, List, Optional, Sequence, Union

from ..doc_check_adapter import (
    DocCheckRechecker,
    load_check_report,
    resolve_checks,
)
from ..docx.codec import DocxCodec
from ..engine import VersionChainEngine
from ..errors import FileParserError
from ..layout import OutputLayout, write_json_atomic
from ..models import BaselineResult, VersionChainResult
from ..protocols import DocumentCodec, ModelClient, Rechecker, Renderer
from .baseline import build_baseline, write_baseline_docx
from .config import PdfSolverConfig
from .facts import DocumentFacts, build_pdf_facts
from .gates import DocumentBaselineDecision, classify_document
from .heading_pass import PdfHeadingPass
from .image_pass import PdfImagePass
from .table_pass import PdfTablePass


def default_pdf_passes() -> List[Any]:
    """PDF 后续趟：v1 模型表格、v2 图片趟、v3 标题趟（默认关闭）。"""
    return [PdfTablePass(), PdfImagePass(), PdfHeadingPass()]


def _resolve_config(config: Any) -> PdfSolverConfig:
    if config is None:
        return PdfSolverConfig.from_dict(None)
    if isinstance(config, dict):
        return PdfSolverConfig.from_dict(config)
    if not isinstance(config, PdfSolverConfig):
        raise FileParserError(
            f"config 必须是 PdfSolverConfig 或 dict，收到 {type(config).__name__}"
        )
    return config


def baseline_details(
    facts: DocumentFacts,
    decision: DocumentBaselineDecision,
    *,
    routing_path: str = "",
    facts_path: str = "",
    document_path: str = "",
    provenance_path: str = "",
    block_counts: Optional[dict] = None,
    block_sources: Optional[dict] = None,
    page_block_counts: Optional[dict] = None,
    deduped_header_footer: Optional[list] = None,
    warnings: Optional[list] = None,
) -> dict:
    return {
        "baseline_version": decision.baseline_version,
        "pdf_baseline": decision.pdf_baseline,
        "doc_route": decision.doc_route,
        "code_pages": list(decision.code_pages),
        "model_pages": list(decision.model_pages),
        "gate_fail_counts": dict(decision.gate_fail_counts),
        "force_heading_pages": [
            item.page for item in decision.pages if item.force_heading_pass
        ],
        "routing_path": routing_path,
        "facts_path": facts_path,
        "document_path": document_path,
        "provenance_path": provenance_path,
        "block_counts": dict(block_counts or {}),
        "block_sources": dict(block_sources or {}),
        "page_block_counts": dict(page_block_counts or {}),
        "deduped_header_footer": list(deduped_header_footer or []),
        "warnings": list(warnings or []),
        "facts_version": facts.facts_version,
    }


class PdfBaselineBuilder:
    """引擎 v0 基线生成器：PDF facts → 门禁路由 → 代码基线/占位 docx。"""

    def __init__(
        self,
        config: PdfSolverConfig,
        *,
        model_client: Optional[ModelClient] = None,
        rechecker: Optional[Rechecker] = None,
        mineru_client: Optional[Any] = None,
    ) -> None:
        self.config = config
        self.model_client = model_client
        self.rechecker = rechecker
        self.mineru_client = mineru_client

    def __call__(
        self,
        *,
        source: Path,
        output_path: Path,
        layout: OutputLayout,
        check_report: Any,
        config: Any,
        now: str,
    ) -> BaselineResult:
        cfg = _resolve_config(config)
        facts = build_pdf_facts(source)
        decision = classify_document(facts, cfg)
        routing_path = layout.work_dir / "routing.json"
        facts_path = layout.work_dir / "facts.json"
        document_path = layout.work_dir / "document.json"
        provenance_path = layout.work_dir / "provenance.json"
        build = build_baseline(
            source=Path(source),
            facts=facts,
            decision=decision,
            layout=layout,
            config=cfg,
            now=now,
            initial_report=check_report,
            model_client=self.model_client,
            rechecker=self.rechecker,
            mineru_client=self.mineru_client,
        )
        routing_payload = decision.to_dict()
        routing_payload.update(build.routing_extra)
        write_json_atomic(routing_path, routing_payload)
        write_json_atomic(facts_path, facts.to_dict())
        write_json_atomic(
            document_path, build.document.model_dump(mode="json")
        )
        write_json_atomic(provenance_path, build.provenance)
        write_baseline_docx(build, Path(output_path), cfg)
        details = baseline_details(
            facts,
            decision,
            routing_path=layout.relpath(routing_path),
            facts_path=layout.relpath(facts_path),
            document_path=layout.relpath(document_path),
            provenance_path=layout.relpath(provenance_path),
            block_counts=build.block_counts,
            block_sources=build.block_sources,
            page_block_counts=build.page_block_counts,
            deduped_header_footer=build.deduped_header_footer,
            warnings=[item.model_dump(mode="json") for item in build.warnings],
        )
        details["table_format"] = cfg.table_format
        details["image_dpi"] = int(cfg.image_dpi)
        details["b_route_counts"] = dict(build.b_route_counts)
        details["b_reason_counts"] = dict(build.b_reason_counts)
        mineru_info = dict((build.routing_extra or {}).get("mineru") or {})
        details["mineru"] = {
            key: mineru_info.get(key)
            for key in (
                "enabled",
                "status",
                "reason",
                "cache_key",
                "cache_hit",
                "sub_pdf",
                "page_map",
                "quality_reasons",
            )
        }
        return BaselineResult(
            changed=True,
            details=details,
            notes=list(build.notes),
        )


def process_pdf(
    source_pdf: Union[Path, str],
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
    mineru_client: Optional[Any] = None,
    real_format_detection: Optional[bool] = None,
) -> VersionChainResult:
    """PDF 版本链入口：阶段 1 生成 A 页代码基线 / B 页占位的 v0 docx。"""
    from ..real_format import stage_input_for_format

    original_source = Path(source_pdf).expanduser()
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
        if not det.content_valid or det.encrypted or det.format != "pdf":
            raise FileParserError(
                f"真实格式预检不通过（期望 PDF，识别为 {det.format}，"
                f"content_valid={det.content_valid}，encrypted={det.encrypted}）: "
                f"{original_source}"
            )
        source = stage_input_for_format(original_source, ".pdf", resolved_out)
    elif original_source.suffix.lower() != ".pdf":
        raise FileParserError(f"仅支持 .pdf 输入: {original_source}")
    passes_to_run = (
        list(passes) if passes is not None else default_pdf_passes()
    )
    resolved_codec = codec or DocxCodec(
        allow_signed=bool(cfg.allow_signed_docx)
    )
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
        baseline_builder=PdfBaselineBuilder(
            cfg,
            model_client=model_client,
            rechecker=rechecker,
            mineru_client=mineru_client,
        ),
    )
    try:
        return engine.run()
    finally:
        if own_rechecker is not None:
            own_rechecker.close()
