from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, Optional, Sequence

from ingestion.detection import (
    get_cached_detection,
    real_format_detection_enabled,
)

from .doc_check_adapter import load_check_report
from .docx import DocxSolverConfig, load_config, process_docx
from .docx.capabilities import derive_capabilities
from .errors import FileParserError
from .model_client import create_doc2llm_model_client
from .pdf import (
    PdfSolverConfig,
    build_pdf_facts,
    classify_document,
    load_pdf_config,
    process_pdf,
)
from .report import problem_stats


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="file_parser",
        description="DOCX 版本链处理：v1 表格趟 → v2 图片趟 → v3 标题趟，"
                    "逐趟局部修补并复查。所有处理开关默认关闭。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例:\n"
            "  python -m file_parser --input a.docx --check-result inspection_report.json "
            "--out-dir out --enable-tables --enable-headings\n"
            "  python -m file_parser -i a.docx -c check.json -o out --config cfg.json\n"
            "  python -m file_parser -i a.docx -c check.json --enable-images --dry-run\n"
        ),
    )
    parser.add_argument(
        "-i", "--input", required=True, help="待处理的 .docx 或 .pdf 文件"
    )
    parser.add_argument(
        "-c", "--check-result", required=True,
        help="doc_check 检测结果 JSON（整体报告或单文件结果）",
    )
    parser.add_argument(
        "-o", "--out-dir", default="file_parser_output",
        help="版本链输出根目录（默认 ./file_parser_output）",
    )
    parser.add_argument(
        "--config", default=None, help="DocxSolverConfig JSON 配置文件"
    )
    parser.add_argument(
        "--real-format-detection", action=argparse.BooleanOptionalAction,
        default=None,
        help="按四级真实格式预检并识别 PDF/DOCX 输入（默认优先取报告 checks 快照，"
             "否则读 DOC2LLM_REAL_FORMAT_DETECTION 或关闭）",
    )
    parser.add_argument(
        "--docx-solvers", action=argparse.BooleanOptionalAction, default=None,
        help="总特性开关（任一 --enable-* 为真时自动开启）",
    )
    toggles = (
        ("enable_tables", "启用 v1 表格趟"),
        ("enable_images", "启用 v2 图片趟"),
        ("enable_headings", "启用 v3 标题趟"),
        ("enable_toc_heading_levels", "标题趟启用目录代码定级子步骤"),
        ("enable_heading_rule_inference", "标题趟无目录时启用纯规则标题识别与定级（默认 false）"),
        ("process_nested_tables", "处理嵌套表格（默认 true）"),
        ("process_cross_page_tables", "处理跨页表格（默认 true）"),
        ("clear_direct_formatting", "标题写回时清除冲突直接格式（默认 true）"),
        ("allow_signed_docx", "允许改写带数字签名的 docx（默认 false）"),
    )
    for name, help_text in toggles:
        parser.add_argument(
            "--" + name.replace("_", "-"),
            dest=name,
            action=argparse.BooleanOptionalAction,
            default=None,
            help=help_text,
        )
    parser.add_argument(
        "--table-format", choices=("native", "html_text"), default=None,
        help="表格格式：native（默认）/ html_text",
    )
    parser.add_argument(
        "--html-image-mode", choices=("placeholder", "base64"), default=None,
        help="html_text 表格内图片模式：placeholder（默认）/ base64",
    )
    parser.add_argument("--base64-max-bytes", type=int, default=None)
    parser.add_argument("--image-summary-max-calls", type=int, default=None)
    parser.add_argument(
        "--figure-ocr-text", action=argparse.BooleanOptionalAction,
        default=None,
        help="PDF 图片趟请求完整 OCR 文本并写入 figure ocr_text（默认 false）",
    )
    parser.add_argument(
        "--figure-concurrency", type=int, default=None,
        help="PDF 图片趟并发视觉调用数（默认 1）",
    )
    parser.add_argument("--heading-max-calls", type=int, default=None)
    parser.add_argument("--match-threshold", type=float, default=None)
    parser.add_argument(
        "--recheck", dest="recheck_enabled",
        action=argparse.BooleanOptionalAction, default=None,
        help="每趟产出后调用 doc_check 复查（默认 true）",
    )
    parser.add_argument(
        "--pdf-baseline", choices=("auto", "code", "model"), default=None,
        help="PDF 页基线模式：auto（默认，按 G1~G6 门禁）/ code / model",
    )
    parser.add_argument(
        "--relevel-b-pages", action=argparse.BooleanOptionalAction,
        default=None,
        help="PDF v3 标题趟重定级 B 页标题（默认 false；开启且严格目录模式下"
             "按目录定级，目录外 B 页标题降级为正文）",
    )
    parser.add_argument(
        "--pdf-baseline-strict", action=argparse.BooleanOptionalAction,
        default=None,
        help="auto 模式下 soft 项升级为 B 页（默认 false）",
    )
    parser.add_argument(
        "--pdf-baseline-table-strategy", choices=("strict", "model"),
        default=None,
        help="无框表/疑似表门禁策略：strict（硬 B）/ model（软，交 v1）",
    )
    parser.add_argument(
        "--pdf-baseline-cross-page-strategy", choices=("strict", "model"),
        default=None,
        help="跨页表门禁策略：strict（硬 B）/ model（软，交 v1）",
    )
    parser.add_argument(
        "--pdf-image-dpi", dest="image_dpi", type=int, default=None,
        help="PDF 图块/整页占位渲染 DPI（默认 150）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru", action=argparse.BooleanOptionalAction,
        default=None,
        help="B 类页启用 MinerU M 路径（默认关闭，失败回退 VLM）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-url", default=None,
        help="MinerU 4.3 服务地址（服务基址或完整 /v1/tasks 地址，默认读 DOC2LLM_MINERU_URL）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-timeout", type=float, default=None,
        help="MinerU 单任务总超时秒数（创建+上传+轮询+下载预算，默认 120，大文档可调大）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-retries", type=int, default=None,
        help="MinerU 失败重试次数（默认 1）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-group-contiguous",
        action=argparse.BooleanOptionalAction, default=None,
        help="MinerU 按连续 B 页分段发送（默认一次性发送全部 B 页）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-min-chars", type=int, default=None,
        help="MinerU 质量门每页最少非空白字符数（默认 20）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-version", default=None,
        help="MinerU 版本指纹（默认读取 DOC2LLM_MINERU_VERSION）",
    )
    parser.add_argument(
        "--pdf-baseline-mineru-model", default=None,
        help="MinerU 模型指纹（默认读取 DOC2LLM_MINERU_MODEL）",
    )
    parser.add_argument(
        "--pdf-baseline-merge-paragraphs",
        dest="pdf_baseline_merge_paragraphs",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="合并页内断行与跨页正文段，并在 PDF 输出 Word 中取消逐页硬分页（默认 false）",
    )
    parser.add_argument(
        "--from-version", default=None,
        help="从已有 manifest 中的指定版本续跑（如 v1）",
    )
    parser.add_argument(
        "--per-source-subdir", action=argparse.BooleanOptionalAction,
        default=True,
        help="输出按源文件名建子目录（默认 true）",
    )
    parser.add_argument(
        "--dry-run", action="store_true",
        help="只读取检测结果并输出问题/能力位摘要，不写输出目录、不调用模型",
    )
    parser.add_argument(
        "--model", default=None, help="模型名（默认读取 DOC2LLM_MODEL）"
    )
    parser.add_argument(
        "--base-url", default=None,
        help="OpenAI 兼容接口地址（默认读取 DOC2LLM_BASE_URL）",
    )
    parser.add_argument(
        "--api-key", default=None,
        help="API key（默认读取 DOC2LLM_API_KEY）",
    )
    parser.add_argument(
        "--env-file", default=None,
        help="模型环境配置文件（.env）",
    )
    parser.add_argument(
        "--no-llm", action="store_true",
        help="不创建模型客户端（图片/标题趟需调用模型的项将记录未处理原因）",
    )
    parser.add_argument("-v", "--verbose", action="store_true")
    return parser


def _apply_cli_config(
    config: DocxSolverConfig, args: argparse.Namespace
) -> DocxSolverConfig:
    fields = (
        "enable_tables",
        "enable_images",
        "enable_headings",
        "enable_toc_heading_levels",
        "enable_heading_rule_inference",
        "process_nested_tables",
        "process_cross_page_tables",
        "clear_direct_formatting",
        "allow_signed_docx",
        "table_format",
        "html_image_mode",
        "base64_max_bytes",
        "image_summary_max_calls",
        "heading_max_calls",
        "match_threshold",
        "recheck_enabled",
    )
    for name in fields:
        value = getattr(args, name, None)
        if value is not None:
            setattr(config, name, value)
    if args.docx_solvers is not None:
        config.docx_solvers_enabled = bool(args.docx_solvers)
    elif any(
        bool(getattr(config, name, False))
        for name in (
            "enable_tables",
            "enable_images",
            "enable_headings",
        )
    ):
        config.docx_solvers_enabled = True
    return DocxSolverConfig.from_dict(config.to_dict())


def _apply_pdf_cli_config(
    config: PdfSolverConfig, args: argparse.Namespace
) -> PdfSolverConfig:
    fields = (
        "pdf_baseline",
        "pdf_baseline_strict",
        "pdf_baseline_table_strategy",
        "pdf_baseline_cross_page_strategy",
        "enable_tables",
        "enable_images",
        "enable_headings",
        "enable_toc_heading_levels",
        "relevel_b_pages",
        "figure_ocr_text",
        "image_summary_max_calls",
        "heading_max_calls",
        "figure_concurrency",
        "match_threshold",
        "table_format",
        "image_dpi",
        "recheck_enabled",
        "clear_direct_formatting",
        "allow_signed_docx",
        "pdf_baseline_mineru",
        "pdf_baseline_mineru_url",
        "pdf_baseline_mineru_timeout",
        "pdf_baseline_mineru_retries",
        "pdf_baseline_mineru_group_contiguous",
        "pdf_baseline_mineru_min_chars",
        "pdf_baseline_mineru_version",
        "pdf_baseline_mineru_model",
        "pdf_baseline_merge_paragraphs",
    )
    for name in fields:
        value = getattr(args, name, None)
        if value is not None:
            setattr(config, name, value)
    return PdfSolverConfig.from_dict(config.to_dict())


def _pdf_dry_run_payload(
    source: Path, config: PdfSolverConfig, report: Any
) -> Dict[str, Any]:
    facts = build_pdf_facts(source)
    decision = classify_document(facts, config)
    return {
        "dry_run": True,
        "source": str(source),
        "mode": "pdf",
        "status": report.status,
        "problem_stats": problem_stats(report),
        "config": config.to_dict(),
        "baseline_version": decision.baseline_version,
        "doc_route": decision.doc_route,
        "code_pages": list(decision.code_pages),
        "model_pages": list(decision.model_pages),
        "gate_fail_counts": dict(decision.gate_fail_counts),
        "pages": [
            {
                "page": item.page,
                "route": item.route,
                "baseline_mode": item.baseline_mode,
                "force_heading_pass": item.force_heading_pass,
                "hard_fail_reasons": item.hard_fail_reasons,
                "soft_flags": list(item.soft_flags),
                "forced": item.forced,
                "forced_override": item.forced_override,
                "b_route": item.b_route,
                "b_reason": item.b_reason,
            }
            for item in decision.pages
        ],
    }


def _summary(result: Any) -> Dict[str, Any]:
    return {
        "final_docx": str(result.final_docx),
        "final_version": result.final_version,
        "versions": [item.version_id for item in result.versions],
        "work_dir": str(result.work_dir),
        "manifest": str(result.manifest_path),
        "report": str(result.work_dir / "report.json"),
        "skipped_reasons": list(result.skipped_reasons),
        "problem_stats": result.stats,
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    source = Path(args.input).expanduser()
    env_file = (
        Path(args.env_file).expanduser() if args.env_file else None
    )
    try:
        report = load_check_report(
            Path(args.check_result).expanduser(), source_docx=source
        )
        if args.real_format_detection is not None:
            rf_enabled = bool(args.real_format_detection)
        elif (
            isinstance(report.checks, dict)
            and report.checks.get("real_format_detection") is not None
        ):
            rf_enabled = bool(report.checks.get("real_format_detection"))
        else:
            rf_enabled = real_format_detection_enabled(env_file=env_file)

        is_pdf = source.suffix.lower() == ".pdf"
        if rf_enabled:
            det = get_cached_detection(source)
            if not det.content_valid or det.encrypted or det.format not in ("pdf", "docx"):
                raise FileParserError(
                    f"真实格式不受 file_parser 支持（识别为 {det.format}，"
                    f"期望可解析的 PDF 或 DOCX，content_valid={det.content_valid}）: {source}"
                )
            if det.extension_mismatch:
                print(
                    f"提示: 后缀 {det.declared_ext or '无'} 与真实格式 "
                    f"{det.format} 不一致，已按真实格式处理",
                    file=sys.stderr,
                )
            is_pdf = det.format == "pdf"

        if is_pdf:
            pdf_config = load_pdf_config(
                Path(args.config) if args.config else None,
                env_file=env_file,
            )
            pdf_config = _apply_pdf_cli_config(pdf_config, args)
        else:
            config = load_config(
                Path(args.config) if args.config else None,
                env_file=env_file,
            )
            config = _apply_cli_config(config, args)
        if args.dry_run:
            if is_pdf:
                payload = _pdf_dry_run_payload(source, pdf_config, report)
                print(json.dumps(payload, ensure_ascii=False, indent=2))
                return 0
            caps = derive_capabilities(report)
            payload = {
                "dry_run": True,
                "source": str(source),
                "status": report.status,
                "problem_stats": problem_stats(report),
                "capabilities": sorted(caps.bits()),
                "issues": [
                    {
                        "category": item.category,
                        "location": item.location,
                        "detail": item.detail,
                    }
                    for item in report.issues
                    if item.is_problem()
                ],
                "config": config.to_dict(),
            }
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return 0

        if is_pdf:
            model_client = None
            if not args.no_llm and bool(
                getattr(pdf_config, "enable_tables", False)
                or getattr(pdf_config, "enable_images", False)
                or getattr(pdf_config, "enable_headings", False)
            ):
                model_client = create_doc2llm_model_client(
                    source_path=source,
                    workdir=Path(args.out_dir).expanduser()
                    / (source.stem if args.per_source_subdir else "")
                    / "llm",
                    model=args.model,
                    base_url=args.base_url,
                    api_key=args.api_key,
                    env_file=(
                        Path(args.env_file).expanduser()
                        if args.env_file
                        else None
                    ),
                )
            result = process_pdf(
                source,
                report,
                pdf_config,
                out_dir=args.out_dir,
                model_client=model_client,
                resume_from=args.from_version,
                per_source_subdir=args.per_source_subdir,
                real_format_detection=rf_enabled,
            )
            print(
                json.dumps(
                    _summary(result), ensure_ascii=False, indent=2, default=str
                )
            )
            return 0

        model_client = None
        if not args.no_llm and (config.enable_images or config.enable_headings):
            model_client = create_doc2llm_model_client(
                source_path=source,
                workdir=Path(args.out_dir).expanduser()
                / (source.stem if args.per_source_subdir else "")
                / "llm",
                model=args.model,
                base_url=args.base_url,
                api_key=args.api_key,
                env_file=(
                    Path(args.env_file).expanduser()
                    if args.env_file
                    else None
                ),
            )
        result = process_docx(
            source,
            report,
            config,
            out_dir=args.out_dir,
            model_client=model_client,
            resume_from=args.from_version,
            per_source_subdir=args.per_source_subdir,
            real_format_detection=rf_enabled,
        )
        print(
            json.dumps(
                _summary(result), ensure_ascii=False, indent=2, default=str
            )
        )
        return 0
    except FileParserError as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2
    except OSError as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2
