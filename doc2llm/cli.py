from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from doc2llm import __version__
from doc2llm.batch import resolve_batch_root
from doc2llm.fsutil import is_within
from doc2llm.unified import discover_inputs, run_directory
from doc2llm.config import (
    VALID_FIGURE_TEXT_MODES,
    VALID_HEADING_LEVEL_STRATEGIES,
    VALID_MODES,
    VALID_ON_PAGE_ERROR,
    VALID_TABLE_FORMATS,
    VALID_TABLE_REGION_SOURCES,
    Config,
    env_bool,
    env_float,
    env_int,
    env_optional_bool,
    env_optional_int,
    env_path,
    env_str,
    load_env_file,
)
from doc2llm.exceptions import ConfigError, Doc2LLMError
from doc2llm.logger import force_utf8_stdio, get_logger, setup_logging
from doc2llm.pipeline import Pipeline
from doc2llm.preflight import (
    confirm_preflight,
    preflight_path,
    print_report,
)
from doc2llm.split import parse_heading_levels


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doc2llm",
        description="使用多模态大模型把 PDF/图片转为结构化 Word 文档，"
                    "并在目录模式下同时清理 Excel 合并单元格",
        epilog="免 Python 可执行文件还支持子命令：doc2llm preflight ... / doc2llm split ...",
    )
    parser.add_argument("pdf", type=Path, help="输入 PDF/图片文件或包含 PDF/图片的目录")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="输出 .docx 路径，默认读取 DOC2LLM_OUTPUT；目录输入请改用 --output-dir",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="输出目录；目录输入时 PDF 结果写入 <目录>/word，Excel 结果写入 <目录>/excel，默认读取 DOC2LLM_OUTPUT_DIR",
    )
    parser.add_argument(
        "--env-file",
        type=Path,
        default=None,
        help="环境配置文件；默认源码运行时为当前目录 .env，可执行文件为同目录 .env",
    )
    parser.add_argument(
        "--model", default=None, help="模型名，默认读取 DOC2LLM_MODEL"
    )
    parser.add_argument(
        "--base-url", default=None, help="OpenAI 兼容接口地址，默认读取 DOC2LLM_BASE_URL"
    )
    parser.add_argument(
        "--api-key", default=None, help="API key，默认读取 DOC2LLM_API_KEY"
    )
    parser.add_argument(
        "--mode",
        choices=VALID_MODES,
        default=None,
        help="auto=按页自动判断；hybrid=文字层+模型结构；vision=模型OCR",
    )
    parser.add_argument(
        "--dpi", type=int, default=None, help="页面渲染 DPI（72~300），默认读取 DOC2LLM_DPI"
    )
    parser.add_argument(
        "--max-image-side",
        type=int,
        default=None,
        help="渲染图长边上限，默认读取 DOC2LLM_MAX_IMAGE_SIDE",
    )
    parser.add_argument(
        "--pages", default=None, help="只处理指定页，如 1-5,8；默认读取 DOC2LLM_PAGES"
    )
    parser.add_argument(
        "--batch-pages",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="把同一页型的连续多页合并为一次模型调用，便于合并跨页段落；默认读取 DOC2LLM_BATCH_PAGES",
    )
    parser.add_argument(
        "--merge-images",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="目录输入时把同一目录下的所有图片合并为一个多页 Word（默认关闭，读取 DOC2LLM_MERGE_IMAGES）",
    )
    parser.add_argument(
        "--max-input-tokens",
        type=int,
        default=None,
        help="单次模型调用的输入 token 预算，用于分批；默认读取 DOC2LLM_MAX_INPUT_TOKENS",
    )
    parser.add_argument(
        "--workdir",
        type=Path,
        default=None,
        help="运行目录；单个 PDF 默认 .doc2llm/<pdf名>，目录输入时作为批量根目录",
    )
    parser.add_argument(
        "-j",
        "--jobs",
        type=int,
        default=None,
        help="目录输入时的并发 PDF 数（1~16），默认读取 DOC2LLM_JOBS 或 3",
    )
    parser.add_argument(
        "--recursive",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="目录输入时递归扫描子目录；默认读取 DOC2LLM_RECURSIVE",
    )
    parser.add_argument(
        "--excel-sheet",
        action="append",
        default=None,
        help="目录输入时传给 Excel 清理的工作表，可重复或逗号分隔；默认全部",
    )
    parser.add_argument(
        "--excel-header-row",
        type=int,
        default=None,
        help="目录输入时 Excel 清理的标题行（1 起）；默认自动识别",
    )
    parser.add_argument(
        "--excel-overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目录输入时 Excel 输出已存在是否覆盖（默认覆盖）",
    )
    parser.add_argument(
        "--resume",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="复用缓存键匹配的页面 JSON，断点续跑；默认读取 DOC2LLM_RESUME",
    )
    parser.add_argument(
        "--cache",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="启用页级与图片摘要磁盘缓存；默认读取 DOC2LLM_CACHE",
    )
    parser.add_argument(
        "--preflight",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="处理前扫描 PDF/Word 中的表格和图片并等待确认；默认读取 DOC2LLM_PREFLIGHT",
    )
    parser.add_argument(
        "--yes",
        action=argparse.BooleanOptionalAction,
        dest="preflight_assume_yes",
        default=None,
        help="预检后自动继续，不等待用户确认；默认读取 DOC2LLM_PREFLIGHT_ASSUME_YES",
    )
    parser.add_argument(
        "--dry-run",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="只渲染与标注页面，不调用模型；默认读取 DOC2LLM_DRY_RUN",
    )
    parser.add_argument(
        "--log-llm-prompts",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="将每次模型提示词保存到 <workdir>/prompts（仅记录图片路径与大小）；默认读取 DOC2LLM_LOG_LLM_PROMPTS",
    )
    parser.add_argument(
        "--llm-call-metrics",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="将每次模型调用耗时与 token 追加到 <workdir>/llm_calls.jsonl；默认读取 DOC2LLM_LLM_CALL_METRICS",
    )
    parser.add_argument(
        "--on-page-error",
        choices=VALID_ON_PAGE_ERROR,
        default=None,
        help="单页失败策略；默认读取 DOC2LLM_ON_PAGE_ERROR",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=None,
        help="单次调用重试次数；默认读取 DOC2LLM_RETRIES",
    )
    parser.add_argument(
        "--figure-text-mode",
        choices=VALID_FIGURE_TEXT_MODES,
        default=None,
        help="图片文字模式；默认读取 DOC2LLM_FIGURE_TEXT_MODE",
    )
    parser.add_argument(
        "--figure-ocr-text",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="让模型完整识别图片文字并写入图片下方；默认读取 DOC2LLM_FIGURE_OCR_TEXT",
    )
    parser.add_argument(
        "--table-format",
        choices=VALID_TABLE_FORMATS,
        default=None,
        help="表格输出方式：native=Word 原生表格；html=HTML altChunk；html_text=HTML 标签作为普通文本；默认读取 DOC2LLM_TABLE_FORMAT",
    )
    parser.add_argument(
        "--decompose",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="表格拆分模式：页面调用只定位表格区域，再对每张表单独调用识别结构；默认读取 DOC2LLM_DECOMPOSE",
    )
    parser.add_argument(
        "--table-region-source",
        choices=VALID_TABLE_REGION_SOURCES,
        default=None,
        help=(
            "表格拆分模式下表格区域的来源：auto=优先代码检测、缺失时用模型；"
            "model=只用模型给出的区域；code=只用代码检测区域并匹配模型区域；"
            "仅在 --decompose 开启时生效；默认读取 DOC2LLM_TABLE_REGION_SOURCE"
        ),
    )
    parser.add_argument(
        "--heading-level-strategy",
        choices=VALID_HEADING_LEVEL_STRATEGIES,
        default=None,
        help="标题层级策略：model=模型层级并做字号上限与防跳级；hybrid=模型判标题后用全文字号排名和编号定级；默认读取 DOC2LLM_HEADING_LEVEL_STRATEGY",
    )
    parser.add_argument(
        "--toc-heading-levels",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="识别目录页并按目录条目确定标题层级，未命中目录的标题降级为正文（无目录或扫描件自动回退原策略）；默认读取 DOC2LLM_TOC_HEADING_LEVELS",
    )
    parser.add_argument(
        "--title-heading",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="把首页第一个居中加粗标题设为 0 级（写成 WPS「标题」样式，字号比标题 1 大 2 号），首页是目录时顺延到第一个非目录页；默认读取 DOC2LLM_TITLE_HEADING",
    )
    parser.add_argument(
        "--image-heading-plan-b",
        action=argparse.BooleanOptionalAction,
        default=None,
        help=(
            "图片输入启用方案 B 标题识别：视觉模型只转写/提取版面，"
            "再按目录优先、纯规则推断、灰区大模型兜底的顺序识别标题；"
            "默认读取 DOC2LLM_IMAGE_HEADING_PLAN_B（默认开启）"
        ),
    )
    parser.add_argument(
        "--code-table-html",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="有线表格改用代码识别（网格+逐字单元格+合并单元格）生成 HTML，无边框/扫描表格仍走模型；默认读取 DOC2LLM_CODE_TABLE_HTML",
    )
    parser.add_argument(
        "--split-levels",
        default=None,
        help="生成 docx 后按标题层级切分，如 1 或 1,2；默认读取 DOC2LLM_SPLIT_LEVELS",
    )
    parser.add_argument(
        "--split-output-dir",
        type=Path,
        default=None,
        help="切分输出目录；默认 <workdir>/split，默认读取 DOC2LLM_SPLIT_OUTPUT_DIR",
    )
    parser.add_argument(
        "--split-include-front-matter",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="是否输出首个匹配标题前的前置内容；默认读取 DOC2LLM_SPLIT_INCLUDE_FRONT_MATTER",
    )
    parser.add_argument(
        "--figure-concurrency",
        type=int,
        default=None,
        help="单页内图片摘要并发数；默认读取 DOC2LLM_FIGURE_CONCURRENCY",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=None,
        help="调用超时（秒）；默认读取 DOC2LLM_TIMEOUT",
    )
    parser.add_argument(
        "--max-tokens",
        type=int,
        default=None,
        help="单次输出 token 上限；默认读取 DOC2LLM_MAX_TOKENS",
    )
    parser.add_argument(
        "--enable-thinking",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="是否让模型输出思考内容；默认 Qwen3 系列自动关闭，其他模型交给服务端；默认读取 DOC2LLM_ENABLE_THINKING",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="输出 DEBUG 日志；默认读取 DOC2LLM_VERBOSE",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    return parser


def _pick_str(
    cli_value: Optional[str], env_name: str, default: Optional[str] = None
) -> Optional[str]:
    return cli_value if cli_value is not None else env_str(env_name, default)


def _pick_path(
    cli_value: Optional[Path], env_name: str, default: Optional[Path] = None
) -> Optional[Path]:
    return cli_value if cli_value is not None else env_path(env_name, default)


def _pick_int(cli_value: Optional[int], env_name: str, default: int) -> int:
    return cli_value if cli_value is not None else env_int(env_name, default)


def _pick_float(cli_value: Optional[float], env_name: str, default: float) -> float:
    return cli_value if cli_value is not None else env_float(env_name, default)


def _pick_bool(cli_value: Optional[bool], env_name: str, default: bool) -> bool:
    return cli_value if cli_value is not None else env_bool(env_name, default)


def _pick_optional_bool(cli_value: Optional[bool], env_name: str) -> Optional[bool]:
    return (
        cli_value
        if cli_value is not None
        else env_optional_bool(env_name)
    )


def _pick_split_levels(
    cli_value: Optional[str], env_name: str
) -> Optional[Tuple[int, ...]]:
    raw = cli_value if cli_value is not None else env_str(env_name)
    return parse_heading_levels(raw) if raw else None


def _config_values(args: argparse.Namespace) -> Dict[str, object]:
    return {
        "model": _pick_str(args.model, "MODEL", "") or "",
        "base_url": _pick_str(args.base_url, "BASE_URL"),
        "api_key": _pick_str(args.api_key, "API_KEY"),
        "mode": _pick_str(args.mode, "MODE", "auto") or "auto",
        "dpi": _pick_int(args.dpi, "DPI", 150),
        "max_image_side": _pick_int(args.max_image_side, "MAX_IMAGE_SIDE", 2048),
        "pages": _pick_str(args.pages, "PAGES"),
        "batch_pages": _pick_bool(args.batch_pages, "BATCH_PAGES", True),
        "merge_images": _pick_bool(
            args.merge_images, "MERGE_IMAGES", False
        ),
        "max_input_tokens": _pick_int(
            args.max_input_tokens, "MAX_INPUT_TOKENS", 32000
        ),
        "resume": _pick_bool(args.resume, "RESUME", False),
        "dry_run": _pick_bool(args.dry_run, "DRY_RUN", False),
        "on_page_error": _pick_str(
            args.on_page_error, "ON_PAGE_ERROR", "abort"
        )
        or "abort",
        "figure_text_mode": _pick_str(
            args.figure_text_mode, "FIGURE_TEXT_MODE", "caption"
        )
        or "caption",
        "figure_ocr_text": _pick_bool(
            args.figure_ocr_text, "FIGURE_OCR_TEXT", False
        ),
        "figure_concurrency": _pick_int(
            args.figure_concurrency, "FIGURE_CONCURRENCY", 3
        ),
        "table_format": _pick_str(
            args.table_format, "TABLE_FORMAT", "native"
        )
        or "native",
        "decompose": _pick_bool(args.decompose, "DECOMPOSE", False),
        "table_region_source": _pick_str(
            args.table_region_source, "TABLE_REGION_SOURCE", "auto"
        )
        or "auto",
        "heading_level_strategy": _pick_str(
            args.heading_level_strategy, "HEADING_LEVEL_STRATEGY", "model"
        )
        or "model",
        "toc_heading_levels": _pick_bool(
            args.toc_heading_levels, "TOC_HEADING_LEVELS", False
        ),
        "title_heading": _pick_bool(
            args.title_heading, "TITLE_HEADING", False
        ),
        "image_heading_plan_b": _pick_bool(
            getattr(args, "image_heading_plan_b", None),
            "IMAGE_HEADING_PLAN_B",
            True,
        ),
        "code_table_html": _pick_bool(
            args.code_table_html, "CODE_TABLE_HTML", False
        ),
        "split_levels": _pick_split_levels(
            args.split_levels, "SPLIT_LEVELS"
        ),
        "split_output_dir": _pick_path(
            args.split_output_dir, "SPLIT_OUTPUT_DIR"
        ),
        "split_include_front_matter": _pick_bool(
            args.split_include_front_matter,
            "SPLIT_INCLUDE_FRONT_MATTER",
            True,
        ),
        "cache": _pick_bool(args.cache, "CACHE", True),
        "preflight": _pick_bool(args.preflight, "PREFLIGHT", False),
        "preflight_assume_yes": _pick_bool(
            args.preflight_assume_yes, "PREFLIGHT_ASSUME_YES", False
        ),
        "log_llm_prompts": _pick_bool(
            args.log_llm_prompts, "LOG_LLM_PROMPTS", False
        ),
        "llm_call_metrics": _pick_bool(
            args.llm_call_metrics, "LLM_CALL_METRICS", False
        ),
        "retries": _pick_int(args.retries, "RETRIES", 3),
        "timeout": _pick_float(args.timeout, "TIMEOUT", 120.0),
        "max_tokens": (
            args.max_tokens
            if args.max_tokens is not None
            else env_optional_int("MAX_TOKENS")
        ),
        "enable_thinking": _pick_optional_bool(
            args.enable_thinking, "ENABLE_THINKING"
        ),
        "verbose": _pick_bool(args.verbose, "VERBOSE", False),
    }


def _single_output_path(args: argparse.Namespace) -> Optional[Path]:
    output = _pick_path(args.output, "OUTPUT")
    output_dir = _pick_path(args.output_dir, "OUTPUT_DIR")
    if output is not None and output_dir is not None:
        raise ConfigError("--output 与 --output-dir 不能同时使用")
    if output is not None:
        return output
    if output_dir is not None:
        return output_dir / f"{args.pdf.stem}.docx"
    return None


def _print_batch_results(results: List[dict]) -> None:
    for item in results:
        if item["status"] == "ok":
            target = item.get("docx") or item.get("workdir") or ""
            split_docs = item.get("split_docs") or []
            if split_docs:
                target += f"（切分 {len(split_docs)} 个）"
            print(f"[ok] {item['source']} -> {target}")
        else:
            print(
                f"[failed] {item.get('source_path') or item['source']}: "
                f"{item.get('error', '')}"
            )


def _print_excel_results(results: List[object]) -> None:
    for item in results:
        if item.error:
            print(f"[failed] {item.source}: {item.error}")
        else:
            print(f"[excel] {item.source} -> {item.output}")


def _run_preflight(
    path: Path,
    *,
    recursive: bool,
    output_path: Path,
    assume_yes: bool,
    jobs: int = 1,
) -> bool:
    report = preflight_path(
        path,
        recursive=recursive,
        output_path=output_path,
        jobs=jobs,
    )
    print_report(report)
    return confirm_preflight(report, assume_yes=assume_yes)


def main(argv: Optional[List[str]] = None) -> int:
    force_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    log = get_logger()

    try:
        if args.env_file is not None:
            loaded = load_env_file(args.env_file)
            if loaded is None:
                raise ConfigError(f"环境配置文件不存在: {args.env_file}")
        else:
            load_env_file()

        common = _config_values(args)
        dry_run = bool(common["dry_run"])

        if args.pdf.is_dir():
            if _pick_path(args.output, "OUTPUT") is not None:
                raise ConfigError(
                    "目录输入不支持 --output 或 DOC2LLM_OUTPUT，请使用 --output-dir"
                )
            jobs = _pick_int(args.jobs, "JOBS", 3)
            if not 1 <= jobs <= 16:
                raise ConfigError("jobs 取值范围为 1~16")
            recursive = _pick_bool(args.recursive, "RECURSIVE", False)
            workdir = _pick_path(args.workdir, "WORKDIR")
            batch_root = resolve_batch_root(args.pdf, workdir)
            output_dir = _pick_path(args.output_dir, "OUTPUT_DIR")
            if output_dir is not None and output_dir.exists() and not output_dir.is_dir():
                raise ConfigError(f"输出目录不是文件夹: {output_dir}")

            setup_logging(batch_root, bool(common["verbose"]))
            exclude = None
            if output_dir is not None:
                out_abs = output_dir.resolve()
                root_abs = args.pdf.resolve()
                if out_abs == root_abs:
                    raise ConfigError("输出目录不能与输入目录相同")
                if is_within(out_abs, root_abs):
                    exclude = out_abs
            pdfs, workbooks = discover_inputs(
                args.pdf, recursive, exclude=exclude
            )
            if not pdfs and not workbooks:
                raise ConfigError(
                    f"目录中没有可处理的 PDF/图片/Excel 文件: {args.pdf}"
                )
            if common["preflight"]:
                if pdfs:
                    if not _run_preflight(
                        args.pdf,
                        recursive=recursive,
                        output_path=batch_root / "preflight_report.json",
                        assume_yes=bool(common["preflight_assume_yes"]),
                        jobs=jobs,
                    ):
                        log.info("预检后已取消批量处理")
                        return 1
                else:
                    log.info("目录中没有 PDF，跳过预检")

            excel_sheets = None
            if workbooks and args.excel_sheet:
                from doc2llm.excel_clean import parse_sheet_names

                excel_sheets = parse_sheet_names(args.excel_sheet)

            log.info(
                "开始批量处理 {} 个 PDF/图片、{} 个 Excel：并发={}，递归={}，批量目录={}",
                len(pdfs),
                len(workbooks),
                jobs,
                recursive,
                batch_root,
            )
            result = run_directory(
                args.pdf,
                pdfs=pdfs,
                workbooks=workbooks,
                recursive=recursive,
                jobs=jobs,
                options=common,
                batch_root=batch_root,
                output_dir=output_dir,
                excel_sheets=excel_sheets,
                excel_header_row=args.excel_header_row,
                excel_overwrite=args.excel_overwrite,
            )
            _print_batch_results(result.pdf_results)
            _print_excel_results(result.excel_results)
            print(f"批量汇总: {result.summary_path}")
            if result.failed_path is not None:
                print(f"失败清单: {result.failed_path}")
            failed = (
                sum(1 for item in result.pdf_results if item["status"] != "ok")
                + sum(1 for item in result.excel_results if item.error)
            )
            total = len(result.pdf_results) + len(result.excel_results)
            log.info("批量处理完成：成功 {}，失败 {}", total - failed, failed)
            return 0 if failed == 0 else 2

        cfg = Config(
            pdf_path=args.pdf,
            output_path=_single_output_path(args),
            workdir=_pick_path(args.workdir, "WORKDIR"),
            **common,
        )
        if cfg.preflight:
            if not _run_preflight(
                cfg.pdf_path,
                recursive=False,
                output_path=cfg.safe_run_dir() / "preflight_report.json",
                assume_yes=cfg.preflight_assume_yes,
            ):
                log.info("预检后已取消处理")
                return 1
        result = Pipeline(cfg).run()
    except KeyboardInterrupt:
        log.warning("已中断")
        return 130
    except (Doc2LLMError, OSError) as exc:
        log.error(str(exc))
        return 2

    if dry_run:
        print(f"[dry-run] 页面渲染与标注完成，产物目录: {result.workdir}")
        if result.summary_json:
            print(f"运行汇总: {result.summary_json}")
    else:
        print(f"文档 JSON: {result.document_json}")
        if result.docx:
            print(f"Word 文档: {result.docx}")
        if result.split_docs:
            print(f"切分文档: {len(result.split_docs)} 个 -> {result.split_docs[0].parent}")
        if result.summary_json:
            print(f"运行汇总: {result.summary_json}")
    return 0


if __name__ == "__main__":
    sys.exit(main())