from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List, Optional, Union

from doc2llm.exceptions import Doc2LLMError
from doc2llm.logger import force_utf8_stdio

from .config import load_config
from .models import DocxSolverError, NestedTableResult, TocFixResult
from .nested_tables import convert_nested_tables_to_html
from .service import fix_toc_and_split
from .splitter import split_docx_by_levels
from .toc_fix import fix_headings_by_toc


def _apply_cli_overrides(args: argparse.Namespace, config):
    if getattr(args, "clear_direct_formatting", None) is not None:
        config.clear_direct_formatting = args.clear_direct_formatting
    return config


def _write_report(
    result: Union[TocFixResult, NestedTableResult], report_path: Optional[Path]
) -> None:
    if report_path is None:
        return
    report_path = Path(report_path).expanduser().resolve()
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(
        json.dumps(result.report.to_dict(), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _print_fix_summary(result: TocFixResult) -> None:
    report = result.report
    print(
        "目录条目: {}，已修改: {}，已正确: {}，未匹配: {}，新建样式: {}".format(
            report.toc_entries,
            len(report.fixed),
            len(report.already_ok),
            len(report.unmatched),
            ", ".join(report.created_styles) or "无",
        )
    )
    for item in report.unmatched:
        print(f"  未匹配: {item.title}（层级 {item.level}）：{item.reason}")
    print(f"已保存: {result.output}")


def _print_nested_summary(result: NestedTableResult) -> None:
    report = result.report
    print(
        "顶层表格: {}，含嵌套表已转 HTML: {}".format(
            report.tables_scanned, len(report.converted)
        )
    )
    for item in report.converted:
        print(
            "  表格 {}: {} 行 x {} 列，嵌套表 {} 个，HTML {} 字符".format(
                item.table_index,
                item.rows,
                item.columns,
                item.nested_tables,
                item.html_length,
            )
        )
    print(f"已保存: {result.output}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx_solver",
        description="按已有目录修正 docx 标题，并按指定标题层级拆分文档",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    fix = subparsers.add_parser("fix-toc", help="按已有目录页修正文档标题")
    fix.add_argument("input", type=Path, help="待处理的 .docx 文件")
    fix.add_argument(
        "-o", "--output", type=Path, default=None,
        help="输出 docx；默认 <原名>_heading_fixed.docx",
    )
    fix.add_argument("--config", type=Path, default=None, help="配置 JSON")
    fix.add_argument("--report", type=Path, default=None, help="输出报告 JSON")
    fix.add_argument(
        "--clear-direct-formatting",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="套用标题样式时清除冲突的正文直接格式",
    )

    nested = subparsers.add_parser(
        "nested-tables",
        help="将包含嵌套表格的表格转为 HTML 标签文本",
    )
    nested.add_argument("input", type=Path, help="待处理的 .docx 文件")
    nested.add_argument(
        "-o", "--output", type=Path, default=None,
        help="输出 docx；默认 <原名>_nested_tables_html.docx",
    )
    nested.add_argument("--report", type=Path, default=None, help="输出报告 JSON")
    nested.add_argument(
        "--overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目标文件已存在时是否覆盖",
    )

    split = subparsers.add_parser("split", help="按指定标题层级拆分 docx")
    split.add_argument("input", type=Path, help="待拆分的 .docx 文件")
    split.add_argument(
        "-l", "--levels", required=True,
        help="切分标题层级，如 1 或 1,2；范围 1~6",
    )
    split.add_argument(
        "-o", "--output-dir", type=Path, default=None,
        help="输出目录；默认 .doc2llm/<docx 名>_split",
    )
    split.add_argument(
        "--include-front-matter",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="是否输出首个匹配标题前的前置内容",
    )
    split.add_argument(
        "--overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目标文件已存在时是否覆盖",
    )
    split.add_argument(
        "--carry-parent-headings",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="拆分时把上级标题带入每个拆分文档（如按二级拆分时带一级标题）",
    )

    run = subparsers.add_parser(
        "fix-and-split",
        help="先按已有目录修正标题，再按指定层级拆分",
    )
    run.add_argument("input", type=Path, help="待处理的 .docx 文件")
    run.add_argument(
        "-l", "--levels", required=True,
        help="切分标题层级，如 1 或 1,2；范围 1~6",
    )
    run.add_argument(
        "-o", "--output", type=Path, default=None,
        help="标题修正后的 docx 输出路径；默认 <原名>_heading_fixed.docx",
    )
    run.add_argument(
        "--split-output-dir", type=Path, default=None,
        help="拆分输出目录（默认沿用 doc2llm 默认目录）",
    )
    run.add_argument("--config", type=Path, default=None, help="配置 JSON")
    run.add_argument("--report", type=Path, default=None, help="输出报告 JSON")
    run.add_argument(
        "--clear-direct-formatting",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="套用标题样式时清除冲突的正文直接格式",
    )
    run.add_argument(
        "--include-front-matter",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="是否输出首个匹配标题前的前置内容",
    )
    run.add_argument(
        "--overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目标文件已存在时是否覆盖",
    )
    run.add_argument(
        "--carry-parent-headings",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="拆分时把上级标题带入每个拆分文档（如按二级拆分时带一级标题）",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    force_utf8_stdio()
    args = build_parser().parse_args(argv)
    try:
        if args.command == "fix-toc":
            config = _apply_cli_overrides(args, load_config(args.config))
            result = fix_headings_by_toc(
                args.input, output=args.output, config=config
            )
            _write_report(result, args.report)
            _print_fix_summary(result)
            return 0
        if args.command == "split":
            outputs = split_docx_by_levels(
                args.input,
                args.levels,
                args.output_dir,
                include_front_matter=args.include_front_matter,
                overwrite=args.overwrite,
                carry_parent_headings=args.carry_parent_headings,
            )
            for path in outputs:
                print(path)
            print(f"共切分 {len(outputs)} 个文档: {outputs[0].parent}")
            return 0
        if args.command == "nested-tables":
            nested_result = convert_nested_tables_to_html(
                args.input,
                args.output,
                overwrite=args.overwrite,
            )
            _write_report(nested_result, args.report)
            _print_nested_summary(nested_result)
            return 0
        config = _apply_cli_overrides(args, load_config(args.config))
        result = fix_toc_and_split(
            args.input,
            args.levels,
            output_docx=args.output,
            split_output_dir=args.split_output_dir,
            config=config,
            include_front_matter=args.include_front_matter,
            overwrite=args.overwrite,
            carry_parent_headings=args.carry_parent_headings,
        )
        _write_report(result.fix, args.report)
        _print_fix_summary(result.fix)
        for path in result.split_outputs:
            print(path)
        print(
            f"共切分 {len(result.split_outputs)} 个文档: "
            f"{result.split_outputs[0].parent}"
        )
        return 0
    except (DocxSolverError, Doc2LLMError, OSError, ValueError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
