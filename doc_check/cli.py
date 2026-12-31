# -*- coding: utf-8 -*-
"""命令行入口。"""

import argparse
import shutil
import tempfile
from collections import Counter
from pathlib import Path, PurePosixPath
from typing import List, Optional, Sequence

from ingestion.detection import real_format_detection_enabled

from .archives import archive_extract_dir, inspect_archive
from .checks import Checks
from .constants import (
    APP_NAME,
    SEVERITY_PROBLEM,
    STATUS_DIRS,
    STATUS_ISSUES,
    STATUS_OK,
    STATUS_UNSUPPORTED,
    SUPPORTED_EXTS,
    __version__,
)
from .dispatch import _kind_for
from .inputs import collect_inputs
from .logging_setup import LOG, setup_logging
from .models import FileResult, _append_error, _error_reason
from .real_format import apply_detection, detect_for, route_target
from .report import _walk_results, write_reports
from .utils import copy_file, is_archive_path, unique_path
from .word import WordSession


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=APP_NAME,
        description="检测 Word/PDF/Excel 文档与压缩包的结构/格式问题，"
                    "并按 ok/issues/unsupported 三个目录归档，"
                    "压缩包解压到 zipfile/ 目录。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例:\n"
            "  python doc_check.py D:\\docs -r\n"
            "  python doc_check.py D:\\docs -r -o D:\\check_out --overwrite\n"
            "  python doc_check.py a.docx b.pdf c.xlsx photo.png bundle.zip\n"
        ),
    )
    parser.add_argument("inputs", nargs="+", help="待检测文件或目录")
    parser.add_argument(
        "-o", "--outdir", default="doc_check_output",
        help="输出根目录（默认 ./doc_check_output），内部生成 "
             "ok/ issues/ unsupported/ 和 zipfile/ 目录",
    )
    parser.add_argument("-r", "--recursive", action="store_true",
                        help="递归处理子目录")
    parser.add_argument("--overwrite", action="store_true",
                        help="覆盖同名输出；默认自动追加序号")
    parser.add_argument("--keep-temp", action="store_true",
                        help="保留转换用的临时目录，便于排查")
    parser.add_argument("--no-word-com", action="store_true",
                        help="不调用 Word/WPS COM（.doc/.wps 将无法检测，"
                             "docx 跨页表格改用启发式分页标记检测）")
    group = parser.add_argument_group(
        "检测项开关",
        "默认全部开启；用 --no-xxx 关闭对应检测项；"
        "--table-exists 默认关闭，需显式开启。")
    group.add_argument("--heading", action=argparse.BooleanOptionalAction,
                       default=True, help="检测标题被标成正文")
    group.add_argument("--image", action=argparse.BooleanOptionalAction,
                       default=True, help="检测图片（PDF 图片、图片文件）")
    group.add_argument("--table", action=argparse.BooleanOptionalAction,
                       default=True, help="检测表格（总开关，关闭后忽略下面表格项）")
    group.add_argument("--table-nested", action=argparse.BooleanOptionalAction,
                       default=True, help="检测嵌套表格")
    group.add_argument("--table-cross-page", action=argparse.BooleanOptionalAction,
                       default=True, help="检测跨页表格")
    group.add_argument("--table-unruled", action=argparse.BooleanOptionalAction,
                       default=True, help="检测 PDF 无框线/疑似未检出表格")
    group.add_argument("--table-exists", action=argparse.BooleanOptionalAction,
                       default=False,
                       help="检测是否存在表格（存在即标记为问题，默认关闭；"
                            "处理需 table_format=html_text）")
    group.add_argument("--heading-rule-inference",
                       action=argparse.BooleanOptionalAction, default=False,
                       help="DOCX 无目录时启用纯规则标题识别与定级检测（默认关闭）")
    group.add_argument("--real-format-detection",
                       action=argparse.BooleanOptionalAction, default=None,
                       help="启用四级真实格式识别并按真实类型路由、记录后缀不一致告警"
                            "（默认读 DOC2LLM_REAL_FORMAT_DETECTION 或关闭）")
    group.add_argument("--scanned", action=argparse.BooleanOptionalAction,
                       default=True, help="检测 PDF 扫描件")
    group.add_argument("--landscape", action=argparse.BooleanOptionalAction,
                       default=True, help="检测 PDF 横版页面")
    group.add_argument("--excel-header", action=argparse.BooleanOptionalAction,
                       default=True, help="检测 Excel 表头不在首行")
    group.add_argument("--excel-merged", action=argparse.BooleanOptionalAction,
                       default=True, help="检测 Excel 合并单元格")
    group.add_argument("--ppt", action=argparse.BooleanOptionalAction,
                       default=True, help="把 PPT 文件标记为有问题")
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="输出调试日志")
    parser.add_argument("--version", action="version",
                        version=APP_NAME + " " + __version__)
    return parser


def _inspect_via_package(path, workdir, word, checks):
    # 通过包门面解析 inspect_file，兼容对 doc_check.inspect_file 的 monkeypatch
    from . import inspect_file as entry
    return entry(path, workdir, word, checks)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(args.verbose)
    checks = Checks(
        headings=args.heading,
        images=args.image,
        tables=args.table,
        table_nested=args.table_nested,
        table_cross_page=args.table_cross_page,
        table_unruled=args.table_unruled,
        table_exists=args.table_exists,
        heading_rule_inference=args.heading_rule_inference,
        scanned=args.scanned,
        landscape=args.landscape,
        excel_header=args.excel_header,
        excel_merged=args.excel_merged,
        ppt=args.ppt,
        real_format_detection=real_format_detection_enabled(
            explicit=args.real_format_detection
        ),
    )

    outdir = Path(args.outdir).expanduser().resolve()
    inputs = [str(item) for item in args.inputs]

    for raw in inputs:
        candidate = Path(raw).expanduser().resolve()
        if candidate.is_dir() and candidate == outdir:
            LOG.error("输出目录不能与输入目录相同，请改用子目录，例如 -o %s",
                      candidate / "doc_check_output")
            return 2

    exclude_root = outdir
    jobs = collect_inputs(inputs, args.recursive, exclude_root)
    if not jobs:
        LOG.error("没有找到可处理的文件")
        return 2

    LOG.info("待检测文件: %d 个", len(jobs))
    LOG.info("输出根目录: %s", outdir)

    for status in STATUS_DIRS:
        (outdir / status).mkdir(parents=True, exist_ok=True)

    word = WordSession()
    if args.no_word_com:
        word.disabled = True

    results: List[FileResult] = []
    used_targets: set = set()

    def place(src: Path, relative: str, status: str) -> Path:
        key = str((outdir / status / relative).resolve()).lower()
        target = outdir / status / relative
        if key in used_targets:
            target = unique_path(target, False)
        while str(target.resolve()).lower() in used_targets:
            target = unique_path(target, False)
        used_targets.add(str(target.resolve()).lower())
        return copy_file(src, target, args.overwrite)

    try:
        for index, (src, parent) in enumerate(jobs, 1):
            relative = str(parent / src.name) if str(parent) != "." else src.name
            LOG.info("[%d/%d] %s", index, len(jobs), src)
            dummy = FileResult(source=src, relative=relative,
                               kind=_kind_for(Path(src), checks))

            if is_archive_path(Path(src)):
                try:
                    extract_dir = archive_extract_dir(outdir, relative,
                                                      args.overwrite)
                    dummy = inspect_archive(Path(src), relative, extract_dir,
                                            word, args.keep_temp, checks=checks)
                except Exception as exc:  # noqa: BLE001
                    reason = _error_reason(exc)
                    LOG.debug("压缩包处理失败堆栈", exc_info=True)
                    LOG.warning("压缩包检测失败 %s：%s", src, reason)
                    dummy.status = STATUS_UNSUPPORTED
                    dummy.error = reason
                member_counts = Counter(item.status for item in dummy.members)
                LOG.info("    压缩包成员 %d 个：正常 %d，有问题 %d，不支持 %d",
                         len(dummy.members), member_counts.get(STATUS_OK, 0),
                         member_counts.get(STATUS_ISSUES, 0),
                         member_counts.get(STATUS_UNSUPPORTED, 0))
                LOG.info("    -> %s", dummy.status)
                results.append(dummy)
                try:
                    place(src, relative, dummy.status)
                except Exception as exc:  # noqa: BLE001
                    reason = _error_reason(exc)
                    LOG.error("复制失败: %s -> %s", src, reason)
                    dummy.status = STATUS_UNSUPPORTED
                    _append_error(dummy, "复制失败：%s" % reason)
                continue

            det = None
            if checks.real_format_detection:
                det = detect_for(Path(src))
                apply_detection(dummy, det)

            if (
                src.suffix.lower() not in SUPPORTED_EXTS
                and not checks.real_format_detection
            ):
                dummy.status = STATUS_UNSUPPORTED
                dummy.error = "不支持的格式：%s" % (src.suffix or "无扩展名")
                results.append(dummy)
                try:
                    place(src, relative, STATUS_UNSUPPORTED)
                except Exception as exc:  # noqa: BLE001
                    reason = _error_reason(exc)
                    LOG.error("复制失败: %s -> %s", src, reason)
                    _append_error(dummy, "复制失败：%s" % reason)
                continue

            temp_dir = tempfile.mkdtemp(prefix="doc_check_")
            try:
                kind, issues, notes = _inspect_via_package(
                    Path(src), Path(temp_dir), word, checks)
                dummy.kind = kind
                dummy.issues = issues
                for item in notes:
                    if item not in dummy.notes:
                        dummy.notes.append(item)
                dummy.finish()
            except Exception as exc:  # noqa: BLE001
                reason = _error_reason(exc)
                LOG.debug("检测失败堆栈", exc_info=True)
                LOG.warning("检测失败 %s：%s", src, reason)
                dummy.status = STATUS_UNSUPPORTED
                dummy.error = reason
                if not dummy.kind:
                    dummy.kind = _kind_for(Path(src), checks)
            finally:
                if args.keep_temp:
                    LOG.info("保留临时目录: %s", temp_dir)
                else:
                    shutil.rmtree(temp_dir, ignore_errors=True)

            if det is not None:
                _target_kind, target_ext = route_target(det, src.suffix.lower())
                if target_ext and Path(relative).suffix.lower() != target_ext:
                    rel_path = PurePosixPath(relative)
                    relative = (
                        rel_path.parent / (rel_path.stem + target_ext)
                    ).as_posix()
                    dummy.relative = relative

            LOG.info("    -> %s（%d 个问题）", dummy.status, len(dummy.issues))
            results.append(dummy)
            try:
                place(src, relative, dummy.status)
            except Exception as exc:  # noqa: BLE001
                reason = _error_reason(exc)
                LOG.error("复制失败: %s -> %s", src, reason)
                dummy.status = STATUS_UNSUPPORTED
                _append_error(dummy, "复制失败：%s" % reason)
    finally:
        word.close()

    write_reports(outdir, inputs, results, checks=checks)

    all_items = list(_walk_results(results))
    counts = Counter(item.status for item in results)
    member_counts = Counter(item.status for item in all_items if item.member_of)
    problems = Counter(
        issue.category for item in all_items for issue in item.issues
        if issue.severity == SEVERITY_PROBLEM
    )
    LOG.info("检测完成：正常 %d，有问题 %d，不支持/失败 %d",
             counts.get(STATUS_OK, 0), counts.get(STATUS_ISSUES, 0),
             counts.get(STATUS_UNSUPPORTED, 0))
    LOG.info("压缩包成员：正常 %d，有问题 %d，不支持 %d",
             member_counts.get(STATUS_OK, 0),
             member_counts.get(STATUS_ISSUES, 0),
             member_counts.get(STATUS_UNSUPPORTED, 0))
    if problems:
        LOG.info("问题分布：%s", "，".join(
            "%s %d" % (key, value) for key, value in problems.most_common()
        ))
    return 0
