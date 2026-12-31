# -*- coding: utf-8 -*-
"""命令行入口。"""

import argparse
import os
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from ingestion.detection import (
    get_cached_detection,
    real_format_detection_enabled,
)

from . import __version__
from .com import ComSession
from .constants import (
    APP_NAME,
    DEFAULT_TIMEOUT,
    ENC_EXTS,
    SUPPORTED_EXTS,
    is_archive_name,
)
from .context import Context
from .converter import convert_file
from .format_routing import target_ext_for_real_format
from .logging_setup import LOG, setup_logging
from .pipeline import LlmPipeline
from .utils import natural_key, unique_path, write_conversion_log


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=APP_NAME,
        description="面向多模态模型的文档预处理流水线（Office COM 优先，支持 ZIP/TIFF/ENC）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例:\n"
            "  python doc2pdf.py report.docx\n"
            "  python doc2pdf.py D:\\docs -r -o D:\\llm_input --overwrite\n"
            "  python doc2pdf.py secret.enc\n"
            "  python doc2pdf.py bundle.zip\n"
            "  python doc2pdf.py D:\\docs --mode archive -o D:\\pdf\n"
        ),
    )
    parser.add_argument("inputs", nargs="+", help="待转换文件或目录")
    parser.add_argument(
        "--mode", choices=["llm", "archive"], default="llm",
        help="llm：按源目录结构输出（默认，TIFF 逐页 PNG、ZIP 展开、"
             "非转换类型原样透传）；archive：旧版统一转 PDF 模式",
    )
    parser.add_argument(
        "-o", "--outdir",
        help="输出目录；llm 模式为输出根目录（默认 ./doc2pdf_output），"
             "archive 模式为镜像输出目录",
    )
    parser.add_argument("-r", "--recursive", action="store_true", help="递归处理子目录")
    parser.add_argument("--overwrite", action="store_true", help="覆盖已存在的输出文件")
    parser.add_argument(
        "--engine", default="auto",
        choices=["auto", "office", "powerpoint", "word", "wps", "libreoffice", "builtin"],
        help="转换引擎（默认 auto：Office COM 优先，失败后降级）",
    )
    parser.add_argument("--password", help="文档/压缩包密码，或 .enc 解密密码")
    parser.add_argument("--password-env", default="DOC2PDF_PASSWORD",
                        help="从该环境变量读取密码（默认 DOC2PDF_PASSWORD）")
    parser.add_argument(
        "--enc-mode", choices=["copy", "decrypt"], default="copy",
        help=".enc 处理方式：copy 原样复制（默认，保持相对目录结构）；"
             "decrypt 解密后按真实类型继续处理",
    )
    parser.add_argument("--decrypt-cmd",
                        help="外部解密命令模板，占位符 {input} {output} {password}")
    parser.add_argument("--zip-mode", choices=["merge", "separate"], default="merge",
                        help="仅 archive 模式有效：merge 合并为一个 PDF，separate 按成员拆分；"
                             "llm 模式固定逐文件输出")
    parser.add_argument("--libreoffice", help="soffice.exe 路径（自动探测失败时使用）")
    parser.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT,
                        help="单个外部进程超时秒数（默认 180）")
    parser.add_argument("--keep-temp", action="store_true", help="保留临时目录便于排查")
    parser.add_argument("--log-file", help="同时写入日志文件")
    parser.add_argument("--dry-run", action="store_true", help="只打印计划，不执行转换")
    parser.add_argument(
        "--real-format-detection", action=argparse.BooleanOptionalAction,
        default=None,
        help="按四级真实格式识别结果分流与转换（默认读 DOC2LLM_REAL_FORMAT_DETECTION 或关闭）",
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="输出调试日志")
    parser.add_argument("--version", action="version",
                        version=APP_NAME + " " + __version__)
    return parser


def construct_context(args: argparse.Namespace) -> Context:
    password = args.password or os.environ.get(args.password_env)
    return Context(
        outdir=Path(args.outdir).expanduser().resolve() if args.outdir else None,
        overwrite=args.overwrite,
        engine=args.engine,
        password=password,
        zip_mode=args.zip_mode,
        enc_mode=args.enc_mode,
        decrypt_cmd=args.decrypt_cmd,
        libreoffice=args.libreoffice,
        timeout=args.timeout,
        keep_temp=args.keep_temp,
        dry_run=args.dry_run,
        real_format_detection=real_format_detection_enabled(
            explicit=args.real_format_detection
        ),
    )


def collect_inputs(
    paths: Sequence[str],
    recursive: bool,
    real_format_detection: bool = False,
) -> List[Tuple[Path, Path]]:
    """返回 (源文件, 用于计算相对路径的根目录)。"""
    result: List[Tuple[Path, Path]] = []

    def accept(item: Path) -> bool:
        if not real_format_detection:
            return item.suffix.lower() in SUPPORTED_EXTS
        if is_archive_name(item.name):
            return False
        if item.suffix.lower() in ENC_EXTS:
            return True
        det = get_cached_detection(item)
        return bool(target_ext_for_real_format(det, for_archive=True))

    for raw in paths:
        path = Path(raw).expanduser().resolve()
        if path.is_dir():
            pattern = "**/*" if recursive else "*"
            for item in sorted(path.glob(pattern), key=lambda p: natural_key(str(p))):
                if item.is_file() and accept(item):
                    result.append((item, path))
        elif path.is_file():
            if not accept(path):
                LOG.warning("跳过不支持的格式: %s", path)
                continue
            result.append((path, path.parent))
        else:
            LOG.warning("路径不存在: %s", path)
    return result


def resolve_output(src: Path, root: Path, ctx: Context) -> Path:
    if ctx.outdir:
        try:
            relative = src.resolve().relative_to(root.resolve())
        except ValueError:
            relative = Path(src.name)
        target = ctx.outdir / relative
    else:
        target = src

    # 暂不处理 .enc：保持原扩展名，原样复制
    if src.suffix.lower() in ENC_EXTS and ctx.enc_mode == "copy":
        return target
    return target.with_suffix(".pdf")


def plan_jobs(jobs: Sequence[Tuple[Path, Path]],
              ctx: Context) -> List[Tuple[Path, Path, Path]]:
    """预先计算输出路径，并规避同一批次内的同名冲突。"""
    base: List[Tuple[Path, Path, Path]] = [
        (src, root, resolve_output(src, root, ctx)) for src, root in jobs
    ]
    counts: Dict[str, int] = {}
    for _, _, dst in base:
        key = str(dst).lower()
        counts[key] = counts.get(key, 0) + 1

    planned: List[Tuple[Path, Path, Path]] = []
    for src, root, dst in base:
        target = dst
        if counts.get(str(dst).lower(), 0) > 1:
            # 例如 a.doc 与 a.docx：a_doc.pdf / a_docx.pdf，避免相互覆盖
            target = dst.with_name(
                "%s_%s%s" % (dst.stem, src.suffix.lstrip(".").lower(), dst.suffix)
            )
        target = unique_path(target, ctx.overwrite)
        planned.append((src, root, target))
    return planned


def _init_pythoncom() -> Optional[object]:
    if os.name != "nt":
        return None
    try:
        import pythoncom
        pythoncom.CoInitialize()
        return pythoncom
    except Exception:
        return None


def _uninit_pythoncom(pythoncom: Optional[object]) -> None:
    if pythoncom is None:
        return
    try:
        pythoncom.CoUninitialize()
    except Exception:
        pass


def run_llm(args: argparse.Namespace, ctx: Context) -> int:
    root = (
        Path(args.outdir).expanduser().resolve()
        if args.outdir else (Path.cwd() / "doc2pdf_output")
    )
    if args.zip_mode != "merge":
        LOG.warning("LLM 模式固定逐文件输出，--zip-mode 参数已忽略")
    ctx.outdir = root
    pythoncom = _init_pythoncom()
    try:
        return LlmPipeline(ctx, args.inputs, args.recursive, root).run()
    finally:
        _uninit_pythoncom(pythoncom)


def run_archive(args: argparse.Namespace, ctx: Context) -> int:
    jobs = collect_inputs(
        args.inputs, args.recursive,
        real_format_detection=ctx.real_format_detection,
    )
    if not jobs:
        LOG.error("没有找到可处理的文件")
        return 2
    planned = plan_jobs(jobs, ctx)

    if ctx.outdir:
        ctx.outdir.mkdir(parents=True, exist_ok=True)

    session = ComSession()
    pythoncom = _init_pythoncom()
    success = 0
    failed = 0
    records: List[str] = []
    try:
        for src, _root, dst in planned:
            if ctx.dry_run:
                LOG.info("[计划] %s -> %s", src, dst)
                continue
            try:
                actual_output = convert_file(src, dst, ctx, session=session)
                LOG.info("完成: %s", actual_output)
                records.append("%s --> %s" % (src.resolve(),
                                              Path(actual_output).resolve()))
                success += 1
            except Exception as exc:  # noqa: BLE001
                LOG.error("失败: %s -> %s", src, exc)
                LOG.debug("详细堆栈", exc_info=True)
                if dst.exists() and dst.stat().st_size < 100:
                    try:
                        dst.unlink()
                    except OSError:
                        pass
                failed += 1
    finally:
        session.close()
        _uninit_pythoncom(pythoncom)

    if records:
        log_root = ctx.outdir or Path.cwd()
        write_conversion_log(log_root / "conversion_log.txt", records)

    LOG.info("处理结束：成功 %d，失败 %d", success, failed)
    return 0 if failed == 0 else 1


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_intermixed_args(argv)
    ctx = construct_context(args)
    setup_logging(args.verbose, Path(args.log_file) if args.log_file else None)

    if args.mode == "llm":
        return run_llm(args, ctx)
    return run_archive(args, ctx)
