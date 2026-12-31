from __future__ import annotations

import argparse
import json
import multiprocessing
import re
import sys
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

import pymupdf
from docx import Document
from docx.oxml.ns import qn

from doc2llm.exceptions import Doc2LLMError, PreflightError
from doc2llm.formats import IMAGE_SUFFIXES
from doc2llm.fsutil import atomic_write_text, ensure_within, iter_files
from doc2llm.logger import force_utf8_stdio

SUPPORTED_EXTENSIONS = (".pdf", ".docx") + IMAGE_SUFFIXES


def _now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _default_report_path(root: Path) -> Path:
    name = re.sub(r"[^\w.\-]+", "_", root.name if root.is_dir() else root.stem)
    name = name.strip("_") or "preflight"
    return Path(".doc2llm") / f"_preflight_{name}" / "preflight_report.json"


def _base_result(path: Path, relative: str, kind: str) -> Dict[str, Any]:
    return {
        "path": relative,
        "absolute_path": str(path.resolve()),
        "kind": kind,
        "ok": False,
        "pages": None,
        "tables": 0,
        "table_pages": [],
        "images": 0,
        "image_pages": [],
        "has_tables": False,
        "has_images": False,
        "warnings": [],
        "error": None,
    }


def _check_pdf(path: Path, result: Dict[str, Any]) -> None:
    doc = pymupdf.open(path)
    try:
        if doc.needs_pass:
            raise PreflightError("PDF 已加密，需要密码")
        result["pages"] = doc.page_count
        for page_no, page in enumerate(doc, start=1):
            try:
                found = page.find_tables()
                table_count = len(found.tables) if found else 0
                if table_count:
                    result["tables"] += table_count
                    result["table_pages"].append(page_no)
            except Exception as exc:
                result["warnings"].append(
                    f"第 {page_no} 页表格检测失败: {type(exc).__name__}: {exc}"
                )
            try:
                image_count = len(page.get_images(full=True))
                if image_count:
                    result["images"] += image_count
                    result["image_pages"].append(page_no)
            except Exception as exc:
                result["warnings"].append(
                    f"第 {page_no} 页图片检测失败: {type(exc).__name__}: {exc}"
                )
    finally:
        doc.close()


def _check_word(path: Path, result: Dict[str, Any]) -> None:
    doc = Document(str(path))
    body = doc.element.body
    result["tables"] = len(body.findall(".//" + qn("w:tbl")))
    result["images"] = sum(
        1
        for rel in doc.part.rels.values()
        if rel.reltype.endswith("/image")
    )


def check_file(path: Path, *, relative: Optional[str] = None) -> Dict[str, Any]:
    """Check whether one PDF, DOCX or image contains tables and images."""
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        kind = "pdf"
    elif suffix == ".docx":
        kind = "word"
    elif suffix in IMAGE_SUFFIXES:
        kind = "image"
    else:
        kind = "word"
    result = _base_result(path, relative or path.name, kind)
    try:
        if suffix == ".pdf":
            _check_pdf(path, result)
        elif suffix == ".docx":
            _check_word(path, result)
        elif suffix in IMAGE_SUFFIXES:
            result["pages"] = 1
            result["images"] = 1
            result["image_pages"] = [1]
        else:
            raise PreflightError(
                f"仅支持 {', '.join(SUPPORTED_EXTENSIONS)} 文件: {path}"
            )
        result["ok"] = True
    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
    result["has_tables"] = result["tables"] > 0
    result["has_images"] = result["images"] > 0
    return result


def _discover_files(root: Path, recursive: bool) -> List[Path]:
    if root.is_file():
        if root.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise PreflightError(
                f"仅支持 {', '.join(SUPPORTED_EXTENSIONS)} 文件: {root}"
            )
        return [root]

    files = [
        path
        for path in iter_files(root, SUPPORTED_EXTENSIONS, recursive)
        if not path.name.startswith("~$")
    ]
    return sorted(files, key=lambda item: str(item).lower())


def _relative_name(root: Path, path: Path) -> str:
    if root.is_dir():
        return path.relative_to(root).as_posix()
    return path.name


def _failed_result(
    path: Path, relative: str, suffix: str, exc: Exception
) -> Dict[str, Any]:
    if suffix == ".pdf":
        kind = "pdf"
    elif suffix in IMAGE_SUFFIXES:
        kind = "image"
    else:
        kind = "word"
    result = _base_result(path, relative, kind)
    result["error"] = f"{type(exc).__name__}: {exc}"
    return result


def _check_files(
    files: Sequence[Path], root: Path, jobs: int
) -> List[Dict[str, Any]]:
    relative_names = [_relative_name(root, item) for item in files]
    if jobs <= 1 or len(files) <= 1:
        return [
            check_file(item, relative=relative)
            for item, relative in zip(files, relative_names)
        ]

    workers = max(1, min(jobs, len(files)))
    results: List[Optional[Dict[str, Any]]] = [None] * len(files)
    try:
        context = multiprocessing.get_context("spawn")
        with ProcessPoolExecutor(
            max_workers=workers, mp_context=context
        ) as executor:
            futures = {
                executor.submit(
                    check_file, item, relative=relative_names[index]
                ): index
                for index, item in enumerate(files)
            }
            for future in as_completed(futures):
                index = futures[future]
                try:
                    results[index] = future.result()
                except Exception as exc:
                    results[index] = _failed_result(
                        files[index],
                        relative_names[index],
                        files[index].suffix.lower(),
                        exc,
                    )
    except Exception:
        # Worker processes may be unavailable in restricted environments.
        return [
            check_file(item, relative=relative)
            for item, relative in zip(files, relative_names)
        ]

    for index, result in enumerate(results):
        if result is None:
            results[index] = _failed_result(
                files[index],
                relative_names[index],
                files[index].suffix.lower(),
                PreflightError("预检子进程未返回结果"),
            )
    return results  # type: ignore[return-value]


def _summarize(results: List[Dict[str, Any]]) -> Dict[str, int]:
    return {
        "total": len(results),
        "with_tables": sum(1 for item in results if item["has_tables"]),
        "with_images": sum(1 for item in results if item["has_images"]),
        "with_both": sum(
            1
            for item in results
            if item["has_tables"] and item["has_images"]
        ),
        "errors": sum(1 for item in results if not item["ok"]),
        "warnings": sum(len(item["warnings"]) for item in results),
    }


def _write_report(
    report: Dict[str, Any],
    output_path: Path,
    root: Path,
) -> Path:
    return atomic_write_text(
        output_path,
        json.dumps(report, ensure_ascii=False, indent=2),
        root,
    )


def preflight_path(
    path: Path,
    *,
    recursive: bool = False,
    output_path: Optional[Path] = None,
    jobs: int = 1,
) -> Dict[str, Any]:
    """Scan a PDF/DOCX/image file or directory and write a JSON report.

    The directory scan checks ``.pdf``, ``.docx`` and image files. Unreadable
    files are recorded with ``ok=false`` instead of aborting the whole scan.
    ``jobs`` enables file-level process concurrency; results keep the input
    order.
    """
    root = Path(path).expanduser()
    if not root.exists():
        raise PreflightError(f"预检路径不存在: {root}")
    root = root.resolve()

    files = _discover_files(root, recursive)
    if output_path is None:
        output_path = _default_report_path(root)
        output_root = Path.cwd()
    else:
        output_path = Path(output_path).expanduser()
        output_root = output_path.parent
    output_path = ensure_within(output_path, output_root)
    if output_path.suffix.lower() != ".json":
        raise PreflightError(f"预检报告必须是 .json 文件: {output_path}")

    results = _check_files(files, root, jobs)
    summary = _summarize(results)
    report = {
        "root": str(root),
        "generated_at": _now_iso(),
        "recursive": recursive,
        "extensions": list(SUPPORTED_EXTENSIONS),
        "summary": summary,
        "files": results,
        "report_path": str(output_path),
    }
    _write_report(report, output_path, output_root)
    return report


def print_report(report: Dict[str, Any]) -> None:
    summary = report["summary"]
    print(
        "预检完成：文件 {}，含表格 {}，含图片 {}，两者都有 {}，错误 {}，警告 {}".format(
            summary["total"],
            summary["with_tables"],
            summary["with_images"],
            summary["with_both"],
            summary["errors"],
            summary["warnings"],
        )
    )
    for item in report["files"]:
        if item["ok"]:
            tables = f"表格 {item['tables']}" if item["has_tables"] else "无表格"
            images = f"图片 {item['images']}" if item["has_images"] else "无图片"
            print(f"[ok] {item['path']}：{tables}，{images}")
        else:
            print(f"[failed] {item['path']}: {item['error']}")
    print(f"预检结果: {report['report_path']}")


def confirm_preflight(
    report: Dict[str, Any], *, assume_yes: bool = False
) -> bool:
    """Wait for interactive confirmation unless ``assume_yes`` is set."""
    if assume_yes:
        return True
    if not sys.stdin.isatty():
        raise PreflightError(
            "预检结果需要用户确认，但当前不是交互终端；"
            "请加 --yes 继续，或加 --no-preflight 跳过预检"
        )
    errors = report["summary"]["errors"]
    suffix = f"（{errors} 个文件校验失败）" if errors else ""
    answer = input(f"预检完成{suffix}，是否继续处理？[y/N] ")
    return answer.strip().lower() in {"y", "yes"}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doc2llm-preflight",
        description="检查 PDF/Word 目录中的表格和图片并生成 JSON 报告",
    )
    parser.add_argument("path", type=Path, help="PDF/DOCX 文件或目录")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="报告路径；默认 .doc2llm/_preflight_<名称>/preflight_report.json",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="递归扫描子目录",
    )
    parser.add_argument(
        "-j",
        "--jobs",
        type=int,
        default=1,
        help="并发扫描的文件数（1~16），默认 1",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    force_utf8_stdio()
    args = build_parser().parse_args(argv)
    try:
        if not 1 <= args.jobs <= 16:
            raise PreflightError("jobs 取值范围为 1~16")
        report = preflight_path(
            args.path,
            recursive=args.recursive,
            output_path=args.output,
            jobs=args.jobs,
        )
    except (Doc2LLMError, OSError) as exc:
        print(f"预检失败: {exc}", file=sys.stderr)
        return 2
    print_report(report)
    return 0 if report["summary"]["errors"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())