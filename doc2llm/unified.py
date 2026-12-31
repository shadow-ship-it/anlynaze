from __future__ import annotations

import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, List, Mapping, Optional, Sequence, Tuple

from doc2llm.batch import plan_batch_items, run_batch
from doc2llm.exceptions import ConfigError
from doc2llm.formats import IMAGE_SUFFIXES, is_image_path
from doc2llm.fsutil import ensure_within, is_within, iter_files
from doc2llm.logger import get_logger
from doc2llm.pipeline.common import _write_json

if TYPE_CHECKING:  # pragma: no cover - typing only, keeps openpyxl optional
    from doc2llm.excel_clean import BatchResult

log = get_logger()

# 统一目录扫描的输入类型：PDF/图片走大模型转 Word，Excel 走清理。
INPUT_SUFFIXES = (".pdf", ".xlsx", ".xlsm") + IMAGE_SUFFIXES


@dataclass
class DirectoryResult:
    pdf_results: List[dict]
    excel_results: List["BatchResult"]
    word_dir: Optional[Path]
    excel_dir: Optional[Path]
    summary_path: Path
    failed_path: Optional[Path]


def discover_inputs(
    root: Path,
    recursive: bool = False,
    exclude: Optional[Path] = None,
) -> Tuple[List[Path], List[Path]]:
    """Walk ``root`` once and split PDFs/images from workbooks.

    ``exclude`` skips an output subtree so re-runs do not pick up generated
    ``_cleaned`` workbooks.
    """
    root_abs = Path(root).expanduser()
    if not root_abs.is_dir():
        raise ConfigError(f"输入路径不是目录: {root_abs}")
    root_abs = root_abs.resolve()
    exclude_abs = Path(exclude).expanduser().resolve() if exclude else None
    if exclude_abs is not None:
        try:
            exclude_abs.relative_to(root_abs)
        except ValueError:
            exclude_abs = None  # 输出目录在输入目录之外，无需排除
        else:
            if exclude_abs == root_abs:
                exclude_abs = None  # 输入即输出时不能排除整棵树

    pdfs: List[Path] = []
    workbooks: List[Path] = []
    for path in iter_files(root_abs, INPUT_SUFFIXES, recursive):
        if exclude_abs is not None and is_within(path, exclude_abs):
            continue
        suffix = path.suffix.lower()
        if suffix == ".pdf" or suffix in IMAGE_SUFFIXES:
            pdfs.append(path)
        elif not path.name.startswith("~$"):
            workbooks.append(path)

    def _key(path: Path) -> str:
        return path.relative_to(root_abs).as_posix().lower()

    pdfs.sort(key=_key)
    workbooks.sort(key=_key)
    return pdfs, workbooks


def run_directory(
    root: Path,
    *,
    pdfs: Sequence[Path],
    workbooks: Sequence[Path],
    recursive: bool,
    jobs: int,
    options: Mapping[str, object],
    batch_root: Path,
    output_dir: Optional[Path],
    excel_sheets: Optional[Sequence[str]] = None,
    excel_header_row: Optional[int] = None,
    excel_overwrite: bool = True,
) -> DirectoryResult:
    """Process the already-discovered PDFs and workbooks in one pass.

    Outputs are split by processing method under ``output_dir``:
    ``word/`` for generated .docx and ``excel/`` for ``*_cleaned`` workbooks.
    """
    root_abs = Path(root).expanduser().resolve()
    batch_abs = Path(batch_root).expanduser().resolve()
    output_abs = (
        Path(output_dir).expanduser().resolve() if output_dir is not None else None
    )

    word_dir = output_abs / "word" if output_abs is not None else None
    excel_dir = output_abs / "excel" if output_abs is not None else None

    started_at = datetime.now().astimezone().isoformat(timespec="seconds")
    started = time.perf_counter()

    merge_images = bool(options.get("merge_images"))
    pdf_items = (
        plan_batch_items(
            pdfs,
            root_abs,
            batch_abs,
            word_dir,
            merge_images=merge_images,
        )
        if pdfs
        else []
    )
    if pdf_items:
        if merge_images:
            grouped = sum(1 for item in pdf_items if item.kind == "image_group")
            log.info(
                "开始转换 {} 个输入（其中同目录图片合并 {} 组，合并开关开启）",
                len(pdf_items),
                grouped,
            )
        else:
            log.info("开始转换 {} 个 PDF/图片", len(pdf_items))
    pdf_results = run_batch(pdf_items, options, jobs) if pdf_items else []

    excel_results: List["BatchResult"] = []
    if workbooks:
        from doc2llm.excel_clean import clean_files

        log.info("开始清理 {} 个 Excel", len(workbooks))
        excel_results = clean_files(
            workbooks,
            root_abs,
            excel_dir,
            sheets=excel_sheets,
            header_row=excel_header_row,
            overwrite=excel_overwrite,
        )

    duration = round(time.perf_counter() - started, 2)
    summary_path = _write_summary(
        batch_abs,
        root_abs,
        pdf_results,
        excel_results,
        recursive=recursive,
        jobs=jobs,
        dry_run=bool(options.get("dry_run")),
        started_at=started_at,
        duration_seconds=duration,
    )
    failed_path = _write_failed(batch_abs, root_abs, pdf_results, excel_results)
    return DirectoryResult(
        pdf_results=pdf_results,
        excel_results=excel_results,
        word_dir=word_dir,
        excel_dir=excel_dir,
        summary_path=summary_path,
        failed_path=failed_path,
    )


def _relative_source(source: Path, root: Path) -> str:
    try:
        return source.resolve().relative_to(root).as_posix()
    except ValueError:
        return source.name


def _excel_item(root: Path, item: "BatchResult") -> dict:
    return {
        "source": _relative_source(item.source, root),
        "source_path": str(item.source),
        "status": "failed" if item.error else "ok",
        "output": str(item.output) if item.output else None,
        "sheets": [
            {
                "name": report.name,
                "merged_ranges": report.merged_ranges,
                "header_row": report.header_row,
                "deleted_rows": report.deleted_rows,
                "warning": report.warning,
            }
            for report in item.reports
        ],
        "error": item.error,
    }


def _write_summary(
    batch_root: Path,
    root: Path,
    pdf_results: Sequence[dict],
    excel_results: Sequence["BatchResult"],
    *,
    recursive: bool,
    jobs: int,
    dry_run: bool,
    started_at: str,
    duration_seconds: float,
) -> Path:
    pdf_succeeded = sum(1 for item in pdf_results if item.get("status") == "ok")
    excel_succeeded = sum(1 for item in excel_results if not item.error)
    payload = {
        "input": str(root),
        "recursive": recursive,
        "jobs": jobs,
        "dry_run": dry_run,
        "started_at": started_at,
        "duration_seconds": round(duration_seconds, 2),
        "pdf_count": len(pdf_results),
        "excel_count": len(excel_results),
        "succeeded": pdf_succeeded + excel_succeeded,
        "failed": (len(pdf_results) - pdf_succeeded)
        + (len(excel_results) - excel_succeeded),
        # 保留已有的 items 键（PDF），Excel 结果单独放在 excel_items。
        "items": list(pdf_results),
        "excel_items": [_excel_item(root, item) for item in excel_results],
    }
    path = ensure_within(batch_root / "batch_summary.json", batch_root)
    _write_json(path, payload, batch_root)
    return path


def _write_failed(
    batch_root: Path,
    root: Path,
    pdf_results: Sequence[dict],
    excel_results: Sequence["BatchResult"],
) -> Optional[Path]:
    failed: List[dict] = []
    for item in pdf_results:
        if item.get("status") == "ok":
            continue
        failed.append(
            {
                "path": str(item.get("source_path") or item.get("source") or ""),
                "relative_source": str(item.get("source") or ""),
                "members": list(item.get("members") or []),
                "kind": (
                    "image_group"
                    if item.get("kind") == "image_group"
                    else "image"
                    if is_image_path(item.get("source") or "")
                    else "pdf"
                ),
                "error": str(item.get("error") or ""),
                "duration_seconds": item.get("duration_seconds", 0.0),
            }
        )
    for item in excel_results:
        if not item.error:
            continue
        failed.append(
            {
                "path": str(item.source),
                "relative_source": _relative_source(item.source, root),
                "kind": "excel",
                "error": str(item.error),
                "duration_seconds": 0.0,
            }
        )
    if not failed:
        return None
    path = ensure_within(batch_root / "failed_files.json", batch_root)
    _write_json(path, {"failed_count": len(failed), "failed": failed}, batch_root)
    return path
