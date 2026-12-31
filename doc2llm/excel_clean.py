from __future__ import annotations

import argparse
import math
import os
import sys
import tempfile
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Set

from openpyxl import load_workbook

from doc2llm.exceptions import Doc2LLMError, ExcelCleanError
from doc2llm.fsutil import iter_files, prepare_file
from doc2llm.logger import force_utf8_stdio, get_logger

log = get_logger()

SUPPORTED_SUFFIXES = (".xlsx", ".xlsm")
_HEADER_WIDTH_RATIO = 0.6


@dataclass
class SheetReport:
    name: str
    merged_ranges: int
    header_row: Optional[int]
    deleted_rows: int
    warning: Optional[str] = None


@dataclass
class BatchResult:
    source: Path
    output: Optional[Path]
    reports: List[SheetReport]
    error: Optional[str] = None


def _merge_geometry(ws) -> List[tuple]:
    return [
        (range_.min_row, range_.max_row, range_.min_col, range_.max_col)
        for range_ in ws.merged_cells.ranges
    ]


def _banner_rows(geometry: Iterable[tuple], width: int) -> Set[int]:
    """Rows covered by one merge across the whole table are titles."""
    limit = max(2, width)
    rows: Set[int] = set()
    for min_row, max_row, min_col, max_col in geometry:
        if min_row != max_row:
            continue
        if max_col - min_col + 1 >= limit:
            rows.add(min_row)
    return rows


def split_merged_cells(ws) -> int:
    """Unmerge every range and copy the anchor value/style into all cells."""
    ranges = list(ws.merged_cells.ranges)
    if not ranges:
        return 0
    snapshots = []
    for range_ in ranges:
        anchor = ws.cell(row=range_.min_row, column=range_.min_col)
        snapshot = (
            str(range_),
            anchor.value,
            copy(anchor.font),
            copy(anchor.fill),
            copy(anchor.border),
            copy(anchor.alignment),
            anchor.number_format,
            copy(anchor.protection),
        )
        snapshot += (
            range_.min_row,
            range_.max_row,
            range_.min_col,
            range_.max_col,
        )
        snapshots.append(snapshot)

    for snapshot in snapshots:
        ws.unmerge_cells(snapshot[0])

    for snapshot in snapshots:
        (
            _,
            value,
            font,
            fill,
            border,
            alignment,
            number_format,
            protection,
            min_row,
            max_row,
            min_col,
            max_col,
        ) = snapshot
        for row in range(min_row, max_row + 1):
            for column in range(min_col, max_col + 1):
                cell = ws.cell(row=row, column=column)
                cell.value = value
                cell.font = font
                cell.fill = fill
                cell.border = border
                cell.alignment = alignment
                cell.number_format = number_format
                cell.protection = protection
    return len(snapshots)


def _sheet_rows(ws) -> dict:
    """Read all meaningful cell values in one pass.

    ``iter_rows`` is markedly faster than random-access ``ws.cell`` lookups for
    large sheets, and the result is shared by header detection and cleaning.
    """
    max_row, max_col = ws.max_row, ws.max_column
    rows = {}
    if max_row < 1 or max_col < 1:
        return rows
    for row_index, values in enumerate(
        ws.iter_rows(
            min_row=1, max_row=max_row, max_col=max_col, values_only=True
        ),
        start=1,
    ):
        cleaned = [
            value
            for value in values
            if value is not None
            and not (isinstance(value, str) and not value.strip())
        ]
        if cleaned:
            rows[row_index] = cleaned
    return rows


def _is_text(value: object) -> bool:
    return isinstance(value, str)


def detect_header_row(
    ws,
    exclude_rows: Optional[Iterable[int]] = None,
    rows: Optional[dict] = None,
) -> Optional[int]:
    """Return the first full table row that looks like a header.

    Rows that came from a wide single-row merge are treated as titles.
    A header must be text-only and span at least 60% of the table width;
    when no such row exists, the first wide row with data below wins.

    ``rows`` lets callers reuse an existing ``_sheet_rows`` result instead of
    rescanning the worksheet.
    """
    excluded = set(exclude_rows or ())
    if rows is None:
        rows = _sheet_rows(ws)
    if excluded:
        rows = {row: values for row, values in rows.items() if row not in excluded}
    if not rows:
        return None

    ordered = sorted(rows)
    width = max(len(values) for values in rows.values())
    if width < 2:
        # Single-column sheets have no reliable width signal.
        return ordered[0] if len(ordered) > 1 else None

    threshold = max(2, math.ceil(width * _HEADER_WIDTH_RATIO))
    for position, row in enumerate(ordered):
        values = rows[row]
        if len(values) < threshold or position == len(ordered) - 1:
            continue
        if all(_is_text(value) for value in values):
            return row
    for position, row in enumerate(ordered):
        if len(rows[row]) >= threshold and position < len(ordered) - 1:
            return row
    return ordered[0] if len(ordered) > 1 else None


def clean_sheet(ws, header_row: Optional[int] = None) -> SheetReport:
    name = ws.title
    geometry = _merge_geometry(ws)
    merged = split_merged_cells(ws)

    max_row = ws.max_row
    rows = _sheet_rows(ws)
    if not rows:
        return SheetReport(name, merged, None, 0, "空工作表，已跳过")

    width = max(len(values) for values in rows.values())
    banners = _banner_rows(geometry, width)

    if header_row is not None:
        if header_row < 1 or header_row > max_row:
            raise ExcelCleanError(
                f"工作表 {name} 的标题行超出范围: {header_row}"
                f"（共 {max_row} 行）"
            )
        header = header_row
    else:
        header = detect_header_row(ws, banners, rows=rows)
        if header is None:
            return SheetReport(name, merged, None, 0, "未检测到标题行，已保留全部行")

    deleted = header - 1
    if deleted > 0:
        ws.delete_rows(1, deleted)
    return SheetReport(name, merged, header, deleted)


def default_output_path(source: Path) -> Path:
    source = Path(source).expanduser()
    return source.with_name(f"{source.stem}_cleaned{source.suffix}")


def _resolve_target(
    source: Path,
    output: Optional[Path],
    overwrite: bool,
) -> Path:
    if output is None:
        target = default_output_path(source)
    else:
        target = Path(output).expanduser()
    if target.suffix.lower() not in SUPPORTED_SUFFIXES:
        raise ExcelCleanError(f"输出文件必须是 .xlsx 或 .xlsm: {target}")
    if source.suffix.lower() == ".xlsm" and target.suffix.lower() != ".xlsm":
        raise ExcelCleanError("含宏的 .xlsm 只能输出为 .xlsm，避免丢失 VBA")
    target = target.resolve(strict=False)
    if target == source:
        raise ExcelCleanError(f"输出文件不能覆盖源文件: {target}")
    if target.exists() and not overwrite:
        raise ExcelCleanError(f"目标文件已存在: {target}")
    return target


def _save_workbook(workbook, target: Path) -> None:
    target = prepare_file(target, target.parent)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.name}.",
        suffix=target.suffix,
        dir=str(target.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        workbook.save(str(tmp_path))
        os.replace(tmp_path, target)
    except BaseException:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise


def _select_sheets(workbook, sheets: Optional[Sequence[str]]) -> List[str]:
    names = list(workbook.sheetnames)
    if not sheets:
        return names
    selected: List[str] = []
    for name in sheets:
        if name not in names:
            raise ExcelCleanError(
                f"工作表不存在: {name}（可用: {', '.join(names)}）"
            )
        if name not in selected:
            selected.append(name)
    if not selected:
        raise ExcelCleanError("未选择任何工作表")
    return selected


def clean_workbook(
    source: Path,
    output: Optional[Path] = None,
    *,
    sheets: Optional[Sequence[str]] = None,
    header_row: Optional[int] = None,
    overwrite: bool = True,
) -> List[SheetReport]:
    """Split all merged cells, drop rows above the header, save a new file."""
    source = Path(source).expanduser()
    if not source.is_file():
        raise ExcelCleanError(f"Excel 文件不存在: {source}")
    suffix = source.suffix.lower()
    if suffix not in SUPPORTED_SUFFIXES:
        raise ExcelCleanError(
            f"仅支持 {', '.join(SUPPORTED_SUFFIXES)} 文件: {source}"
        )
    source = source.resolve()
    target = _resolve_target(source, output, overwrite)

    try:
        workbook = load_workbook(
            str(source),
            keep_vba=suffix == ".xlsm",
            data_only=False,
        )
    except Exception as exc:
        raise ExcelCleanError(f"无法读取 Excel 文件: {source}（{exc}）") from exc
    try:
        reports = []
        for name in _select_sheets(workbook, sheets):
            sheet = workbook[name]
            if not hasattr(sheet, "merged_cells"):
                reports.append(
                    SheetReport(name, 0, None, 0, "非普通工作表，已跳过")
                )
                continue
            reports.append(clean_sheet(sheet, header_row))
        _save_workbook(workbook, target)
    finally:
        workbook.close()
    log.debug("Excel 清理完成: {} -> {}", source, target)
    return reports


def discover_workbooks(root: Path, recursive: bool = False) -> List[Path]:
    """List .xlsx/.xlsm files, skipping Excel lock files like ``~$a.xlsx``."""
    return [
        path
        for path in iter_files(root, SUPPORTED_SUFFIXES, recursive)
        if not path.name.startswith("~$")
    ]


def clean_files(
    files: Sequence[Path],
    root: Path,
    output_dir: Optional[Path] = None,
    *,
    sheets: Optional[Sequence[str]] = None,
    header_row: Optional[int] = None,
    overwrite: bool = True,
) -> List[BatchResult]:
    """Clean an already-discovered list of workbooks.

    ``files`` is used as-is so callers can share one directory walk with other
    formats; ``root`` only anchors the relative paths mirrored into
    ``output_dir``. Failures do not stop the batch.
    """
    root = Path(root).expanduser().resolve()
    out_root = Path(output_dir).expanduser() if output_dir else None
    results: List[BatchResult] = []
    for source in files:
        source = Path(source)
        try:
            relative = source.resolve().relative_to(root)
        except ValueError:
            relative = Path(source.name)
        if out_root is None:
            target = default_output_path(source)
        else:
            target = (
                out_root / relative.parent / f"{source.stem}_cleaned{source.suffix}"
            )
        try:
            reports = clean_workbook(
                source,
                target,
                sheets=sheets,
                header_row=header_row,
                overwrite=overwrite,
            )
            results.append(BatchResult(source, target, reports))
        except (Doc2LLMError, OSError) as exc:
            results.append(BatchResult(source, None, [], str(exc)))
        except Exception as exc:
            results.append(
                BatchResult(source, None, [], f"{type(exc).__name__}: {exc}")
            )
    return results


def clean_directory(
    root: Path,
    output_dir: Optional[Path] = None,
    *,
    recursive: bool = False,
    sheets: Optional[Sequence[str]] = None,
    header_row: Optional[int] = None,
    overwrite: bool = True,
) -> List[BatchResult]:
    """Clean every workbook under ``root``; failures do not stop the batch."""
    root = Path(root).expanduser()
    if not root.is_dir():
        raise ExcelCleanError(f"目录不存在: {root}")
    root = root.resolve()
    files = discover_workbooks(root, recursive)
    if not files:
        raise ExcelCleanError(f"目录中没有 .xlsx/.xlsm 文件: {root}")
    return clean_files(
        files,
        root,
        output_dir,
        sheets=sheets,
        header_row=header_row,
        overwrite=overwrite,
    )


def parse_sheet_names(values: Optional[Sequence[str]]) -> Optional[List[str]]:
    if not values:
        return None
    names: List[str] = []
    for value in values:
        for part in value.split(","):
            name = part.strip()
            if name and name not in names:
                names.append(name)
    return names or None


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doc2llm-excel",
        description="拆分 Excel 合并单元格、按标题行删除上方内容",
    )
    parser.add_argument(
        "excel", type=Path, help="待处理的 .xlsx / .xlsm 文件或目录"
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="单文件输出路径；默认在源文件旁生成 <原名>_cleaned（与源文件同后缀）",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="目录输入的输出根目录，按相对路径镜像；默认每个文件旁生成 _cleaned",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="目录输入时递归处理子目录",
    )
    parser.add_argument(
        "-s",
        "--sheet",
        action="append",
        default=None,
        help="只处理指定工作表，可重复或逗号分隔；默认全部",
    )
    parser.add_argument(
        "--header-row",
        type=int,
        default=None,
        help="手动指定标题行（1 起）；默认按内容自动识别",
    )
    parser.add_argument(
        "--overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目标文件已存在时是否覆盖",
    )
    return parser


def _print_sheet_reports(reports: Sequence[SheetReport]) -> None:
    for report in reports:
        if report.warning:
            print(
                f"{report.name}: 拆分合并区域 {report.merged_ranges} 个；"
                f"{report.warning}"
            )
            continue
        print(
            f"{report.name}: 拆分合并区域 {report.merged_ranges} 个，"
            f"标题行 {report.header_row}，删除上方 {report.deleted_rows} 行"
        )


def main(argv: Optional[List[str]] = None) -> int:
    force_utf8_stdio()
    args = build_parser().parse_args(argv)
    sheets = parse_sheet_names(args.sheet)
    try:
        if args.excel.is_dir():
            if args.output is not None:
                raise ExcelCleanError("目录输入请使用 --output-dir 指定输出根目录")
            results = clean_directory(
                args.excel,
                args.output_dir,
                recursive=args.recursive,
                sheets=sheets,
                header_row=args.header_row,
                overwrite=args.overwrite,
            )
            failed = 0
            for index, result in enumerate(results, start=1):
                print(f"[{index}/{len(results)}] {result.source}")
                if result.error:
                    failed += 1
                    print(f"  [failed] {result.error}")
                    continue
                _print_sheet_reports(result.reports)
                print(f"  输出: {result.output}")
            print(f"批量完成：成功 {len(results) - failed}，失败 {failed}")
            return 0 if failed == 0 else 1

        if args.output_dir is not None or args.recursive:
            raise ExcelCleanError("--output-dir / --recursive 只能用于目录输入")
        reports = clean_workbook(
            args.excel,
            args.output,
            sheets=sheets,
            header_row=args.header_row,
            overwrite=args.overwrite,
        )
    except (Doc2LLMError, OSError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2

    _print_sheet_reports(reports)
    target = args.output or default_output_path(args.excel)
    print(f"输出: {target}")
    print(f"共处理 {len(reports)} 个工作表")
    return 0


if __name__ == "__main__":
    sys.exit(main())