from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Tuple

from doc2llm.tables.parser import TableCell, TableNode

MAX_COLUMNS = 63
MAX_ROWS = 1000


@dataclass(frozen=True)
class PlacedCell:
    row: int
    col: int
    rowspan: int
    colspan: int
    cell: TableCell


@dataclass
class GridLayout:
    cells: List[PlacedCell] = field(default_factory=list)
    n_rows: int = 0
    n_cols: int = 0
    warnings: List[Tuple[str, str]] = field(default_factory=list)


def layout_grid(table: TableNode) -> GridLayout:
    occupancy: Dict[Tuple[int, int], Tuple[int, int]] = {}
    placements: List[PlacedCell] = []
    warnings: List[Tuple[str, str]] = []
    seen_warnings: set = set()

    def warn(code: str, message: str) -> None:
        note = (code, message)
        if note in seen_warnings:
            return
        seen_warnings.add(note)
        warnings.append(note)

    for row_index, row in enumerate(table.rows):
        if row_index >= MAX_ROWS:
            warn("TABLE_ROWS_TRUNCATED", f"表格行数超过 {MAX_ROWS}，其余行已忽略")
            break
        column = 0
        for cell in row.cells:
            while (row_index, column) in occupancy:
                column += 1
            if column >= MAX_COLUMNS:
                warn(
                    "TABLE_COLUMNS_TRUNCATED",
                    f"表格列数超过 {MAX_COLUMNS}，超出的单元格已忽略",
                )
                continue

            rowspan = max(1, cell.rowspan)
            colspan = max(1, cell.colspan)
            if column + colspan > MAX_COLUMNS:
                colspan = MAX_COLUMNS - column
                warn(
                    "TABLE_COLUMNS_TRUNCATED",
                    f"colspan 越界，已截断为 {colspan}",
                )
            if row_index + rowspan > MAX_ROWS:
                rowspan = max(1, MAX_ROWS - row_index)
                warn("TABLE_ROWS_TRUNCATED", f"rowspan 越界，已截断为 {rowspan}")

            while rowspan > 1 and any(
                (row_index + dr, column + dc) in occupancy
                for dr in range(1, rowspan)
                for dc in range(colspan)
            ):
                rowspan -= 1
                warn("TABLE_SPAN_CONFLICT", "rowspan 与其他单元格重叠，已截断")

            for dr in range(rowspan):
                for dc in range(colspan):
                    occupancy[(row_index + dr, column + dc)] = (
                        row_index,
                        column,
                    )
            placements.append(
                PlacedCell(
                    row=row_index,
                    col=column,
                    rowspan=rowspan,
                    colspan=colspan,
                    cell=cell,
                )
            )
            column += colspan

    if not occupancy:
        return GridLayout(cells=[], n_rows=0, n_cols=0, warnings=warnings)

    n_rows = max(row for row, _ in occupancy) + 1
    n_cols = max(column for _, column in occupancy) + 1
    return GridLayout(
        cells=placements, n_rows=n_rows, n_cols=n_cols, warnings=warnings
    )