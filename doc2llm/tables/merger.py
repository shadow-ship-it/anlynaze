from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Sequence

from lxml import etree, html as lxml_html

from doc2llm.schema import Block, TableBlock, Warning
from doc2llm.tables.grid import layout_grid
from doc2llm.tables.parser import (
    TableParseError,
    direct_cells,
    parse_table_dom,
    top_rows,
)

_NORMALIZE_RE = re.compile(r"[\s\W_]+", re.UNICODE)
_HEADER_MATCH = 0.6
_INFERRED_HEADER_MATCH = 0.85


@dataclass
class _TableProfile:
    html: str
    root: Optional[object]
    rows: List
    n_cols: int
    header_text: str
    first_row_header: bool = False


def merge_cross_page_tables(
    blocks: Sequence[Block], warnings: Optional[List[Warning]] = None
) -> List[Block]:
    warnings = warnings if warnings is not None else []
    merged: List[Block] = []
    profiles: Dict[int, _TableProfile] = {}
    open_table: Optional[TableBlock] = None
    last_table: Optional[TableBlock] = None
    last_page: Optional[int] = None

    for block in blocks:
        if not isinstance(block, TableBlock):
            if open_table is not None:
                merged.append(open_table)
                open_table = None
            merged.append(block)
            last_table = None
            last_page = None
            continue

        page = _page_of(block)

        if open_table is not None:
            if _signature_match(open_table, block, profiles):
                merged_table = _merge_tables(open_table, block, warnings, profiles)
                if merged_table is not None:
                    if not block.continued_from_previous:
                        warnings.append(
                            Warning(
                                page=page,
                                code="TABLE_MERGE_INFERRED",
                                message=(
                                    f"表格 {block.table_id or '(无 id)'} 未标记续接，"
                                    "但表头与列数匹配，已按跨页表合并"
                                ),
                            )
                        )
                    open_table = merged_table
                    if open_table.continues_following_page:
                        last_table = None
                        last_page = None
                    else:
                        merged.append(open_table)
                        last_table = open_table
                        last_page = page
                        open_table = None
                    continue
                warnings.append(
                    Warning(
                        page=page,
                        code="TABLE_MERGE_PARSE_FAILED",
                        message="跨页表合并时 HTML 解析失败，已保留为独立表格",
                    )
                )
            elif block.continued_from_previous:
                warnings.append(
                    Warning(
                        page=page,
                        code="TABLE_MERGE_UNCERTAIN",
                        message="续接表的列数或表头与上一页不匹配，已拆分为两张表",
                    )
                )
            merged.append(open_table)
            last_table = open_table
            last_page = _page_of(open_table)
            open_table = None
            if block.continues_following_page:
                open_table = block
                last_table = None
                last_page = None
            else:
                merged.append(block)
                last_table = block
                last_page = page
            continue

        boundary_attempted = False
        if (
            last_table is not None
            and last_page is not None
            and page is not None
            and page == last_page + 1
            and merged
            and merged[-1] is last_table
        ):
            boundary_attempted = True
            if _boundary_match(last_table, block, profiles):
                merged.pop()
                merged_table = _merge_tables(last_table, block, warnings, profiles)
                if merged_table is not None:
                    if not block.continued_from_previous:
                        warnings.append(
                            Warning(
                                page=page,
                                code="TABLE_MERGE_INFERRED",
                                message=(
                                    f"表格 {block.table_id or '(无 id)'} 位于页首且与"
                                    "上一页末表列数一致，已按跨页表合并"
                                ),
                            )
                        )
                    if merged_table.continues_following_page:
                        open_table = merged_table
                        last_table = None
                        last_page = None
                    else:
                        merged.append(merged_table)
                        last_table = merged_table
                        last_page = page
                    continue
                merged.append(last_table)
                warnings.append(
                    Warning(
                        page=page,
                        code="TABLE_MERGE_PARSE_FAILED",
                        message="跨页表合并时 HTML 解析失败，已保留为独立表格",
                    )
                )

        if block.continued_from_previous:
            warnings.append(
                Warning(
                    page=page,
                    code=(
                        "TABLE_MERGE_UNCERTAIN"
                        if boundary_attempted
                        else "TABLE_MERGE_ORPHAN"
                    ),
                    message=(
                        "续接表与上一页末表的列数或表头不匹配，已拆分为两张表"
                        if boundary_attempted
                        else "续接表没有可合并的上一页表格，已按独立表格保留"
                    ),
                )
            )

        if block.continues_following_page:
            open_table = block
            last_table = None
            last_page = None
        else:
            merged.append(block)
            last_table = block
            last_page = page

    if open_table is not None:
        merged.append(open_table)
    return merged


def _page_of(block: TableBlock) -> Optional[int]:
    return block.source.page if block.source else None


def _profile(
    block: TableBlock, cache: Dict[int, _TableProfile]
) -> _TableProfile:
    key = id(block)
    cached = cache.get(key)
    if cached is not None and cached.html is block.html:
        return cached

    root = None
    rows: List = []
    n_cols = 0
    header_text = ""
    first_row_header = False
    try:
        # Parse once: the sanitized DOM also serves the merge itself.
        root, node = parse_table_dom(block.html, header_rows=block.header_rows)
        rows = top_rows(root)
        count = max(1, block.header_rows) if rows else 0
        header_text = _normalize(
            " ".join(_row_text(row) for row in rows[:count])
        )
        n_cols = layout_grid(node).n_cols
        if node.rows:
            first_row_header = any(
                cell.is_header for cell in node.rows[0].cells
            )
    except TableParseError:
        pass

    profile = _TableProfile(
        html=block.html,
        root=root,
        rows=rows,
        n_cols=n_cols,
        header_text=header_text,
        first_row_header=first_row_header,
    )
    cache[key] = profile
    return profile


def _signature_match(
    base: TableBlock,
    following: TableBlock,
    profiles: Dict[int, _TableProfile],
) -> bool:
    base_profile = _profile(base, profiles)
    following_profile = _profile(following, profiles)
    if (
        not base_profile.n_cols
        or not following_profile.n_cols
        or base_profile.n_cols != following_profile.n_cols
    ):
        return False

    base_id = (base.table_id or "").strip()
    following_id = (following.table_id or "").strip()
    if base_id and following_id and base_id == following_id:
        return True

    similarity = _header_similarity(
        base_profile.header_text, following_profile.header_text
    )
    threshold = (
        _HEADER_MATCH if following.continued_from_previous else _INFERRED_HEADER_MATCH
    )
    if similarity >= threshold:
        return True
    if base_id and following_id and base_id != following_id:
        return False
    if following.continued_from_previous:
        return not base_profile.header_text and not following_profile.header_text
    return False


def _header_similarity(left: str, right: str) -> float:
    if not left or not right:
        return 0.0
    if left == right:
        return 1.0
    return SequenceMatcher(None, left, right).ratio()


def _boundary_match(
    base: TableBlock,
    following: TableBlock,
    profiles: Dict[int, _TableProfile],
) -> bool:
    """Recognize a table split at a page boundary when the model omits flags."""
    if _signature_match(base, following, profiles):
        return True

    base_profile = _profile(base, profiles)
    following_profile = _profile(following, profiles)
    if (
        not base_profile.n_cols
        or base_profile.n_cols != following_profile.n_cols
        or following.caption
    ):
        return False
    # A repeated <th> row with different text is a new table header. Without a
    # header row, the page-top table is treated as a continuation of the
    # page-bottom table when the column count is identical.
    return not following_profile.first_row_header


def _normalize(text: str) -> str:
    return _NORMALIZE_RE.sub("", text or "").lower()


def _merge_tables(
    base: TableBlock,
    following: TableBlock,
    warnings: List[Warning],
    profiles: Dict[int, _TableProfile],
) -> Optional[TableBlock]:
    base_profile = _profile(base, profiles)
    following_profile = _profile(following, profiles)
    if base_profile.root is None or following_profile.root is None:
        return None

    base_root = base_profile.root
    following_rows = list(following_profile.rows)
    drop = _repeated_header_rows(
        base_profile.rows, base, following, following_rows
    )
    following_rows = following_rows[drop:]

    should_join = base.ended_with_partial_row
    inferred = False
    if not should_join and following_rows and _infer_partial_row(
        base_profile.rows, base, following_rows[0]
    ):
        should_join = True
        inferred = True

    if should_join and following_rows:
        if _join_partial_row(base_profile.rows, base, following_rows[0]):
            following_rows = following_rows[1:]
            if inferred:
                warnings.append(
                    Warning(
                        page=_page_of(following),
                        code="TABLE_PARTIAL_ROW_INFERRED",
                        message="跨页末行与续接页首行按列互补，已推断为断行并拼接",
                    )
                )
        else:
            warnings.append(
                Warning(
                    page=_page_of(following),
                    code="TABLE_PARTIAL_ROW_UNCERTAIN",
                    message="跨页断行无法按列拼接，已保留为独立两行",
                )
            )

    body = _ensure_body(base_root)
    for row in following_rows:
        body.append(copy.deepcopy(row))

    base.html = lxml_html.tostring(base_root, encoding="unicode")
    base.table_id = base.table_id or following.table_id
    if following.images:
        base.images = {**following.images, **base.images}
    base.continues_following_page = following.continues_following_page
    base.ended_with_partial_row = following.ended_with_partial_row
    base.repeat_header_rows = None

    # The merged table becomes the base for a possible third page. Reuse the
    # existing root/header profile instead of reparsing the new HTML.
    base_profile.html = base.html
    base_profile.rows = top_rows(base_root)
    base_profile.n_cols = following_profile.n_cols
    return base


def _cell_text(cell) -> str:
    return "".join("".join(cell.itertext()).split())


def _row_text(row) -> str:
    return "\t".join(_cell_text(cell) for cell in direct_cells(row))


def _row_similarity(left, right) -> float:
    left_text = _normalize(_row_text(left))
    right_text = _normalize(_row_text(right))
    if not left_text or not right_text:
        return 0.0
    if left_text == right_text:
        return 1.0
    return SequenceMatcher(None, left_text, right_text).ratio()


def _repeated_header_rows(
    base_rows: Sequence,
    base: TableBlock,
    following: TableBlock,
    following_rows: Sequence,
) -> int:
    candidate = (
        following.repeat_header_rows
        if following.repeat_header_rows is not None
        else following.header_rows
    )
    candidate = min(max(candidate, 0), len(following_rows))
    base_headers = list(base_rows)[: max(1, base.header_rows)]
    if not base_headers:
        return 0

    dropped = 0
    for index in range(candidate):
        # 两侧表头行数经常不一致（如 base 的 header_rows 含表题行、续表只
        # 重复列签名行），按位对齐会错配；改为与 base 表头行集合比对。
        if any(
            _row_similarity(following_rows[index], reference) >= 0.85
            for reference in base_headers
        ):
            dropped += 1
        else:
            break
    return dropped


def _append_cell_content(target, source) -> None:
    """Append ``source`` cell content to ``target`` without flattening it.

    A split row continues mid-cell, so text pieces are concatenated verbatim.
    Children (images, emphasis, paragraphs) are copied instead of replaced so
    that an image or formatting on either side of the page break survives.
    """
    if len(target):
        last = target[-1]
        last.tail = (last.tail or "") + (source.text or "")
    else:
        target.text = (target.text or "") + (source.text or "")
    for child in source:
        target.append(copy.deepcopy(child))


def _join_partial_row(base_rows: Sequence, base: TableBlock, first_row) -> bool:
    if len(base_rows) <= base.header_rows:
        return False
    target_row = base_rows[-1]
    target_cells = direct_cells(target_row)
    source_cells = direct_cells(first_row)
    if not target_cells or len(target_cells) != len(source_cells):
        return False
    if any(_span(cell) != (1, 1) for cell in target_cells + source_cells):
        return False

    for target, source in zip(target_cells, source_cells):
        _append_cell_content(target, source)
    return True


def _infer_partial_row(base_rows: Sequence, base: TableBlock, first_row) -> bool:
    """Detect a row split by a page break when the model omitted the flag.

    The two halves must be column-aligned and complementary: cells filled on
    the previous page stay empty on the next page and vice versa. The last row
    must also be sparser than the row before it, which distinguishes a
    truncated row from an ordinary row with an intentionally empty cell.
    """
    if len(base_rows) <= base.header_rows + 1:
        return False
    last_cells = direct_cells(base_rows[-1])
    first_cells = direct_cells(first_row)
    if not last_cells or len(last_cells) != len(first_cells):
        return False
    if any(_span(cell) != (1, 1) for cell in last_cells + first_cells):
        return False
    if any(str(cell.tag).lower() != "td" for cell in last_cells + first_cells):
        return False

    last_texts = [_cell_text(cell) for cell in last_cells]
    first_texts = [_cell_text(cell) for cell in first_cells]
    filled = sum(1 for text in last_texts if text)
    first_filled = sum(1 for text in first_texts if text)
    if filled == 0 or filled >= len(last_texts) or first_filled == 0:
        return False

    previous_cells = direct_cells(base_rows[-2])
    previous_filled = sum(1 for cell in previous_cells if _cell_text(cell))
    if previous_filled <= filled:
        return False

    return all(not (left and right) for left, right in zip(last_texts, first_texts))


def _span(cell) -> tuple:
    def _value(name: str) -> int:
        raw = cell.get(name)
        try:
            return max(1, int(str(raw).strip())) if raw is not None else 1
        except (TypeError, ValueError):
            return 1

    return _value("rowspan"), _value("colspan")


def _ensure_body(table):
    for child in table:
        if isinstance(child.tag, str) and child.tag.lower() == "tbody":
            return child

    body = etree.Element("tbody")
    for child in list(table):
        if isinstance(child.tag, str) and child.tag.lower() == "tr":
            body.append(child)
    tfoot = next(
        (
            child
            for child in table
            if isinstance(child.tag, str) and child.tag.lower() == "tfoot"
        ),
        None,
    )
    if tfoot is not None:
        table.insert(table.index(tfoot), body)
    else:
        table.append(body)
    return body