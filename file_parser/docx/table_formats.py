from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Set, Tuple

from ..models import Mutation, PassResult, SkippedItem
from ..xmlutil import w
from .html_images import HtmlImageResolver
from .table_html import table_html_stats, table_to_html
from .table_relations import (
    _ExtractedTable,
    _TableWork,
    _assemble_relations,
    _collect_html_relations,
    _extract_nested_tables,
    _iter_nested_tables,
    _lookup_table_id,
    _make_html_paragraph,
    _original_table_index,
    _table_rows,
)
from .table_structure import (
    _apply_tbl_header,
    _normalize_table_structure,
    _normalize_table_tree,
)


@dataclass
class TableRunState:
    """表格趟跨策略共享的运行状态。"""

    result: PassResult
    table_ids: Dict[Tuple[Any, ...], str]
    top_table_count: int
    markers: Set[int]
    bookmark_names: Set[str]
    next_bookmark_id: int
    image_resolver: Optional[HtmlImageResolver]
    relations: List[Dict[str, Any]] = field(default_factory=list)
    header_records: List[Dict[str, Any]] = field(default_factory=list)
    normalized_records: List[Dict[str, Any]] = field(default_factory=list)
    html_text_records: List[Dict[str, Any]] = field(default_factory=list)
    consumed: List[Dict[str, Any]] = field(default_factory=list)
    structure_vetoes: List[str] = field(default_factory=list)


class TableFormatStrategy:
    """表格输出格式策略基类。"""

    def process(
        self, state: TableRunState, work: _TableWork, top_index: int
    ) -> None:
        raise NotImplementedError


class NativeTableStrategy(TableFormatStrategy):
    """native 策略：提取嵌套表、规整结构并设置跨页表重复标题行。"""

    def process(
        self, state: TableRunState, work: _TableWork, top_index: int
    ) -> None:
        result = state.result
        table_ids = state.table_ids
        top_no = top_index + 1
        table_label = f"表格 {top_no}"
        extracted: List[_ExtractedTable] = []

        if work.nested_issues:
            has_nested = next(_iter_nested_tables(work.table), None) is not None
            if not has_nested:
                _skip_missing_nested(state, work, top_index, table_label)
            else:
                items, extracted = _extract_nested_tables(
                    work.table, top_index=top_index, top_no=top_no,
                    table_ids=table_ids)
                if items:
                    parent = work.table.getparent()
                    if parent is not None:
                        position = parent.index(work.table) + 1
                        for item in items:
                            parent.insert(position, item)
                            position += 1
                    result.changed = True
                    state.relations.extend(
                        _assemble_relations(extracted, table_ids, top_index))
                    for rel in extracted:
                        cell_path = [list(step) for step in rel.cell_path]
                        nested_path = list(rel.nested_path)
                        result.mutations.append(Mutation(
                            element_id=rel.child_table_id,
                            action="extract_nested_table",
                            location=rel.label, category="nested_table",
                            before={
                                "cell_path": cell_path,
                                "nested_table_path": nested_path,
                            },
                            after={"path_label": rel.label},
                            provenance={
                                "top_table_index": top_index,
                                "parent_table_id": rel.parent_table_id,
                                "parent_locator": copy.deepcopy(rel.parent_locator),
                                "cell_path": cell_path,
                                "nested_table_path": nested_path,
                                "depth": rel.depth,
                                "path_label": rel.label,
                            },
                        ))
                for issue in work.nested_issues:
                    state.consumed.append(copy.deepcopy(issue.to_dict()))

        if work.nested_issues or work.cross_issues:
            top_id = _lookup_table_id(table_ids, top_index, [], [])
            norm_changes = _normalize_table_structure(
                work.table, vetoes=state.structure_vetoes
            )
            if norm_changes:
                result.changed = True
                state.normalized_records.append({
                    "element_id": top_id, "table_index": top_index,
                    "cell_path": [], "nested_table_path": [],
                    "changes": list(norm_changes),
                })
                result.mutations.append(Mutation(
                    element_id=top_id,
                    action="normalize_table_structure",
                    location=table_label,
                    category=(
                        "nested_table" if work.nested_issues
                        else "cross_page_table"
                    ),
                    after={"changes": list(norm_changes)},
                    provenance={
                        "table_index": top_index,
                        "cell_path": [], "nested_table_path": [],
                    },
                ))
            for rel in extracted:
                changes = _normalize_table_structure(
                    rel.element, vetoes=state.structure_vetoes
                )
                if not changes:
                    continue
                result.changed = True
                cell_path = [list(step) for step in rel.cell_path]
                nested_path = list(rel.nested_path)
                state.normalized_records.append({
                    "element_id": rel.child_table_id,
                    "table_index": top_index,
                    "cell_path": cell_path,
                    "nested_table_path": nested_path,
                    "changes": list(changes),
                })
                result.mutations.append(Mutation(
                    element_id=rel.child_table_id,
                    action="normalize_table_structure",
                    location=rel.label, category="nested_table",
                    after={"changes": list(changes)},
                    provenance={
                        "table_index": top_index,
                        "parent_table_id": rel.parent_table_id,
                        "cell_path": cell_path,
                        "nested_table_path": nested_path,
                    },
                ))

        for issue in work.cross_issues:
            header_rows, added = _apply_tbl_header(work.table)
            top_id = _lookup_table_id(table_ids, top_index, [], [])
            if added:
                result.changed = True
                state.header_records.append({
                    "element_id": top_id, "table_index": top_index,
                    "header_rows": list(header_rows),
                    "added_rows": list(added),
                })
                result.mutations.append(Mutation(
                    element_id=top_id, action="set_tbl_header",
                    location=issue.location or table_label,
                    category="cross_page_table",
                    before={"added_rows": list(added)},
                    after={"header_rows": list(header_rows)},
                    provenance={
                        "table_index": top_index,
                        "added_rows": list(added),
                        "header_rows": list(header_rows),
                        "rows_total": len(_table_rows(work.table)),
                    },
                ))
            state.consumed.append(copy.deepcopy(issue.to_dict()))


class HtmlTextTableStrategy(TableFormatStrategy):
    """html_text 策略：将目标表格替换为带书签的 HTML 文本段落。"""

    def process(
        self, state: TableRunState, work: _TableWork, top_index: int
    ) -> None:
        result = state.result
        top_no = top_index + 1
        table_label = f"表格 {top_no}"
        nested_tables = list(_iter_nested_tables(work.table))
        if work.nested_issues and not nested_tables:
            _skip_missing_nested(state, work, top_index, table_label)
        active_nested_issues = (
            list(work.nested_issues)
            if work.nested_issues and nested_tables
            else []
        )
        exists_issues = list(work.exists_issues)
        if not work.cross_issues and not active_nested_issues and not exists_issues:
            return
        categories = [
            name for name, active in (
                ("nested_table", bool(active_nested_issues)),
                ("cross_page_table", bool(work.cross_issues)),
                ("table_exists", bool(exists_issues)),
            ) if active
        ]
        image_resolver = state.image_resolver
        norm_records = _normalize_table_tree(
            work.table, top_index=top_index, table_ids=state.table_ids,
            vetoes=state.structure_vetoes,
        )
        state.normalized_records.extend(norm_records)
        image_start = (
            len(image_resolver.records) if image_resolver is not None else 0
        )
        html_text = table_to_html(
            work.table,
            image_renderer=(
                image_resolver.render_element
                if image_resolver is not None else None
            ),
        )
        table_images = (
            copy.deepcopy(image_resolver.records[image_start:])
            if image_resolver is not None else []
        )
        rows, columns = table_html_stats(work.table)
        nested_count = max(0, sum(1 for _ in work.table.iter(w("tbl"))) - 1)
        if nested_tables:
            state.relations.extend(_collect_html_relations(
                work.table, top_index=top_index, top_no=top_no,
                table_ids=state.table_ids))
        top_id = _lookup_table_id(state.table_ids, top_index, [], [])
        original_index = _original_table_index(
            top_index, state.markers, state.top_table_count)
        base_name = f"_DxsTblHtml{original_index}"
        bookmark_name = base_name
        suffix = 2
        while bookmark_name in state.bookmark_names:
            bookmark_name = f"{base_name}_{suffix}"
            suffix += 1
        state.bookmark_names.add(bookmark_name)
        bookmark_id = state.next_bookmark_id
        state.next_bookmark_id += 1
        paragraph = _make_html_paragraph(
            html_text, bookmark_id=bookmark_id, bookmark_name=bookmark_name)
        parent = work.table.getparent()
        if parent is None:
            result.unresolved.append(SkippedItem(
                reason="目标表格缺少父节点，无法替换为 HTML 文本",
                category=(
                    "nested_table" if active_nested_issues
                    else "cross_page_table" if work.cross_issues
                    else "table_exists"
                ),
                location=table_label, detail={"table_index": top_index},
            ))
            return
        position = parent.index(work.table)
        parent.remove(work.table)
        parent.insert(position, paragraph)
        result.changed = True
        for issue in [*active_nested_issues, *work.cross_issues, *exists_issues]:
            state.consumed.append(copy.deepcopy(issue.to_dict()))
        record = {
            "element_id": top_id,
            "table_index": top_index,
            "original_table_index": original_index,
            "bookmark": bookmark_name,
            "rows": rows,
            "columns": columns,
            "nested_tables": nested_count,
            "html_length": len(html_text),
            "categories": list(categories),
            "image_count": len(table_images),
            "images": copy.deepcopy(table_images),
        }
        state.html_text_records.append(record)
        result.mutations.append(Mutation(
            element_id=top_id, action="serialize_table_html_text",
            location=table_label, category=categories[0],
            before={
                "table_index": top_index,
                "original_table_index": original_index,
                "categories": list(categories),
            },
            after={
                "format": "html_text", "bookmark": bookmark_name,
                "html_length": len(html_text), "rows": rows,
                "columns": columns, "nested_tables": nested_count,
                "image_count": len(table_images),
            },
            provenance={
                "table_index": top_index,
                "original_table_index": original_index,
                "categories": list(categories), "bookmark": bookmark_name,
                "normalized_changes": copy.deepcopy(norm_records),
                "images": copy.deepcopy(table_images),
            },
        ))


def _skip_missing_nested(
    state: TableRunState, work: _TableWork, top_index: int, table_label: str
) -> None:
    for issue in work.nested_issues:
        state.result.skipped.append(SkippedItem(
            reason=f"目标{table_label}中未找到嵌套表格，无需处理",
            category="nested_table", location=issue.location,
            detail={"table_index": top_index}))


_FORMAT_STRATEGIES = {
    "native": NativeTableStrategy,
    "html_text": HtmlTextTableStrategy,
}


def table_format_strategy(name: str) -> TableFormatStrategy:
    return _FORMAT_STRATEGIES.get(name, NativeTableStrategy)()
