from __future__ import annotations

import copy
from typing import Any, Dict, List, Optional

from ..models import (
    CheckReport,
    Issue,
    IssueSet,
    PassResult,
    QualityGateResult,
    SkippedItem,
)
from ..ooxml import OoxmlPackage
from ..passes import BasePass, PassContext
from .bookmarks import bookmark_state
from .html_images import HtmlImageResolver
from .quality import table_quality_gate
from .table_formats import TableRunState, table_format_strategy
from .table_relations import (
    _TableWork,
    _html_text_markers,
    _table_id_index,
    _top_level_tables,
)
from .table_targets import (
    _AlreadyProcessed,
    _TargetError,
    _resolve_table_target,
)

_TABLE_CATEGORIES = ("nested_table", "cross_page_table", "table_exists")


class TablePass(BasePass):
    """v1 表格趟：纯 Python，0 模型调用。"""

    name = "table"
    version_id = "v1"

    def enabled(self, issues: IssueSet, config: Any) -> bool:
        if not bool(getattr(config, "enable_tables", False)):
            return False
        return any(
            item.is_problem() and item.category in _TABLE_CATEGORIES
            for item in issues
        )

    def run(self, ctx: PassContext) -> PassResult:
        result = PassResult()
        config = ctx.config
        nested_issues = [
            item for item in ctx.issues
            if item.is_problem() and item.category == "nested_table"
        ]
        cross_issues = [
            item for item in ctx.issues
            if item.is_problem() and item.category == "cross_page_table"
        ]
        exists_issues = [
            item for item in ctx.issues
            if item.is_problem() and item.category == "table_exists"
        ]
        if not nested_issues and not cross_issues and not exists_issues:
            return result

        if not bool(getattr(config, "enable_tables", False)):
            for issue in nested_issues + cross_issues + exists_issues:
                result.skipped.append(
                    SkippedItem(
                        reason="表格处理总开关未启用（enable_tables=false）",
                        category=issue.category,
                        location=issue.location,
                    )
                )
            return result

        table_format = str(getattr(config, "table_format", "native") or "native")

        def partition(issues: List[Issue], flag: str, reason: str) -> List[Issue]:
            if bool(getattr(config, flag, True)):
                return list(issues)
            for issue in issues:
                result.skipped.append(SkippedItem(
                    reason=reason, category=issue.category, location=issue.location,
                    detail={"locator": copy.deepcopy(issue.locator or {})},
                ))
            return []

        active_nested = partition(
            nested_issues, "process_nested_tables",
            "嵌套表格处理已关闭（process_nested_tables=false）")
        active_cross = partition(
            cross_issues, "process_cross_page_tables",
            "跨页表格处理已关闭（process_cross_page_tables=false）")
        active_exists = list(exists_issues)
        if active_exists and table_format != "html_text":
            reason = (
                "存在表格仅在 table_format=html_text 时处理"
                f"（当前 {table_format}）"
            )
            for issue in active_exists:
                result.skipped.append(SkippedItem(
                    reason=reason, category=issue.category,
                    location=issue.location,
                    detail={
                        "locator": copy.deepcopy(issue.locator or {}),
                        "table_format": table_format,
                    },
                ))
            active_exists = []
        if not active_nested and not active_cross and not active_exists:
            return result

        package = OoxmlPackage(
            ctx.input_docx,
            allow_signed=bool(getattr(config, "allow_signed_docx", False)),
        )
        root = package.parse_part("word/document.xml")
        top_tables = _top_level_tables(root)
        inventory = list(ctx.elements or [])
        table_ids = _table_id_index(inventory)
        markers = _html_text_markers(root)
        max_bookmark_id, bookmark_names = bookmark_state(root)
        next_bookmark_id = max_bookmark_id + 1
        image_resolver: Optional[HtmlImageResolver] = None
        if table_format == "html_text":
            image_resolver = HtmlImageResolver(
                package,
                layout=ctx.layout,
                work_dir=ctx.work_dir,
                mode=str(
                    getattr(config, "html_image_mode", "placeholder")
                    or "placeholder"
                ),
                max_bytes=getattr(config, "base64_max_bytes", 102400),
            )

        works: Dict[int, _TableWork] = {}
        work_order: List[int] = []
        by_element_id = {
            record.element_id: record
            for record in inventory
            if record.element_id
        }
        digest_cache: Dict[int, str] = {}
        for issue in active_nested + active_cross + active_exists:
            try:
                top_index = _resolve_table_target(
                    issue,
                    top_tables,
                    inventory,
                    category=issue.category,
                    markers=markers,
                    by_element_id=by_element_id,
                    digest_cache=digest_cache,
                )
            except _AlreadyProcessed as exc:
                result.skipped.append(SkippedItem(
                    reason=(
                        "目标表格已按 html_text 序列化，无需重复处理"
                        f"（表格 {exc.table_index + 1}）"
                    ),
                    category=issue.category, location=issue.location,
                    detail={"table_index": exc.table_index, "format": "html_text"},
                ))
                continue
            except _TargetError as exc:
                result.unresolved.append(SkippedItem(
                    reason=f"无法定位表格: {exc}",
                    category=issue.category, location=issue.location,
                    detail={"locator": copy.deepcopy(issue.locator or {})},
                ))
                continue
            work = works.get(top_index)
            if work is None:
                work = _TableWork(
                    top_index=top_index, table=top_tables[top_index]
                )
                works[top_index] = work
                work_order.append(top_index)
            if issue.category == "nested_table":
                work.nested_issues.append(issue)
            elif issue.category == "cross_page_table":
                work.cross_issues.append(issue)
            else:
                work.exists_issues.append(issue)

        state = TableRunState(
            result=result,
            table_ids=table_ids,
            top_table_count=len(top_tables),
            markers=markers,
            bookmark_names=bookmark_names,
            next_bookmark_id=next_bookmark_id,
            image_resolver=image_resolver,
        )
        strategy = table_format_strategy(table_format)
        for top_index in work_order:
            strategy.process(state, works[top_index], top_index)

        result.issues_consumed = state.consumed
        if image_resolver is not None:
            image_resolver.finalize()
            if image_resolver.records:
                result.extra["html_images"] = copy.deepcopy(image_resolver.records)
        for key, value in (
            ("table_relations", state.relations),
            ("tbl_header_tables", state.header_records),
            ("normalized_tables", state.normalized_records),
            ("html_text_tables", state.html_text_records),
        ):
            if value:
                result.extra[key] = value
        if state.structure_vetoes:
            result.extra["table_structure_veto"] = list(state.structure_vetoes)

        if result.changed:
            package.set_xml_part("word/document.xml", root)
            package.save(ctx.output_docx)
        return result

    def quality_gate(
        self,
        before: CheckReport,
        after: CheckReport,
        result: PassResult,
        config: Any,
        baseline: Optional[CheckReport] = None,
    ) -> QualityGateResult:
        return table_quality_gate(before, after, result, config)
