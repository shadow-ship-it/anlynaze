from __future__ import annotations

from typing import Any, Collection, Dict

from ..models import CheckReport, PassResult, QualityGateResult
from ..report import problem_stats

_TABLE_CATEGORIES = frozenset(
    {"nested_table", "cross_page_table", "table_exists"}
)


def _problem_occurrences(report: CheckReport) -> Dict[str, int]:
    raw = problem_stats(report).get("occurrences") or {}
    return {str(key): int(value) for key, value in raw.items()}


def regression_gate(
    before: CheckReport,
    after: CheckReport,
    *,
    allowed_categories: Collection[str] = (),
    require_decrease_categories: Collection[str] = (),
) -> QualityGateResult:
    before_counts = _problem_occurrences(before)
    after_counts = _problem_occurrences(after)
    allowed = set(allowed_categories)
    reasons = []
    for category in sorted(set(before_counts) | set(after_counts)):
        if category in allowed:
            continue
        before_count = before_counts.get(category, 0)
        after_count = after_counts.get(category, 0)
        if after_count > before_count:
            reasons.append(
                f"复查新增问题类别 {category}（{before_count} -> {after_count}）"
            )
    decrease_categories = sorted(set(require_decrease_categories))
    if decrease_categories:
        before_total = sum(
            before_counts.get(category, 0)
            for category in decrease_categories
        )
        after_total = sum(
            after_counts.get(category, 0)
            for category in decrease_categories
        )
        if before_total > 0 and after_total >= before_total:
            reasons.append(
                "目标问题未减少"
                f"（{'+'.join(decrease_categories)}: "
                f"{before_total} -> {after_total}）"
            )
    return QualityGateResult(accepted=not reasons, reasons=reasons)


def table_quality_gate(
    before: CheckReport,
    after: CheckReport,
    result: PassResult,
    config: Any = None,
) -> QualityGateResult:
    reasons = []
    extra = result.extra if isinstance(result.extra, dict) else {}
    for violation in extra.get("table_structure_veto") or []:
        reasons.append(str(violation))
    for record in extra.get("tbl_header_tables") or []:
        if not isinstance(record, dict):
            continue
        added = record.get("added_rows") or []
        if any(int(index) != 0 for index in added):
            reasons.append(
                f"表头规整超出首行范围（added_rows={list(added)}）"
            )
    consumed_categories = {
        str(item.get("category") or "")
        for item in result.issues_consumed
        if isinstance(item, dict)
    }
    allowed = (
        {"heading_as_body"}
        if bool(getattr(config, "enable_headings", False))
        else set()
    )
    gate = regression_gate(
        before,
        after,
        allowed_categories=allowed,
        require_decrease_categories=consumed_categories & _TABLE_CATEGORIES,
    )
    if reasons:
        return QualityGateResult(
            accepted=False, reasons=reasons + list(gate.reasons)
        )
    return gate


def image_quality_gate(
    before: CheckReport,
    after: CheckReport,
    config: Any,
) -> QualityGateResult:
    allowed = (
        {"heading_as_body"}
        if bool(getattr(config, "enable_headings", False))
        else set()
    )
    return regression_gate(before, after, allowed_categories=allowed)
