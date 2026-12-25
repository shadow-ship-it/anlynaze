from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional

from .models import CheckReport


def problem_stats(report: Optional[CheckReport]) -> Dict[str, Any]:
    occurrences: Counter = Counter()
    if report is not None:
        for issue in report.issues:
            if issue.is_problem():
                occurrences[issue.category] += 1
    documents = {category: 1 for category in occurrences}
    return {
        "documents": dict(sorted(documents.items())),
        "occurrences": dict(sorted(occurrences.items())),
    }


def _problem_comparison(
    before: Dict[str, Any], after: Dict[str, Any]
) -> Dict[str, Any]:
    before_occ = before.get("occurrences", {})
    after_occ = after.get("occurrences", {})
    categories = sorted(set(before_occ) | set(after_occ))
    result: Dict[str, Any] = {}
    for category in categories:
        b_occ = int(before_occ.get(category, 0))
        a_occ = int(after_occ.get(category, 0))
        result[category] = {
            "before_documents": int(
                before.get("documents", {}).get(category, 0)
            ),
            "after_documents": int(
                after.get("documents", {}).get(category, 0)
            ),
            "before_occurrences": b_occ,
            "after_occurrences": a_occ,
            "fixed_occurrences": max(0, b_occ - a_occ),
            "new_occurrences": max(0, a_occ - b_occ),
        }
    return result


def _image_disposition(manifest_data: Dict[str, Any]) -> Dict[str, Any]:
    records: List[Dict[str, Any]] = []
    found = False
    for outcome in manifest_data.get("pass_outcomes") or []:
        if outcome.get("pass") != "image":
            continue
        result = outcome.get("result") or {}
        extra = result.get("extra") or {}
        raw_items = extra.get("images")
        if isinstance(raw_items, list):
            found = True
            records = [dict(item) for item in raw_items if isinstance(item, dict)]
    processed = sum(
        1 for item in records if item.get("disposition") == "processed"
    )
    already_processed = sum(
        1
        for item in records
        if item.get("disposition") == "already_processed"
    )
    unprocessed = sum(
        1 for item in records if item.get("disposition") == "unprocessed"
    )
    return {
        "found": found,
        "total": len(records),
        "processed": processed,
        "already_processed": already_processed,
        "unprocessed": unprocessed,
        "items": records,
    }


def _heading_disposition(manifest_data: Dict[str, Any]) -> Dict[str, Any]:
    records: List[Dict[str, Any]] = []
    found = False
    for outcome in manifest_data.get("pass_outcomes") or []:
        if outcome.get("pass") != "heading":
            continue
        result = outcome.get("result") or {}
        extra = result.get("extra") or {}
        raw_items = extra.get("headings")
        if isinstance(raw_items, list):
            found = True
            records = [dict(item) for item in raw_items if isinstance(item, dict)]
    processed = sum(
        1 for item in records if item.get("disposition") == "processed"
    )
    unprocessed = sum(
        1 for item in records if item.get("disposition") == "unprocessed"
    )
    return {
        "found": found,
        "total": len(records),
        "processed": processed,
        "unprocessed": unprocessed,
        "items": records,
    }


def _table_disposition(manifest_data: Dict[str, Any]) -> Dict[str, Any]:
    records: List[Dict[str, Any]] = []
    found = False
    merged_pairs = 0
    merge_executed = False
    recheck_passed = False
    recheck_status = ""
    for outcome in manifest_data.get("pass_outcomes") or []:
        if outcome.get("pass") != "table":
            continue
        found = True
        result = outcome.get("result") or {}
        extra = result.get("extra") or {}
        table_pass = extra.get("table_pass") or {}
        pairs = int(table_pass.get("merged_pairs") or 0)
        merged_pairs += pairs
        mutations = result.get("mutations") or []
        merge_mutations = [
            item
            for item in mutations
            if isinstance(item, dict) and item.get("action") == "merge_table"
        ]
        merge_executed = (
            merge_executed
            or bool(table_pass.get("merge_executed"))
            or pairs > 0
            or bool(merge_mutations)
        )
        status = str(outcome.get("status") or "")
        recheck_status = status
        if status == "accepted":
            recheck_passed = True
        records.append(
            {
                "version": outcome.get("version_id", ""),
                "status": status,
                "reason": outcome.get("reason", ""),
                "merge_executed": bool(
                    table_pass.get("merge_executed")
                    or pairs > 0
                    or merge_mutations
                ),
                "merged_pairs": pairs,
                "recheck_passed": status == "accepted",
                "recheck_status": status,
            }
        )
    return {
        "found": found,
        "merge_executed": merge_executed,
        "merged_pairs": merged_pairs,
        "recheck_passed": recheck_passed,
        "recheck_status": recheck_status,
        "items": records,
    }


def build_report(
    *,
    source: Path,
    initial_report: Optional[CheckReport],
    final_report: Optional[CheckReport],
    manifest_data: Dict[str, Any],
    generated_at: str,
) -> Dict[str, Any]:
    before = problem_stats(initial_report)
    after = problem_stats(final_report)
    image_disposition = _image_disposition(manifest_data)
    heading_disposition = _heading_disposition(manifest_data)
    table_disposition = _table_disposition(manifest_data)
    passes_summary: List[Dict[str, Any]] = []
    for outcome in manifest_data.get("pass_outcomes") or []:
        result = outcome.get("result") or {}
        model_calls = result.get("model_calls") or {}
        passes_summary.append(
            {
                "pass": outcome.get("pass", ""),
                "version": outcome.get("version_id", ""),
                "parent_version": outcome.get("parent_version", ""),
                "status": outcome.get("status", ""),
                "reason": outcome.get("reason", ""),
                "mutations": len(result.get("mutations") or []),
                "skipped_items": len(result.get("skipped") or []),
                "unresolved_items": len(result.get("unresolved") or []),
                "model_calls": int(model_calls.get("calls", 0) or 0),
            }
        )
    skipped = list(manifest_data.get("skipped_reasons") or [])
    report: Dict[str, Any] = {
        "tool": "file_parser",
        "generated_at": generated_at,
        "source": str(Path(source)),
        "final_version": manifest_data.get("final_version", ""),
        "final_docx": manifest_data.get("final_docx", ""),
        "versions": [
            item.get("version_id", "")
            for item in (manifest_data.get("versions") or [])
        ],
        "problem_stats": {
            "before": before,
            "after": after,
            "comparison": _problem_comparison(before, after),
        },
        "passes": passes_summary,
        "image_disposition": image_disposition,
        "heading_disposition": heading_disposition,
        "table_disposition": table_disposition,
        "skipped": skipped,
        "skipped_reasons": [item.get("reason", "") for item in skipped],
    }
    baseline = manifest_data.get("baseline")
    if isinstance(baseline, dict):
        report["baseline"] = {
            key: baseline.get(key)
            for key in (
                "baseline_version",
                "pdf_baseline",
                "doc_route",
                "code_pages",
                "model_pages",
                "gate_fail_counts",
                "force_heading_pages",
                "routing_path",
                "facts_path",
                "document_path",
                "provenance_path",
                "block_counts",
                "block_sources",
                "page_block_counts",
                "deduped_header_footer",
                "warnings",
                "table_format",
                "image_dpi",
                "facts_version",
                "b_route_counts",
                "b_reason_counts",
                "mineru",
            )
            if key in baseline
        }
    return report
