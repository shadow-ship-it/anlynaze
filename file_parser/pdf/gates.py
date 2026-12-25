from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from .config import PDF_BASELINE_MODES
from .facts import (
    MIN_COLUMN_GAP_RATIO,
    PageFacts,
    DocumentFacts,
)

BASELINE_VERSION = "baseline-v1"
G5_SOFT_FLAGS = (
    "COVER_PAGE",
    "TOC_PAGE",
    "HEADING_ANOMALY",
    "HEADING_CANDIDATE",
)
G1_REASONS = (
    "FULL_PAGE_IMAGE",
    "NO_TEXT_LAYER",
    "OCR_TEXT_LAYER",
    "TEXT_LAYER_GARBLED",
)


@dataclass
class GateCheck:
    gate: str
    level: str
    status: str
    reason: str = ""
    evidence: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "gate": self.gate,
            "level": self.level,
            "status": self.status,
            "reason": self.reason,
            "evidence": dict(self.evidence or {}),
        }


@dataclass
class PageGateResult:
    page: int
    route: str
    baseline_mode: str
    force_heading_pass: bool = False
    gates: List[GateCheck] = field(default_factory=list)
    soft_flags: List[str] = field(default_factory=list)
    forced: bool = False
    forced_override: bool = False
    b_route: str = ""
    b_reason: str = ""
    b_evidence: Dict[str, Any] = field(default_factory=dict)

    @property
    def hard_fail_reasons(self) -> List[str]:
        return [
            item.reason
            for item in self.gates
            if item.status == "fail"
        ]

    def to_dict(self) -> Dict[str, Any]:
        return {
            "page": self.page,
            "route": self.route,
            "baseline_mode": self.baseline_mode,
            "force_heading_pass": self.force_heading_pass,
            "gates": [item.to_dict() for item in self.gates],
            "soft_flags": list(self.soft_flags),
            "forced": self.forced,
            "forced_override": self.forced_override,
            "b_route": self.b_route,
            "b_reason": self.b_reason,
            "b_evidence": dict(self.b_evidence or {}),
        }


@dataclass
class DocumentBaselineDecision:
    doc_route: str
    baseline_version: str
    pdf_baseline: str
    code_pages: List[int]
    model_pages: List[int]
    gate_fail_counts: Dict[str, int]
    pages: List[PageGateResult]

    def page_result(self, page_no: int) -> PageGateResult:
        for item in self.pages:
            if item.page == page_no:
                return item
        raise KeyError(page_no)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "doc_route": self.doc_route,
            "baseline_version": self.baseline_version,
            "pdf_baseline": self.pdf_baseline,
            "code_pages": list(self.code_pages),
            "model_pages": list(self.model_pages),
            "gate_fail_counts": dict(sorted(self.gate_fail_counts.items())),
            "pages": [item.to_dict() for item in self.pages],
        }


def _line_centered(facts: PageFacts, bbox: Tuple[float, float, float, float]) -> bool:
    if facts.width_pt <= 0:
        return False
    left, _, right, _ = bbox
    if right - left >= facts.width_pt * 0.8:
        return False
    center = (left + right) / 2
    return abs(center - facts.width_pt / 2) <= facts.width_pt * 0.08


def _heading_candidate_info(
    facts: PageFacts,
) -> Tuple[bool, Dict[str, Any]]:
    try:
        from doc_check.headings import heading_text_cue
    except Exception:
        return False, {}
    try:
        import pymupdf

        table_regions = [
            pymupdf.Rect(item.bbox) for item in facts.tables
        ]
    except Exception:
        table_regions = []
    body_lines = []
    for line in facts.lines:
        if table_regions:
            center_x = (line.bbox[0] + line.bbox[2]) / 2
            center_y = (line.bbox[1] + line.bbox[3]) / 2
            if any(
                region.x0 <= center_x <= region.x1
                and region.y0 <= center_y <= region.y1
                for region in table_regions
            ):
                continue
        body_lines.append(line)
    if not body_lines:
        return False, {}
    sizes = [
        line.font_size for line in body_lines if line.font_size > 0
    ]
    if not sizes:
        return False, {}
    body_size = Counter(round(size, 1) for size in sizes).most_common(1)[0][0]
    candidates: List[str] = []
    for line in body_lines:
        text = " ".join(line.text.split())
        if not text:
            continue
        reasons = heading_text_cue(
            text,
            bold=line.bold,
            size=line.font_size,
            body_size=body_size,
            centered=_line_centered(facts, line.bbox),
        )
        if not reasons:
            continue
        has_style_cue = any(
            reason in ("编号样式", "常见标题词") for reason in reasons
        )
        if not has_style_cue:
            continue
        if line.bold or (
            body_size > 0 and line.font_size > body_size + 1.0
        ):
            continue
        candidates.append(text[:40])
    if not candidates:
        return False, {}
    return True, {
        "body_size": body_size,
        "lines": candidates[:5],
    }


def _evaluate_gates(
    facts: PageFacts, config: Any
) -> Tuple[List[GateCheck], List[str], List[str]]:
    checks: List[GateCheck] = []
    soft_flags: List[str] = []

    def add_hard(gate: str, reason: str, evidence: Dict[str, Any]) -> None:
        checks.append(GateCheck(gate, "hard", "fail", reason, evidence))

    def add_soft(gate: str, reason: str, evidence: Dict[str, Any]) -> None:
        if reason not in soft_flags:
            soft_flags.append(reason)
        checks.append(GateCheck(gate, "soft", "soft", reason, evidence))

    def ensure_pass(gate: str, evidence: Dict[str, Any]) -> None:
        if not any(item.gate == gate for item in checks):
            checks.append(GateCheck(gate, "hard", "pass", "", evidence))

    # G1 文本层
    quality = facts.text_quality
    g1_evidence = {
        "char_count": facts.char_count,
        "full_page_image": facts.full_page_image,
        "invisible_ratio": quality.invisible_ratio,
        "replacement_ratio": quality.replacement_ratio,
        "control_ratio": quality.control_ratio,
        "texttrace_available": quality.texttrace_available,
    }
    if facts.full_page_image:
        add_hard("G1", "FULL_PAGE_IMAGE", dict(g1_evidence))
    if not facts.has_text_layer:
        add_hard("G1", "NO_TEXT_LAYER", dict(g1_evidence))
    if (
        quality.texttrace_available
        and quality.invisible_ratio > 0.3
    ):
        add_hard("G1", "OCR_TEXT_LAYER", dict(g1_evidence))
    if quality.replacement_ratio + quality.control_ratio > 0.02:
        add_hard("G1", "TEXT_LAYER_GARBLED", dict(g1_evidence))
    ensure_pass("G1", g1_evidence)

    # G2 版面方向与栏数
    g2_evidence = {
        "rotation": facts.rotation,
        "vertical_ratio": quality.vertical_ratio,
        "columns": facts.columns,
        "column_gap": list(facts.column_gap) if facts.column_gap else None,
        "min_column_gap_ratio": MIN_COLUMN_GAP_RATIO,
    }
    if facts.rotation != 0:
        add_hard("G2", "ROTATED_PAGE", dict(g2_evidence))
    if quality.texttrace_available and quality.vertical_ratio > 0.05:
        add_hard("G2", "VERTICAL_TEXT", dict(g2_evidence))
    if facts.columns >= 2:
        add_hard("G2", "MULTICOLUMN", dict(g2_evidence))
    ensure_pass("G2", g2_evidence)

    # G3 表格
    line_tables = facts.ruled_tables
    g3_evidence = {
        "tables": [
            {
                "table_id": item.table_id,
                "strategy": item.strategy,
                "ruled": item.ruled,
                "has_text": item.has_text,
                "header_ambiguous": item.header_ambiguous,
                "cell_images": item.cell_images,
                "row_count": item.row_count,
                "col_count": item.col_count,
            }
            for item in facts.tables
        ],
        "borderless_table_ids": list(facts.borderless_table_ids),
        "nested_table_ids": list(facts.nested_table_ids),
        "cross_page_table_ids": list(facts.cross_page_table_ids),
        "suspect_undetected_table": facts.suspect_undetected_table,
    }
    no_text_ids = [
        item.table_id for item in line_tables if not item.has_text
    ]
    if no_text_ids:
        add_hard(
            "G3",
            "TABLE_NO_TEXT",
            {"table_ids": no_text_ids},
        )
    if facts.nested_table_ids:
        add_hard(
            "G3",
            "NESTED_TABLE",
            {"table_ids": list(facts.nested_table_ids)},
        )
    if facts.cross_page_table_ids:
        cross_strategy = str(
            getattr(config, "pdf_baseline_cross_page_strategy", "model")
        ).lower()
        payload = {
            "table_ids": list(facts.cross_page_table_ids),
        }
        if cross_strategy == "model":
            add_soft("G3", "CROSS_PAGE_TABLE", payload)
        else:
            add_hard("G3", "CROSS_PAGE_TABLE", payload)
    cell_image_ids = [
        item.table_id for item in line_tables if item.cell_images > 0
    ]
    if cell_image_ids:
        add_hard(
            "G3",
            "CELL_IMAGE",
            {"table_ids": cell_image_ids},
        )
    table_strategy = str(
        getattr(config, "pdf_baseline_table_strategy", "strict")
    ).lower()
    if facts.borderless_table_ids:
        payload = {"table_ids": list(facts.borderless_table_ids)}
        if table_strategy == "model":
            add_soft("G3", "BORDERLESS_TABLE", payload)
        else:
            add_hard("G3", "BORDERLESS_TABLE", payload)
    if facts.suspect_undetected_table:
        payload = dict(facts.suspect_evidence or {})
        if table_strategy == "model":
            add_soft("G3", "SUSPECT_UNDETECTED_TABLE", payload)
        else:
            add_hard("G3", "SUSPECT_UNDETECTED_TABLE", payload)
    ambiguous_ids = [
        item.table_id for item in line_tables if item.header_ambiguous
    ]
    if ambiguous_ids:
        add_soft(
            "G3",
            "HEADER_AMBIGUOUS",
            {"table_ids": ambiguous_ids},
        )
    ensure_pass("G3", g3_evidence)

    # G4 公式 / 矢量叠加
    draw = facts.draw_stats
    g4_evidence = draw.to_dict()
    if draw.vector_text_crossings > 0 or draw.math_font_ratio > 0.05:
        add_hard("G4", "MATH_OR_VECTOR_TEXT", dict(g4_evidence))
    if draw.math_symbol_ratio > 0.01:
        add_hard("G4", "MATH_SYMBOLS", dict(g4_evidence))
    if draw.underline_line_count >= 5:
        add_soft(
            "G4",
            "UNDERLINE_LOST",
            {"underline_line_count": draw.underline_line_count},
        )
    ensure_pass("G4", g4_evidence)

    # G5 标题结构
    distinct_sizes = {
        round(candidate.font_size, 1)
        for candidate in facts.layout.text_candidates
        if candidate.text.strip() and candidate.font_size > 0
    }
    short_centered = sum(
        1
        for line in facts.lines
        if len("".join(line.text.split())) <= 25
        and _line_centered(facts, line.bbox)
    )
    heading_candidate, heading_evidence = _heading_candidate_info(facts)
    g5_evidence = {
        "page": facts.page,
        "char_count": facts.char_count,
        "cover_large_centered_lines": facts.cover_large_centered_lines,
        "toc_hint": facts.toc_hint,
        "distinct_font_sizes": sorted(distinct_sizes),
        "short_centered_lines": short_centered,
        "heading_candidate": heading_candidate,
        "heading_candidate_evidence": heading_evidence,
    }
    if facts.page == 1 and (
        facts.char_count < 80 or facts.cover_large_centered_lines >= 2
    ):
        add_soft("G5", "COVER_PAGE", dict(g5_evidence))
    if facts.toc_hint:
        add_soft("G5", "TOC_PAGE", dict(g5_evidence))
    if len(distinct_sizes) > 4 or short_centered >= 3:
        add_soft("G5", "HEADING_ANOMALY", dict(g5_evidence))
    if heading_candidate:
        add_soft("G5", "HEADING_CANDIDATE", dict(g5_evidence))
    ensure_pass("G5", g5_evidence)

    # G6 特殊对象
    objects = facts.page_objects
    g6_evidence = objects.to_dict()
    if objects.form_fields:
        add_hard("G6", "FORM_FIELDS", dict(g6_evidence))
    if objects.optional_content:
        add_hard("G6", "OPTIONAL_CONTENT", dict(g6_evidence))
    if objects.unsupported_annotations > 0:
        add_soft("G6", "ANNOTATIONS", dict(g6_evidence))
    if objects.embedded_files > 0:
        add_soft("G6", "EMBEDDED_FILES", dict(g6_evidence))
    ensure_pass("G6", g6_evidence)

    hard_reasons = [
        item.reason for item in checks if item.status == "fail"
    ]
    return checks, soft_flags, hard_reasons


def classify_page(
    facts: PageFacts,
    config: Any,
    *,
    page_objects: Any = None,
) -> PageGateResult:
    pdf_baseline = str(
        getattr(config, "pdf_baseline", "auto") or "auto"
    ).lower()
    if pdf_baseline not in PDF_BASELINE_MODES:
        pdf_baseline = "auto"
    strict = bool(getattr(config, "pdf_baseline_strict", False))

    if pdf_baseline == "model":
        baseline_mode = (
            "vision"
            if (facts.full_page_image or not facts.has_text_layer)
            else "hybrid"
        )
        return PageGateResult(
            page=facts.page,
            route="model",
            baseline_mode=baseline_mode,
            force_heading_pass=False,
            gates=[],
            soft_flags=[],
            forced=False,
            forced_override=False,
            b_route="vlm",
            b_reason="phase1_placeholder",
        )

    checks, soft_flags, hard_reasons = _evaluate_gates(facts, config)
    forced = False
    forced_override = False
    if pdf_baseline == "code":
        g1_failed = any(
            item.gate == "G1" and item.status == "fail" for item in checks
        )
        if g1_failed:
            route = "model"
            forced_override = True
        else:
            route = "code"
            forced = bool(hard_reasons)
    else:
        if strict:
            for item in checks:
                if item.status == "soft":
                    item.status = "fail"
        route = (
            "model"
            if any(item.status == "fail" for item in checks)
            else "code"
        )

    baseline_mode = "code"
    if route == "model":
        baseline_mode = (
            "vision"
            if (facts.full_page_image or not facts.has_text_layer)
            else "hybrid"
        )
    force_heading_pass = bool(
        route == "code"
        and any(flag in G5_SOFT_FLAGS for flag in soft_flags)
    )
    return PageGateResult(
        page=facts.page,
        route=route,
        baseline_mode=baseline_mode,
        force_heading_pass=force_heading_pass,
        gates=checks,
        soft_flags=list(soft_flags),
        forced=forced,
        forced_override=forced_override,
        b_route="vlm" if route == "model" else "",
        b_reason="phase1_placeholder" if route == "model" else "",
    )


def classify_document(
    facts: DocumentFacts, config: Any
) -> DocumentBaselineDecision:
    pdf_baseline = str(
        getattr(config, "pdf_baseline", "auto") or "auto"
    ).lower()
    if pdf_baseline not in PDF_BASELINE_MODES:
        pdf_baseline = "auto"
    pages = [
        classify_page(page_facts, config)
        for page_facts in facts.pages
    ]
    code_pages = [item.page for item in pages if item.route == "code"]
    model_pages = [item.page for item in pages if item.route == "model"]
    if not code_pages:
        doc_route = "all_model"
    elif not model_pages:
        doc_route = "all_code"
    else:
        doc_route = "mixed"
    counts: Counter = Counter()
    for page in pages:
        for check in page.gates:
            if check.status == "fail":
                counts[check.reason] += 1
    return DocumentBaselineDecision(
        doc_route=doc_route,
        baseline_version=BASELINE_VERSION,
        pdf_baseline=pdf_baseline,
        code_pages=code_pages,
        model_pages=model_pages,
        gate_fail_counts=dict(sorted(counts.items())),
        pages=pages,
    )
