from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf

from doc2llm.docx_writer.writer import DocxWriter
from doc2llm.pdf2img.layout import _center_in_regions
from doc2llm.pipeline.code_fallback import (
    _body_size,
    _heading_levels,
    _text_block,
)
from doc2llm.schema import (
    Document,
    DocumentMeta,
    FigureBlock,
    PageBreakBlock,
    PageResult,
    ParagraphBlock,
    SourceRef,
    TableBlock,
    Warning,
)

from ..layout import OutputLayout
from ..models import CheckReport
from ..report import problem_stats
from .b_page import extract_vlm_b_page, placeholder_b_page, mineru_blocks_for_page
from .config import PdfSolverConfig
from .facts import DocumentFacts, HEADER_FOOTER_RATIO, PageFacts
from .gates import BASELINE_VERSION, DocumentBaselineDecision, PageGateResult
from .paragraph_merge import merge_paragraphs
from .mineru import (
    MineruClient,
    MineruError,
    MineruUnavailable,
    build_b_pages_subpdf,
    load_mineru_cache,
    make_mineru_client,
    mineru_cache_key,
    mineru_fingerprint,
    response_page_entries,
    write_mineru_cache,
)


@dataclass
class BaselineBuild:
    document: Document
    provenance: List[Dict[str, Any]]
    warnings: List[Warning]
    notes: List[str] = field(default_factory=list)
    block_counts: Dict[str, int] = field(default_factory=dict)
    block_sources: Dict[str, int] = field(default_factory=dict)
    page_block_counts: Dict[str, int] = field(default_factory=dict)
    deduped_header_footer: List[Dict[str, Any]] = field(default_factory=list)
    b_route_counts: Dict[str, int] = field(default_factory=dict)
    b_reason_counts: Dict[str, int] = field(default_factory=dict)
    routing_extra: Dict[str, Any] = field(default_factory=dict)


def _compact(text: str) -> str:
    return " ".join((text or "").split())


def _band_of(facts: PageFacts, bbox: Tuple[float, float, float, float]) -> str:
    if facts.height_pt <= 0:
        return ""
    if bbox[3] <= facts.height_pt * HEADER_FOOTER_RATIO:
        return "header"
    if bbox[1] >= facts.height_pt * (1.0 - HEADER_FOOTER_RATIO):
        return "footer"
    return ""


def _repeated_bands(facts: DocumentFacts) -> Dict[str, set]:
    seen: Dict[str, Dict[str, set]] = {
        "header": defaultdict(set),
        "footer": defaultdict(set),
    }
    for page_facts in facts.pages:
        for line in page_facts.lines:
            band = _band_of(page_facts, line.bbox)
            if not band:
                continue
            text = _compact(line.text)
            if text:
                seen[band][text].add(page_facts.page)
    return {
        band: {text for text, pages in mapping.items() if len(pages) >= 2}
        for band, mapping in seen.items()
    }


def _candidate_is_repeated(
    facts: PageFacts,
    bbox: Tuple[float, float, float, float],
    text: str,
    repeated: Dict[str, set],
) -> Optional[str]:
    band = _band_of(facts, bbox)
    if not band:
        return ""
    wanted = repeated.get(band) or set()
    if not wanted:
        return ""
    compact = _compact(text)
    if compact in wanted:
        return band
    lines = [
        _compact(line)
        for line in (text or "").splitlines()
        if _compact(line)
    ]
    if lines and all(line in wanted for line in lines):
        return band
    return ""


def _table_blocks(
    facts: PageFacts,
    gate: PageGateResult,
    warnings: List[Warning],
) -> Tuple[List[Tuple[Tuple[float, float], TableBlock, Dict[str, Any]]], List[pymupdf.Rect]]:
    entries: List[Tuple[Tuple[float, float], TableBlock, Dict[str, Any]]] = []
    regions: List[pymupdf.Rect] = []
    for table in facts.ruled_tables:
        if not table.html or not table.has_text:
            continue
        bbox = list(table.bbox)
        regions.append(pymupdf.Rect(table.bbox))
        header_ambiguous = (
            table.header_ambiguous or "HEADER_AMBIGUOUS" in gate.soft_flags
        )
        if header_ambiguous:
            warnings.append(
                Warning(
                    page=facts.page,
                    code="HEADER_AMBIGUOUS",
                    message=(
                        f"表格 {table.table_id} 表头存在合并单元格歧义，"
                        "当前按占位表格写入，待 v1 表格趟确定表头"
                    ),
                )
            )
        block = TableBlock(
            type="table",
            table_id=table.table_id,
            html=table.html,
            header_rows=int(table.header_rows),
            source=SourceRef(
                page=facts.page,
                block_ids=[table.table_id],
                bbox=[round(float(value), 2) for value in bbox],
            ),
        )
        provenance = {
            "source": "code",
            "page": facts.page,
            "table_id": table.table_id,
            "strategy": table.strategy,
            "ruled": bool(table.ruled),
            "header_ambiguous": bool(header_ambiguous),
        }
        if header_ambiguous:
            provenance["pending_pass"] = "v1"
        entries.append(((bbox[1], bbox[0]), block, provenance))
    return entries, regions


def _render_clip(
    page: pymupdf.Page,
    bbox: Tuple[float, float, float, float],
    output_path: Path,
    dpi: int,
) -> bool:
    try:
        clip = pymupdf.Rect(bbox) & page.rect
        if clip.is_empty or clip.width <= 0 or clip.height <= 0:
            return False
        pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(output_path))
        return output_path.is_file() and output_path.stat().st_size > 0
    except Exception:
        return False


def _render_page(
    page: pymupdf.Page,
    output_path: Path,
    dpi: int,
) -> bool:
    try:
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(output_path))
        return output_path.is_file() and output_path.stat().st_size > 0
    except Exception:
        return False


def _figure_entries(
    pdf_page: pymupdf.Page,
    page_facts: PageFacts,
    table_regions: List[pymupdf.Rect],
    layout: OutputLayout,
    image_dpi: int,
    warnings: List[Warning],
) -> List[Tuple[Tuple[float, float], FigureBlock, Dict[str, Any]]]:
    entries: List[Tuple[Tuple[float, float], FigureBlock, Dict[str, Any]]] = []
    counter = 0
    for candidate in page_facts.image_candidates:
        if candidate.in_table:
            continue
        if _center_in_regions(candidate.bbox, table_regions):
            continue
        counter += 1
        filename = f"p{page_facts.page}-fig-{counter:02d}.png"
        image_path = layout.images_dir / filename
        if not _render_clip(pdf_page, candidate.bbox, image_path, image_dpi):
            warnings.append(
                Warning(
                    page=page_facts.page,
                    code="IMAGE_CROP_FAILED",
                    message=f"图块 {candidate.image_id} 裁图失败，已跳过",
                )
            )
            continue
        width = candidate.bbox[2] - candidate.bbox[0]
        block = FigureBlock(
            type="figure",
            image_id=candidate.image_id,
            image_path=str(image_path.resolve()),
            width_pt=round(width, 2) if width > 0 else None,
            source=SourceRef(
                page=page_facts.page,
                block_ids=[candidate.image_id],
                bbox=[round(float(value), 2) for value in candidate.bbox],
            ),
        )
        provenance = {
            "source": "code",
            "page": page_facts.page,
            "image_id": candidate.image_id,
            "kind": candidate.kind,
            "asset": layout.relpath(image_path),
        }
        entries.append(
            (((candidate.bbox[1]), candidate.bbox[0]), block, provenance)
        )
    return entries


def _a_page_blocks(
    pdf_page: pymupdf.Page,
    page_facts: PageFacts,
    gate: PageGateResult,
    layout: OutputLayout,
    config: PdfSolverConfig,
    repeated: Dict[str, set],
    warnings: List[Warning],
    deduped: List[Dict[str, Any]],
) -> Tuple[List[Any], List[Dict[str, Any]]]:
    entries: List[Tuple[Tuple[float, float, int], Any, Dict[str, Any]]] = []
    table_entries, table_regions = _table_blocks(
        page_facts, gate, warnings
    )
    for (y, x), block, provenance in table_entries:
        entries.append(((round(y, 1), round(x, 1), 0), block, provenance))

    figure_entries = _figure_entries(
        pdf_page,
        page_facts,
        table_regions,
        layout,
        int(config.image_dpi),
        warnings,
    )
    for (y, x), block, provenance in figure_entries:
        entries.append(((round(y, 1), round(x, 1), 1), block, provenance))

    kept_candidates = []
    for candidate in page_facts.layout.text_candidates:
        if _center_in_regions(candidate.bbox, table_regions):
            continue
        band = _candidate_is_repeated(
            page_facts, candidate.bbox, candidate.text, repeated
        )
        if band:
            deduped.append(
                {
                    "page": page_facts.page,
                    "band": band,
                    "text": _compact(candidate.text)[:80],
                }
            )
            continue
        kept_candidates.append(candidate)

    body_size = _body_size(kept_candidates)
    levels = _heading_levels(kept_candidates, body_size)
    for candidate in kept_candidates:
        block = _text_block(
            candidate, page_facts.layout, body_size, levels
        )
        provenance = {
            "source": "code",
            "page": page_facts.page,
            "block_id": candidate.block_id,
            "kind": block.type,
        }
        y = round(candidate.bbox[1], 1)
        x = round(candidate.bbox[0], 1)
        entries.append(((y, x, 2), block, provenance))

    entries.sort(key=lambda item: (item[0][0], item[0][1], item[0][2]))
    blocks = [block for _, block, _ in entries]
    provenance = [provenance for _, _, provenance in entries]
    return blocks, provenance


def _b_page_blocks(
    pdf_page: pymupdf.Page,
    page_facts: PageFacts,
    gate: PageGateResult,
    layout: OutputLayout,
    image_dpi: int,
    warnings: List[Warning],
) -> Tuple[List[Any], List[Dict[str, Any]]]:
    """Phase1 placeholder kept for callers that need a non-model fallback."""
    return placeholder_b_page(
        pdf_page,
        page_facts,
        layout,
        image_dpi,
        warnings,
        b_route=gate.b_route or "vlm",
        b_reason=gate.b_reason or "phase1_placeholder",
    )


def _assemble_build(
    *,
    source: Path,
    facts: DocumentFacts,
    decision: DocumentBaselineDecision,
    page_blocks: Dict[int, Tuple[List[Any], List[Dict[str, Any]]]],
    now: str,
    warnings: List[Warning],
    deduped: List[Dict[str, Any]],
    notes: List[str],
    model_label: str,
    merge_paragraphs_enabled: bool = False,
) -> BaselineBuild:
    flat_blocks: List[Any] = []
    provenance_out: List[Dict[str, Any]] = []
    page_block_counts: Dict[str, int] = {}
    block_counts: Dict[str, int] = {}
    block_sources: Dict[str, int] = {}
    for page_facts in facts.pages:
        blocks, provenances = page_blocks.get(page_facts.page, ([], []))
        if flat_blocks:
            flat_blocks.append(PageBreakBlock(type="page_break"))
            provenance_out.append(
                {
                    "source": "baseline",
                    "page": None,
                    "kind": "page_break",
                }
            )
            block_counts["page_break"] = block_counts.get("page_break", 0) + 1
            block_sources["baseline"] = block_sources.get("baseline", 0) + 1
        page_block_counts[str(page_facts.page)] = len(blocks)
        for block, provenance in zip(blocks, provenances):
            flat_blocks.append(block)
            entry = dict(provenance)
            entry["index"] = len(provenance_out)
            provenance_out.append(entry)
            block_counts[block.type] = block_counts.get(block.type, 0) + 1
            src = str(entry.get("source") or "code")
            block_sources[src] = block_sources.get(src, 0) + 1
    if merge_paragraphs_enabled:
        page_widths = {
            pf.page: float(pf.width_pt or 0.0) for pf in facts.pages
        }
        flat_blocks, provenance_out = merge_paragraphs(
            flat_blocks, provenance_out, page_widths=page_widths
        )
        block_counts = {}
        block_sources = {}
        page_block_counts = {}
        for block, entry in zip(flat_blocks, provenance_out):
            block_counts[block.type] = block_counts.get(block.type, 0) + 1
            src = str(entry.get("source") or "code")
            block_sources[src] = block_sources.get(src, 0) + 1
            if isinstance(block, PageBreakBlock):
                continue
            page_no = entry.get("page")
            if page_no is None and getattr(block, "source", None) is not None:
                page_no = block.source.page
            if page_no is not None:
                key = str(page_no)
                page_block_counts[key] = page_block_counts.get(key, 0) + 1
        page_block_counts = dict(sorted(page_block_counts.items()))
        block_counts = dict(sorted(block_counts.items()))
        block_sources = dict(sorted(block_sources.items()))
    document = Document(
        meta=DocumentMeta(
            source=str(Path(source).resolve()),
            page_count=facts.page_count,
            model=model_label,
            mode=decision.doc_route,
            created_at=now,
        ),
        blocks=flat_blocks,
        warnings=warnings,
    )
    b_routes: Counter = Counter()
    b_reasons: Counter = Counter()
    for page in decision.pages:
        if page.route == "model":
            b_routes[str(page.b_route or "vlm")] += 1
            b_reasons[str(page.b_reason or "")] += 1
    return BaselineBuild(
        document=document,
        provenance=provenance_out,
        warnings=warnings,
        notes=notes,
        block_counts=dict(sorted(block_counts.items())),
        block_sources=dict(sorted(block_sources.items())),
        page_block_counts=dict(sorted(page_block_counts.items())),
        deduped_header_footer=deduped,
        b_route_counts=dict(sorted(b_routes.items())),
        b_reason_counts=dict(sorted(b_reasons.items())),
    )


def _contiguous_groups(pages: Sequence[int]) -> List[List[int]]:
    groups: List[List[int]] = []
    for page in pages:
        if groups and page == groups[-1][-1] + 1:
            groups[-1].append(page)
        else:
            groups.append([page])
    return groups


def _mineru_quality_reasons(
    *,
    facts: DocumentFacts,
    pages: Sequence[int],
    page_blocks: Dict[int, Tuple[List[Any], List[Dict[str, Any]]]],
    page_stats: Dict[int, Dict[str, Any]],
    config: PdfSolverConfig,
    response_errors: Sequence[str],
) -> List[str]:
    reasons = list(response_errors)
    min_chars = int(getattr(config, "pdf_baseline_mineru_min_chars", 20))
    for page_no in pages:
        page_fact = facts.page(page_no)
        stats = page_stats.get(page_no) or {}
        if not stats:
            reasons.append(f"第 {page_no} 页缺少 MinerU 解析结果")
            continue
        if int(stats.get("blocks") or 0) <= 0:
            reasons.append(f"第 {page_no} 页 MinerU 返回空块")
            continue
        if int(stats.get("char_count") or 0) < min_chars:
            reasons.append(
                f"第 {page_no} 页字符覆盖不足: "
                f"{stats.get('char_count', 0)} < {min_chars}"
            )
        if page_fact.ruled_tables and int(stats.get("table_hits") or 0) <= 0:
            reasons.append(
                f"第 {page_no} 页有线表格未在 MinerU 结果中命中表格块"
            )
    return reasons


def _compare_recheck(
    before_report: Optional[CheckReport],
    after_report: CheckReport,
) -> Tuple[List[str], Dict[str, Any]]:
    reasons: List[str] = []
    before_stats = problem_stats(before_report)
    after_stats = problem_stats(after_report)
    before_occ = {
        str(key): int(value)
        for key, value in (before_stats.get("occurrences") or {}).items()
    }
    after_occ = {
        str(key): int(value)
        for key, value in (after_stats.get("occurrences") or {}).items()
    }
    new_categories = sorted(set(after_occ) - set(before_occ))
    if new_categories:
        reasons.append("复查新增问题类别: " + ", ".join(new_categories))
    before_total = sum(before_occ.values())
    after_total = sum(after_occ.values())
    if before_total > 0 and after_total >= before_total:
        reasons.append(
            f"复查目标问题未减少（{before_total} -> {after_total}）"
        )
    if str(getattr(after_report, "error", "") or "").strip():
        reasons.append(f"复查报告包含错误: {after_report.error}")
    evidence = {
        "status": "pass" if not reasons else "fail",
        "reasons": reasons,
        "before_problem_stats": before_stats,
        "after_problem_stats": after_stats,
        "before_total": before_total,
        "after_total": after_total,
        "new_categories": new_categories,
    }
    return reasons, evidence


def _attempt_mineru(
    *,
    source: Path,
    facts: DocumentFacts,
    decision: DocumentBaselineDecision,
    layout: OutputLayout,
    config: PdfSolverConfig,
    doc: pymupdf.Document,
    page_blocks: Dict[int, Tuple[List[Any], List[Dict[str, Any]]]],
    b_pages: Sequence[int],
    warnings: List[Warning],
    now: str,
    deduped: List[Dict[str, Any]],
    notes: List[str],
    initial_report: Any,
    rechecker: Any,
    mineru_client: Any,
) -> Dict[str, Any]:
    enabled = bool(getattr(config, "pdf_baseline_mineru", False))
    attempt: Dict[str, Any] = {
        "enabled": enabled,
        "status": "disabled" if not enabled else "running",
        "reason": "",
        "fingerprint": {},
        "cache_key": "",
        "sub_pdf": "",
        "page_map": [],
        "cache_hit": False,
        "service_meta": {},
        "task_ids": [],
        "raw_files": [],
        "response_errors": [],
        "quality_reasons": [],
        "recheck": {},
        "pages": {},
        "warnings": [],
    }
    if not enabled:
        return attempt
    url = str(getattr(config, "pdf_baseline_mineru_url", "") or "").strip()
    mineru_root = layout.work_dir / "mineru"
    mineru_root.mkdir(parents=True, exist_ok=True)
    client = mineru_client or make_mineru_client(
        config, raw_dir=mineru_root / "raw"
    )
    if (
        mineru_client is not None
        and hasattr(client, "raw_dir")
        and getattr(client, "raw_dir") is None
    ):
        client.raw_dir = mineru_root / "raw"
    if not url and mineru_client is None:
        attempt.update(
            {
                "status": "unavailable",
                "reason": "m_unavailable",
                "quality_reasons": ["未配置 MinerU 服务地址"],
            }
        )
        return attempt
    groups = (
        _contiguous_groups(b_pages)
        if bool(getattr(config, "pdf_baseline_mineru_group_contiguous", False))
        else [list(b_pages)]
    )
    cache_root = layout.work_dir / ".cache" / "mineru"
    seen_raw_paths: set = set()

    def _harvest_raw_files(group_index: int) -> None:
        raw_items = getattr(client, "last_raw_files", None)
        if not isinstance(raw_items, list):
            return
        for item in raw_items:
            if not isinstance(item, dict) or not item.get("path"):
                continue
            raw_path = str(item["path"])
            if raw_path in seen_raw_paths:
                continue
            seen_raw_paths.add(raw_path)
            entry = dict(item)
            try:
                entry["path"] = layout.relpath(Path(raw_path))
            except Exception:
                pass
            entry["group"] = group_index
            attempt["raw_files"].append(entry)
            task_id = str(entry.get("task_id") or "")
            if task_id and task_id not in attempt["task_ids"]:
                attempt["task_ids"].append(task_id)
    pages_out: Dict[int, Tuple[List[Any], List[Dict[str, Any]]]] = {}
    page_stats: Dict[int, Dict[str, Any]] = {}
    all_errors: List[str] = []
    meta_info: Dict[str, Any] = {}
    warnings_before = len(warnings)
    try:
        for group_index, group in enumerate(groups, start=1):
            sub_name = (
                "b_pages_sub.pdf"
                if len(groups) == 1
                else f"b_pages_sub_{group_index}.pdf"
            )
            sub_pdf, page_map = build_b_pages_subpdf(
                source, group, mineru_root / sub_name
            )
            fingerprint = mineru_fingerprint(config, source, page_map)
            key = mineru_cache_key(fingerprint)
            if len(groups) == 1:
                attempt.update(
                    {
                        "fingerprint": fingerprint,
                        "cache_key": key,
                        "sub_pdf": layout.relpath(sub_pdf),
                        "page_map": page_map,
                    }
                )
            response = load_mineru_cache(cache_root, key)
            cache_hit = response is not None
            if len(groups) == 1:
                attempt["cache_hit"] = cache_hit
            if response is None:
                try:
                    response = client.parse_pdf(
                        Path(sub_pdf).read_bytes(),
                        {
                            "page_map": page_map,
                            "baseline_version": BASELINE_VERSION,
                        },
                        filename=Path(sub_pdf).name,
                    )
                except MineruUnavailable as exc:
                    attempt.update(
                        {
                            "status": "unavailable",
                            "reason": "m_unavailable",
                            "quality_reasons": [str(exc)],
                        }
                    )
                    return attempt
                except MineruError as exc:
                    attempt.update(
                        {
                            "status": "quality_fail",
                            "reason": "m_quality_fail",
                            "quality_reasons": [str(exc)],
                        }
                    )
                    return attempt
                except Exception as exc:
                    attempt.update(
                        {
                            "status": "unavailable",
                            "reason": "m_unavailable",
                            "quality_reasons": [
                                f"MinerU 客户端异常: {type(exc).__name__}: {exc}"
                            ],
                        }
                    )
                    return attempt
                finally:
                    _harvest_raw_files(group_index)
                if isinstance(response, dict):
                    write_mineru_cache(cache_root, key, fingerprint, response)
            if not isinstance(response, dict):
                all_errors.append("MinerU 响应不是对象")
                continue
            if not meta_info:
                meta_info = {
                    str(k): response.get(k)
                    for k in ("version", "model", "service_version")
                    if response.get(k) is not None
                }
                meta = response.get("meta")
                if isinstance(meta, dict):
                    for name in ("version", "model"):
                        if meta.get(name) is not None and name not in meta_info:
                            meta_info[name] = meta.get(name)
            if isinstance(response.get("meta"), dict):
                task_meta = response["meta"]
                if task_meta.get("task_id"):
                    meta_info.setdefault("tasks", []).append(
                        {
                            key: task_meta.get(key)
                            for key in (
                                "task_id",
                                "tier",
                                "parser_version",
                                "duration_ms",
                            )
                            if task_meta.get(key) is not None
                        }
                    )
            mapped, map_errors = response_page_entries(response, page_map)
            all_errors.extend(map_errors)
            sub_prev_map = {
                int(item["sub_page"]): int(item["original_page"])
                for item in page_map
            }
            original_to_sub = {
                int(item["original_page"]): int(item["sub_page"])
                for item in page_map
            }
            for original_page in group:
                raw_page = mapped.get(original_page)
                if raw_page is None:
                    continue
                raw_page_input = dict(raw_page)
                sub_page = original_to_sub.get(original_page, 0)
                if (sub_page - 1) in sub_prev_map:
                    raw_page_input["prev_page_original"] = sub_prev_map[
                        sub_page - 1
                    ]
                pdf_page = doc[original_page - 1]
                blocks, provenances, stats, errors = mineru_blocks_for_page(
                    raw_page_input,
                    facts.page(original_page),
                    pdf_page,
                    layout,
                    config,
                    warnings,
                )
                all_errors.extend(
                    f"第 {original_page} 页: {item}" for item in errors
                )
                pages_out[original_page] = (blocks, provenances)
                page_stats[original_page] = stats
    except OSError as exc:
        attempt.update(
            {
                "status": "unavailable",
                "reason": "m_unavailable",
                "quality_reasons": [f"读取/写入 MinerU 中间文件失败: {exc}"],
            }
        )
        return attempt
    except Exception as exc:
        attempt.update(
            {
                "status": "quality_fail",
                "reason": "m_quality_fail",
                "quality_reasons": [
                    f"MinerU 结果处理异常: {type(exc).__name__}: {exc}"
                ],
            }
        )
        return attempt
    attempt["service_meta"] = meta_info
    attempt["response_errors"] = list(all_errors)
    attempt["pages"] = {
        str(page): dict(page_stats.get(page) or {})
        for page in b_pages
    }
    quality_reasons = _mineru_quality_reasons(
        facts=facts,
        pages=b_pages,
        page_blocks=pages_out,
        page_stats=page_stats,
        config=config,
        response_errors=all_errors,
    )
    attempt["quality_reasons"] = quality_reasons
    if quality_reasons or len(pages_out) != len(b_pages):
        attempt.update(
            {"status": "quality_fail", "reason": "m_quality_fail"}
        )
        return attempt

    # doc_check recheck on A + M candidate before adopting M.
    merged_blocks = dict(page_blocks)
    merged_blocks.update(pages_out)
    candidate = _assemble_build(
        source=source,
        facts=facts,
        decision=decision,
        page_blocks=merged_blocks,
        now=now,
        warnings=list(warnings[:warnings_before]),
        deduped=deduped,
        notes=notes,
        model_label="mineru-baseline",
        merge_paragraphs_enabled=bool(
            getattr(config, "pdf_baseline_merge_paragraphs", False)
        ),
    )
    if rechecker is None:
        quality_reasons = ["缺少 doc_check 复查器，无法验证 M 产物"]
        attempt.update(
            {
                "status": "quality_fail",
                "reason": "m_quality_fail",
                "quality_reasons": quality_reasons,
            }
        )
        return attempt
    candidate_path = mineru_root / "candidate.docx"
    try:
        write_baseline_docx(candidate, candidate_path, config)
        after_report = rechecker.recheck(candidate_path)
    except Exception as exc:
        quality_reasons = [f"复查执行失败: {type(exc).__name__}: {exc}"]
        attempt.update(
            {
                "status": "quality_fail",
                "reason": "m_quality_fail",
                "quality_reasons": quality_reasons,
                "recheck": {"status": "fail", "reasons": quality_reasons},
            }
        )
        return attempt
    recheck_reasons, recheck_evidence = _compare_recheck(
        initial_report if isinstance(initial_report, CheckReport) else None,
        after_report,
    )
    attempt["recheck"] = recheck_evidence
    if recheck_reasons:
        attempt.update(
            {
                "status": "quality_fail",
                "reason": "m_quality_fail",
                "quality_reasons": recheck_reasons,
            }
        )
        return attempt
    attempt.update({"status": "quality_pass", "reason": "quality_pass"})
    attempt["accepted_pages"] = pages_out
    return attempt


def build_baseline(
    *,
    source: Path,
    facts: DocumentFacts,
    decision: DocumentBaselineDecision,
    layout: OutputLayout,
    config: PdfSolverConfig,
    now: str,
    initial_report: Any = None,
    model_client: Any = None,
    rechecker: Any = None,
    mineru_client: Any = None,
) -> BaselineBuild:
    """Assemble v0 Document IR: A (code) pages and B (MinerU/VLM) pages."""
    layout.ensure_dirs()
    repeated = _repeated_bands(facts)
    warnings: List[Warning] = []
    notes: List[str] = []
    deduped: List[Dict[str, Any]] = []
    page_blocks: Dict[int, Tuple[List[Any], List[Dict[str, Any]]]] = {}
    b_pages: List[int] = []

    doc = pymupdf.open(str(source))
    try:
        for page_facts in facts.pages:
            gate = decision.page_result(page_facts.page)
            if gate.route == "model":
                b_pages.append(page_facts.page)
                continue
            blocks, provenances = _a_page_blocks(
                doc[page_facts.page - 1],
                page_facts,
                gate,
                layout,
                config,
                repeated,
                warnings,
                deduped,
            )
            page_blocks[page_facts.page] = (blocks, provenances)

        attempt: Dict[str, Any] = {
            "enabled": False,
            "status": "disabled",
            "reason": "",
            "fingerprint": {},
            "cache_key": "",
            "sub_pdf": "",
            "page_map": [],
            "cache_hit": False,
            "service_meta": {},
            "task_ids": [],
            "raw_files": [],
            "response_errors": [],
            "quality_reasons": [],
            "recheck": {},
            "pages": {},
        }
        if b_pages:
            warnings_before_attempt = len(warnings)
            attempt = _attempt_mineru(
                source=Path(source),
                facts=facts,
                decision=decision,
                layout=layout,
                config=config,
                doc=doc,
                page_blocks=page_blocks,
                b_pages=b_pages,
                warnings=warnings,
                now=now,
                deduped=deduped,
                notes=notes,
                initial_report=initial_report,
                rechecker=rechecker,
                mineru_client=mineru_client,
            )
            if attempt.get("status") != "quality_pass":
                del warnings[warnings_before_attempt:]
            if attempt.get("status") == "quality_pass":
                accepted = attempt.get("accepted_pages") or {}
                for page_no in b_pages:
                    gate = decision.page_result(page_no)
                    gate.b_route = "mineru"
                    gate.b_reason = "quality_pass"
                    gate.b_evidence = {
                        "route": "mineru",
                        "reason": "quality_pass",
                        "stats": attempt.get("pages", {}).get(str(page_no), {}),
                        "fingerprint": attempt.get("fingerprint", {}),
                        "cache_key": attempt.get("cache_key", ""),
                        "cache_hit": bool(attempt.get("cache_hit")),
                    }
                    page_blocks[page_no] = accepted[page_no]
            else:
                mineru_enabled = bool(
                    getattr(config, "pdf_baseline_mineru", False)
                )
                if not mineru_enabled:
                    fallback_reason = "phase1_placeholder"
                else:
                    fallback_reason = str(
                        attempt.get("reason") or "m_unavailable"
                    )
                for page_no in b_pages:
                    gate = decision.page_result(page_no)
                    page_facts = facts.page(page_no)
                    pdf_page = doc[page_no - 1]
                    use_vlm = mineru_enabled and model_client is not None
                    if not use_vlm:
                        blocks, provenances = placeholder_b_page(
                            pdf_page,
                            page_facts,
                            layout,
                            int(config.image_dpi),
                            warnings,
                            b_route="vlm",
                            b_reason=fallback_reason,
                            failed=mineru_enabled,
                        )
                        vlm_evidence = {
                            "route": "vlm",
                            "reason": fallback_reason,
                            "placeholder": True,
                            "blocks": len(blocks),
                        }
                        warnings.append(
                            Warning(
                                page=page_no,
                                code="PHASE1_PLACEHOLDER",
                                message=(
                                    "B 类页模型基线暂以整页图片占位"
                                    f"（b_route=vlm，reason={fallback_reason}）"
                                ),
                            )
                        )
                    else:
                        blocks, provenances, vlm_evidence = extract_vlm_b_page(
                            doc,
                            page_facts,
                            gate,
                            layout,
                            config,
                            model_client,
                            b_reason=fallback_reason,
                            warnings=warnings,
                        )
                    gate.b_route = "vlm"
                    gate.b_reason = fallback_reason
                    gate.b_evidence = {
                        "vlm": vlm_evidence,
                        "mineru_status": attempt.get("status", "disabled"),
                        "mineru_reason": attempt.get("reason", ""),
                        "mineru_quality_reasons": list(
                            attempt.get("quality_reasons") or []
                        ),
                        "mineru_cache_key": attempt.get("cache_key", ""),
                        "mineru_fingerprint": attempt.get("fingerprint", {}),
                    }
                    page_blocks[page_no] = (blocks, provenances)
    finally:
        doc.close()

    has_placeholder = any(
        any(bool(prov.get("placeholder")) for prov in provs)
        for blocks, provs in page_blocks.values()
    )
    if decision.model_pages:
        if has_placeholder:
            model_label = "phase1-placeholder"
        elif attempt.get("status") == "quality_pass":
            model_label = "mineru-baseline"
        else:
            model_label = "model-baseline"
    else:
        model_label = "code-baseline"
    build = _assemble_build(
        source=Path(source),
        facts=facts,
        decision=decision,
        page_blocks=page_blocks,
        now=now,
        warnings=warnings,
        deduped=deduped,
        notes=notes,
        model_label=model_label,
        merge_paragraphs_enabled=bool(
            getattr(config, "pdf_baseline_merge_paragraphs", False)
        ),
    )
    if deduped:
        notes.append(f"已去重跨页重复页眉页脚 {len(deduped)} 处")
    mineru_routing = {
        "enabled": bool(attempt.get("enabled")),
        "status": str(attempt.get("status") or "disabled"),
        "reason": str(attempt.get("reason") or ""),
        "fingerprint": dict(attempt.get("fingerprint") or {}),
        "cache_key": str(attempt.get("cache_key") or ""),
        "cache_hit": bool(attempt.get("cache_hit")),
        "sub_pdf": str(attempt.get("sub_pdf") or ""),
        "page_map": list(attempt.get("page_map") or []),
        "service_meta": dict(attempt.get("service_meta") or {}),
        "task_ids": list(attempt.get("task_ids") or []),
        "raw_files": list(attempt.get("raw_files") or []),
        "response_errors": list(attempt.get("response_errors") or []),
        "quality_reasons": list(attempt.get("quality_reasons") or []),
        "recheck": dict(attempt.get("recheck") or {}),
        "pages": dict(attempt.get("pages") or {}),
    }
    build.routing_extra = {
        "mineru": mineru_routing,
        "b_route_counts": dict(build.b_route_counts),
        "b_reason_counts": dict(build.b_reason_counts),
    }
    return build


def write_pdf_document_docx(
    document: Document,
    output_path: Path,
    config: Any,
    *,
    figure_text_mode: str = "caption",
    figure_ocr_text: bool = False,
) -> Path:
    doc_to_write = document
    if bool(getattr(config, "pdf_baseline_merge_paragraphs", False)):
        doc_to_write = document.model_copy(
            update={
                "blocks": [
                    block
                    for block in document.blocks
                    if not isinstance(block, PageBreakBlock)
                ]
            }
        )
    writer = DocxWriter(
        doc_to_write,
        figure_text_mode=figure_text_mode,
        table_format=str(getattr(config, "table_format", "native") or "native"),
        figure_ocr_text=bool(figure_ocr_text),
    )
    return writer.write(Path(output_path))


def write_baseline_docx(
    build: BaselineBuild,
    output_path: Path,
    config: PdfSolverConfig,
) -> Path:
    return write_pdf_document_docx(
        build.document, Path(output_path), config
    )
