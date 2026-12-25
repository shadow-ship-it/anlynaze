from __future__ import annotations

import copy
import re
import time
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf
from lxml import html as lxml_html

from doc2llm.llm_client.parser import TableResult, parse_table_result
from doc2llm.llm_client.prompts import (
    TABLE_PROMPT_VERSION,
    build_repair_prompt,
    build_table_prompt,
)
from doc2llm.pdf2img.layout import _display_bbox
from doc2llm.pipeline.code_fallback import _table_html
from doc2llm.schema import (
    Document,
    HeadingBlock,
    PageBreakBlock,
    SourceRef,
    TableBlock,
    Warning as IRWarning,
)
from doc2llm.tables import (
    TableParseError,
    analyze_table_html,
    layout_grid,
    merge_cross_page_tables,
)
from doc2llm.tables.parser import parse_table_dom, top_rows

from ..layout import OutputLayout, read_json, write_json_atomic
from ..models import (
    ModelCallStats,
    Mutation,
    PassResult,
    SkippedItem,
)
from ..passes import BasePass, PassContext
from .baseline import write_pdf_document_docx
from .config import PdfSolverConfig
from .facts import build_pdf_facts
from .gates import classify_document

TABLE_CROP_PADDING_PT = 6.0
TABLE_TARGET_CATEGORIES = (
    "nested_table",
    "cross_page_table",
    "unruled_table",
)

_SAFE_TOKEN_RE = re.compile(r"[^A-Za-z0-9._-]+")


def _safe_token(text: str) -> str:
    token = _SAFE_TOKEN_RE.sub("_", str(text or "")).strip("._")
    return token or "table"


def _as_bbox(value: Any) -> Optional[Tuple[float, float, float, float]]:
    if value is None:
        return None
    try:
        if len(value) != 4:
            return None
        x0, y0, x1, y1 = (float(item) for item in value)
    except (TypeError, ValueError):
        return None
    if x1 <= x0 or y1 <= y0:
        return None
    return (x0, y0, x1, y1)


def _center_in(
    inner: Sequence[float],
    outer: Sequence[float],
    margin: float = 0.0,
) -> bool:
    cx = (inner[0] + inner[2]) / 2.0
    cy = (inner[1] + inner[3]) / 2.0
    return (
        outer[0] - margin <= cx <= outer[2] + margin
        and outer[1] - margin <= cy <= outer[3] + margin
    )


def _bbox_contains(outer: Sequence[float], inner: Sequence[float]) -> bool:
    return (
        outer[0] <= inner[0]
        and outer[1] <= inner[1]
        and outer[2] >= inner[2]
        and outer[3] >= inner[3]
    )


def _overlap_ratio(
    left: Sequence[float], right: Sequence[float]
) -> float:
    area = max(0.0, left[2] - left[0]) * max(0.0, left[3] - left[1])
    if area <= 0:
        return 0.0
    x0 = max(left[0], right[0])
    y0 = max(left[1], right[1])
    x1 = min(left[2], right[2])
    y1 = min(left[3], right[3])
    overlap = max(0.0, x1 - x0) * max(0.0, y1 - y0)
    return overlap / area


def _render_clip(
    pdf_page: pymupdf.Page,
    bbox: Sequence[float],
    output_path: Path,
    dpi: int,
    *,
    padding: float = 0.0,
) -> bool:
    try:
        rect = pymupdf.Rect(bbox)
        if padding > 0:
            rect = pymupdf.Rect(
                rect.x0 - padding,
                rect.y0 - padding,
                rect.x1 + padding,
                rect.y1 + padding,
            )
        clip = rect & pdf_page.rect
        if clip.is_empty or clip.width <= 0 or clip.height <= 0:
            return False
        pix = pdf_page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(output_path))
        return output_path.is_file() and output_path.stat().st_size > 0
    except Exception:
        return False


def _render_page(
    pdf_page: pymupdf.Page, output_path: Path, dpi: int
) -> bool:
    try:
        pix = pdf_page.get_pixmap(dpi=dpi, alpha=False)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(output_path))
        return output_path.is_file() and output_path.stat().st_size > 0
    except Exception:
        return False


def _load_facts_data(ctx: PassContext) -> Dict[str, Any]:
    path = ctx.work_dir / "facts.json"
    if path.is_file():
        data = read_json(path)
        if isinstance(data, dict):
            return data
    return build_pdf_facts(Path(ctx.source_docx)).to_dict()


def _code_pages(
    ctx: PassContext, facts_data: Dict[str, Any]
) -> set:
    baseline = ctx.baseline or {}
    raw = baseline.get("code_pages")
    if isinstance(raw, list) and raw:
        return {int(item) for item in raw if str(item).isdigit()}
    routing_path = ctx.work_dir / "routing.json"
    if routing_path.is_file():
        routing = read_json(routing_path)
        raw = routing.get("code_pages") if isinstance(routing, dict) else None
        if isinstance(raw, list):
            return {int(item) for item in raw if str(item).isdigit()}
    try:
        facts = build_pdf_facts(Path(ctx.source_docx))
        decision = classify_document(facts, ctx.config)
        return {int(item) for item in decision.code_pages}
    except Exception:
        return {
            int(page.get("page"))
            for page in (facts_data.get("pages") or [])
            if page.get("has_text_layer")
        }


def _load_items(
    ctx: PassContext,
) -> Tuple[Optional[Document], List[Dict[str, Any]]]:
    document_path = ctx.work_dir / "document.json"
    if not document_path.is_file():
        return None, []
    document = Document.model_validate(read_json(document_path))
    provenance_path = ctx.work_dir / "provenance.json"
    raw_prov = (
        read_json(provenance_path) if provenance_path.is_file() else []
    )
    if not isinstance(raw_prov, list):
        raw_prov = []
    items: List[Dict[str, Any]] = []
    for index, block in enumerate(document.blocks):
        raw = raw_prov[index] if index < len(raw_prov) else {}
        prov = dict(raw) if isinstance(raw, dict) else {}
        if not prov:
            prov = {
                "source": "code",
                "page": (
                    block.source.page
                    if getattr(block, "source", None) is not None
                    else None
                ),
                "kind": block.type,
            }
        items.append({"block": block, "prov": prov})
    return document, items


def _item_page(item: Dict[str, Any]) -> Optional[int]:
    block = item.get("block")
    if isinstance(block, PageBreakBlock):
        return None
    source = getattr(block, "source", None)
    page = getattr(source, "page", None)
    if page is not None:
        try:
            return int(page)
        except (TypeError, ValueError):
            return None
    prov_page = item.get("prov", {}).get("page")
    if prov_page is None:
        return None
    try:
        return int(prov_page)
    except (TypeError, ValueError):
        return None


def _block_bbox(block: Any) -> Optional[Tuple[float, float, float, float]]:
    source = getattr(block, "source", None)
    return _as_bbox(getattr(source, "bbox", None))


def _fact_reasons(
    fact: Dict[str, Any],
    *,
    borderless: set,
    nested: set,
    cross_page: set,
) -> List[str]:
    tid = str(fact.get("table_id") or "")
    reasons: List[str] = []
    if tid in nested:
        reasons.append("NESTED_TABLE")
    if tid in borderless:
        reasons.append("BORDERLESS_TABLE")
    if tid in cross_page:
        reasons.append("CROSS_PAGE_TABLE")
    if bool(fact.get("header_ambiguous")):
        reasons.append("HEADER_AMBIGUOUS")
    if int(fact.get("cell_images") or 0) > 0:
        reasons.append("CELL_IMAGE")
    return reasons


def _suspect_bbox(page_facts: Dict[str, Any]) -> Optional[List[float]]:
    evidence = page_facts.get("suspect_evidence") or {}
    boxes = [
        bbox
        for line in (evidence.get("lines") or [])
        for bbox in (_as_bbox(line.get("bbox")),)
        if bbox is not None
    ]
    if not boxes:
        return None
    return [
        round(min(item[0] for item in boxes), 2),
        round(min(item[1] for item in boxes), 2),
        round(max(item[2] for item in boxes), 2),
        round(max(item[3] for item in boxes), 2),
    ]


def _collect_targets(
    facts_data: Dict[str, Any],
    code_pages: set,
    result: PassResult,
) -> Tuple[List[Dict[str, Any]], Dict[Tuple[int, str], Dict[str, Any]]]:
    pages = {
        int(page.get("page")): page
        for page in (facts_data.get("pages") or [])
        if page.get("page") is not None
    }
    nested_pairs = facts_data.get("nested_pairs") or []
    inner_ids = {
        (int(pair.get("page")), str(pair.get("inner")))
        for pair in nested_pairs
        if pair.get("page") is not None
    }
    targets: List[Dict[str, Any]] = []
    for page_no in sorted(pages):
        page_facts = pages[page_no]
        borderless = {str(item) for item in (page_facts.get("borderless_table_ids") or [])}
        nested = {str(item) for item in (page_facts.get("nested_table_ids") or [])}
        cross_page = {str(item) for item in (page_facts.get("cross_page_table_ids") or [])}
        tables = list(page_facts.get("tables") or [])
        if page_no not in code_pages:
            for fact in tables:
                reasons = _fact_reasons(
                    fact,
                    borderless=borderless,
                    nested=nested,
                    cross_page=cross_page,
                )
                if not reasons:
                    continue
                table_id = str(fact.get("table_id") or "")
                result.skipped.append(
                    SkippedItem(
                        reason="B 类页表格由模型基线处理，v1 跳过",
                        category=reasons[0],
                        location=f"p{page_no} table:{table_id}",
                        detail={
                            "page": page_no,
                            "table_id": table_id,
                            "route": "model",
                        },
                    )
                )
            continue
        for fact in tables:
            table_id = str(fact.get("table_id") or "")
            if not table_id:
                continue
            if (page_no, table_id) in inner_ids:
                continue
            reasons = _fact_reasons(
                fact,
                borderless=borderless,
                nested=nested,
                cross_page=cross_page,
            )
            if not reasons:
                continue
            if not bool(fact.get("has_text", True)):
                result.skipped.append(
                    SkippedItem(
                        reason="表格无文字层，由整页视觉路径处理，v1 跳过",
                        category="TABLE_NO_TEXT",
                        location=f"p{page_no} table:{table_id}",
                        detail={"page": page_no, "table_id": table_id},
                    )
                )
                continue
            bbox = _as_bbox(fact.get("bbox"))
            if bbox is None:
                result.skipped.append(
                    SkippedItem(
                        reason="表格区域坐标无效，v1 跳过",
                        category=reasons[0],
                        location=f"p{page_no} table:{table_id}",
                        detail={"page": page_no, "table_id": table_id},
                    )
                )
                continue
            targets.append(
                {
                    "page": page_no,
                    "table_id": table_id,
                    "bbox": list(bbox),
                    "fact": fact,
                    "reasons": reasons,
                    "pseudo": False,
                }
            )
        if bool(page_facts.get("suspect_undetected_table")):
            bbox = _suspect_bbox(page_facts)
            if bbox is not None:
                table_id = f"suspect-p{page_no}-1"
                pseudo_fact = {
                    "page": page_no,
                    "table_id": table_id,
                    "bbox": bbox,
                    "strategy": "suspect",
                    "ruled": False,
                    "html": "",
                    "header_rows": 0,
                    "row_count": 0,
                    "col_count": 0,
                    "text_rows": 0,
                    "has_text": True,
                    "header_ambiguous": False,
                    "cell_images": 0,
                }
                targets.append(
                    {
                        "page": page_no,
                        "table_id": table_id,
                        "bbox": list(bbox),
                        "fact": pseudo_fact,
                        "reasons": ["SUSPECT_UNDETECTED_TABLE"],
                        "pseudo": True,
                    }
                )
    targets.sort(
        key=lambda item: (
            int(item["page"]),
            float(item["bbox"][1]),
            float(item["bbox"][0]),
        )
    )
    def _pair_maps() -> Dict[str, Dict[Tuple[int, str], Dict[str, Any]]]:
        by_a: Dict[Tuple[int, str], Dict[str, Any]] = {}
        by_b: Dict[Tuple[int, str], Dict[str, Any]] = {}
        for pair in facts_data.get("cross_page_pairs") or []:
            try:
                key_a = (int(pair.get("page_a")), str(pair.get("table_a")))
                key_b = (int(pair.get("page_b")), str(pair.get("table_b")))
            except (TypeError, ValueError):
                continue
            by_a[key_a] = pair
            by_b[key_b] = pair
        return {"a": by_a, "b": by_b}

    return targets, _pair_maps()


def _find_item_index(
    items: Sequence[Dict[str, Any]],
    page_no: int,
    table_id: str,
) -> Optional[int]:
    for index, item in enumerate(items):
        block = item.get("block")
        if not isinstance(block, TableBlock):
            continue
        prov = item.get("prov") or {}
        prov_page = prov.get("page")
        try:
            prov_page_int = int(prov_page) if prov_page is not None else None
        except (TypeError, ValueError):
            prov_page_int = None
        source_page = getattr(getattr(block, "source", None), "page", None)
        try:
            source_page_int = int(source_page) if source_page is not None else None
        except (TypeError, ValueError):
            source_page_int = None
        if str(prov.get("table_id") or "") == table_id and prov_page_int == page_no:
            return index
        if str(block.table_id or "") == table_id and source_page_int == page_no:
            return index
    return None


def _table_item_positions(
    items: Sequence[Dict[str, Any]]
) -> Dict[Tuple[int, str], int]:
    """(页码, table_id) -> 首个命中下标，等价于逐个调用 _find_item_index。"""
    positions: Dict[Tuple[int, str], int] = {}
    for index, item in enumerate(items):
        block = item.get("block")
        if not isinstance(block, TableBlock):
            continue
        prov = item.get("prov") or {}
        try:
            prov_page = int(prov.get("page")) if prov.get("page") is not None else None
        except (TypeError, ValueError):
            prov_page = None
        if prov_page is not None:
            positions.setdefault(
                (prov_page, str(prov.get("table_id") or "")), index
            )
        source = getattr(block, "source", None)
        try:
            source_page = (
                int(source.page) if getattr(source, "page", None) is not None
                else None
            )
        except (TypeError, ValueError):
            source_page = None
        if source_page is not None:
            positions.setdefault(
                (source_page, str(block.table_id or "")), index
            )
    return positions


def _table_item_bbox(
    item: Dict[str, Any],
) -> Optional[Tuple[float, float, float, float]]:
    block_bbox = _block_bbox(item.get("block"))
    if block_bbox is not None:
        return block_bbox
    prov = item.get("prov") or {}
    for key in ("bbox", "source_bbox"):
        bbox = _as_bbox(prov.get(key))
        if bbox is not None:
            return bbox
    return None


def _find_pair_item_index(
    items: Sequence[Dict[str, Any]],
    page_no: int,
    table_id: str,
    facts_by_page: Dict[int, Dict[str, Any]],
) -> Optional[int]:
    index = _find_item_index(items, page_no, table_id)
    if index is not None:
        return index
    page_facts = facts_by_page.get(page_no) or {}
    fact_tables = page_facts.get("tables") or []
    fact_bbox: Optional[Tuple[float, float, float, float]] = None
    for table in fact_tables:
        if str(table.get("table_id") or "") == table_id:
            fact_bbox = _as_bbox(table.get("bbox"))
            break
    page_indexes = [
        item_index
        for item_index, item in enumerate(items)
        if isinstance(item.get("block"), TableBlock)
        and _item_page(item) == page_no
    ]
    if fact_bbox is not None:
        scored: List[Tuple[float, int]] = []
        for item_index in page_indexes:
            bbox = _table_item_bbox(items[item_index])
            if bbox is None:
                continue
            ratio = max(
                _overlap_ratio(bbox, fact_bbox),
                _overlap_ratio(fact_bbox, bbox),
            )
            if (
                ratio >= 0.5
                or _center_in(bbox, fact_bbox, margin=8.0)
                or _center_in(fact_bbox, bbox, margin=8.0)
            ):
                scored.append((ratio, item_index))
        if scored:
            scored.sort(reverse=True)
            if len(scored) == 1 or scored[0][0] > scored[1][0] + 1e-6:
                return scored[0][1]
            return None
    if len(page_indexes) == 1 and len(fact_tables) <= 1:
        return page_indexes[0]
    return None


def _table_bottom_y(item: Dict[str, Any], fallback: float) -> float:
    bbox = _table_item_bbox(item)
    if bbox is not None:
        return float(bbox[3])
    return fallback


def _mineru_continued_pairs(
    items: Sequence[Dict[str, Any]],
    existing_pairs: Sequence[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """Build local cross-page pairs from MinerU continues_prev on adjacent original pages."""
    covered_b: set = set()
    covered_boundaries: set = set()
    for pair in existing_pairs or []:
        try:
            page_a = int(pair.get("page_a"))
            page_b = int(pair.get("page_b"))
        except (TypeError, ValueError):
            continue
        covered_boundaries.add((page_a, page_b))
        if pair.get("table_b") is not None:
            covered_b.add((page_b, str(pair.get("table_b"))))

    page_tables: Dict[int, List[int]] = {}
    for index, item in enumerate(items):
        if not isinstance(item.get("block"), TableBlock):
            continue
        page = _item_page(item)
        if page is not None:
            page_tables.setdefault(page, []).append(index)
    positions = _table_item_positions(items)

    derived: List[Dict[str, Any]] = []
    for b_idx, item in enumerate(items):
        block_b = item.get("block")
        if not isinstance(block_b, TableBlock):
            continue
        prov_b = item.get("prov") or {}
        if prov_b.get("continues_prev") is not True:
            continue
        page_b = _item_page(item)
        if page_b is None or page_b <= 1:
            continue
        prev_original = prov_b.get("prev_page_original")
        if prev_original is not None:
            try:
                page_a = int(prev_original)
            except (TypeError, ValueError):
                continue
            if page_b != page_a + 1:
                continue
        else:
            page_a = page_b - 1
        if (page_b, str(prov_b.get("table_id") or block_b.table_id or "")) in covered_b:
            continue
        if (page_a, page_b) in covered_boundaries:
            continue
        candidates = [idx for idx in page_tables.get(page_a, []) if idx < b_idx]
        if not candidates:
            continue
        a_idx = max(
            candidates,
            key=lambda idx: (
                _table_bottom_y(items[idx], float(idx)),
                idx,
            ),
        )
        prov_a = items[a_idx].get("prov") or {}
        block_a = items[a_idx]["block"]
        table_a = str(prov_a.get("table_id") or block_a.table_id or "")
        table_b = str(prov_b.get("table_id") or block_b.table_id or "")
        if not table_a or not table_b:
            continue
        if positions.get((page_a, table_a)) is None:
            continue
        derived.append(
            {
                "page_a": page_a,
                "table_a": table_a,
                "page_b": page_b,
                "table_b": table_b,
                "source": "mineru_continues_prev",
            }
        )
        covered_b.add((page_b, table_b))
        covered_boundaries.add((page_a, page_b))
    return derived


def _heading_path_for_target(
    items: Sequence[Dict[str, Any]],
    page_no: int,
    bbox: Sequence[float],
    existing_idx: Optional[int] = None,
) -> List[str]:
    stack: Dict[int, str] = {}
    for index, item in enumerate(items):
        if existing_idx is not None and index >= existing_idx:
            break
        block = item.get("block")
        if isinstance(block, PageBreakBlock):
            continue
        block_page = _item_page(item)
        if block_page is None:
            continue
        if block_page > page_no:
            break
        if block_page == page_no:
            block_bbox = _block_bbox(block)
            if block_bbox is not None and block_bbox[1] >= bbox[1]:
                break
        if isinstance(block, HeadingBlock):
            level = max(1, int(block.level or 1))
            stack = {
                key: value for key, value in stack.items() if key < level
            }
            text = " ".join((block.text or "").split())
            if text:
                stack[level] = text
    return [stack[key] for key in sorted(stack) if stack[key]]


def _table_context_from_block(block: TableBlock) -> Optional[Dict[str, Any]]:
    try:
        root, node = parse_table_dom(
            block.html, header_rows=max(0, int(block.header_rows or 0))
        )
        rows = top_rows(root)
        header_count = max(1, int(block.header_rows or 0))
        header_rows = rows[:header_count]
        header_html = "".join(
            lxml_html.tostring(row, encoding="unicode") for row in header_rows
        )
        signature = " | ".join(
            " ".join("".join(row.itertext()).split())
            for row in header_rows
        )
        last_row_html = (
            lxml_html.tostring(rows[-1], encoding="unicode")
            if rows
            else ""
        )
        grid = layout_grid(node)
        return {
            "table_id": block.table_id,
            "column_count": grid.n_cols,
            "data_rows": max(0, len(rows) - header_count),
            "signature": signature[:160],
            "header_html": header_html,
            "last_row_html": last_row_html,
        }
    except Exception:
        return None


def _prompt_image_candidates(
    page_facts: Dict[str, Any], bbox: Sequence[float]
) -> List[Any]:
    result: List[Any] = []
    for raw in page_facts.get("images") or []:
        candidate_bbox = _as_bbox(raw.get("bbox"))
        if candidate_bbox is None:
            continue
        if not _center_in(candidate_bbox, bbox, margin=1.0):
            continue
        image_id = str(raw.get("image_id") or "")
        if not image_id:
            continue
        result.append(
            SimpleNamespace(image_id=image_id, bbox=list(candidate_bbox))
        )
    return result


def _crop_cell_images(
    pdf_page: pymupdf.Page,
    page_no: int,
    bbox: Sequence[float],
    page_facts: Dict[str, Any],
    table_token: str,
    layout: OutputLayout,
    dpi: int,
    warnings: List[IRWarning],
) -> Tuple[Dict[str, str], Dict[str, str]]:
    local_paths: Dict[str, str] = {}
    rel_paths: Dict[str, str] = {}
    for raw in page_facts.get("images") or []:
        candidate_bbox = _as_bbox(raw.get("bbox"))
        image_id = str(raw.get("image_id") or "")
        if candidate_bbox is None or not image_id:
            continue
        if not _center_in(candidate_bbox, bbox, margin=1.0):
            continue
        filename = (
            f"p{page_no}-{table_token}-cell-"
            f"{_safe_token(image_id)}.png"
        )
        image_path = layout.images_dir / filename
        if not _render_clip(pdf_page, candidate_bbox, image_path, dpi):
            warnings.append(
                IRWarning(
                    page=page_no,
                    code="TABLE_CELL_IMAGE_CROP_FAILED",
                    message=f"表格 {table_token} 单元格图片 {image_id} 裁图失败，已跳过",
                )
            )
            continue
        local_paths[image_id] = str(image_path.resolve())
        rel_paths[image_id] = layout.relpath(image_path)
    return local_paths, rel_paths


def _fallback_rows(
    pdf_page: pymupdf.Page,
    fact: Dict[str, Any],
    bbox: Sequence[float],
) -> List[List[str]]:
    strategies: List[str] = []
    raw_strategy = str(fact.get("strategy") or "")
    if raw_strategy in ("lines", "text"):
        strategies.append(raw_strategy)
    for strategy in ("text", "lines"):
        if strategy not in strategies:
            strategies.append(strategy)
    target = pymupdf.Rect(bbox)
    best = None
    best_score = 0.0
    for strategy in strategies:
        try:
            finder = pdf_page.find_tables(strategy=strategy)
        except Exception:
            continue
        for table in getattr(finder, "tables", None) or []:
            try:
                raw_bbox = _display_bbox(pdf_page, table.bbox)
            except Exception:
                continue
            table_bbox = _as_bbox(raw_bbox)
            if table_bbox is None:
                continue
            rect = pymupdf.Rect(table_bbox)
            score = max(
                _overlap_ratio(table_bbox, bbox),
                _overlap_ratio(bbox, table_bbox),
            )
            if _center_in(table_bbox, bbox, margin=2.0):
                score = max(score, 0.6)
            if score > best_score:
                best = table
                best_score = score
        if best is not None and best_score >= 0.5:
            break
    if best is None or best_score < 0.5:
        return []
    try:
        raw_rows = best.extract() or []
    except Exception:
        return []
    rows = [
        [
            " ".join(str(cell).split()) if cell is not None else ""
            for cell in row
        ]
        for row in raw_rows
    ]
    return [row for row in rows if any(cell for cell in row)]


def _request_table(
    client: Any,
    image_path: Path,
    prompt: str,
    table_id: str,
    stats: ModelCallStats,
) -> Tuple[Optional[TableResult], str]:
    stats.calls += 1
    started = time.perf_counter()
    try:
        raw = client.analyze_image(Path(image_path), prompt)
    except Exception as exc:
        stats.failures += 1
        stats.duration_seconds += time.perf_counter() - started
        return None, f"模型调用失败: {type(exc).__name__}: {exc}"
    stats.duration_seconds += time.perf_counter() - started
    raw_text = "" if raw is None else str(raw)
    try:
        return parse_table_result(raw_text, expected_table_id=table_id), ""
    except Exception as exc:
        stats.failures += 1
        parse_error = str(exc)
    repair = getattr(client, "complete_text", None)
    if not callable(repair):
        return None, f"表格 JSON 校验失败: {parse_error}"
    repair_prompt = build_repair_prompt(raw_text, parse_error)
    stats.calls += 1
    started = time.perf_counter()
    try:
        repaired = repair(repair_prompt)
    except Exception as exc:
        stats.failures += 1
        stats.duration_seconds += time.perf_counter() - started
        return None, (
            f"表格 JSON 校验失败: {parse_error}；修复调用失败: "
            f"{type(exc).__name__}: {exc}"
        )
    stats.duration_seconds += time.perf_counter() - started
    try:
        return (
            parse_table_result(
                "" if repaired is None else str(repaired),
                expected_table_id=table_id,
            ),
            "",
        )
    except Exception as exc:
        stats.failures += 1
        return None, (
            f"表格 JSON 校验失败: {parse_error}；修复后仍失败: {exc}"
        )


def _remove_block_indexes(
    items: List[Dict[str, Any]], indexes: Sequence[int]
) -> None:
    for index in sorted(set(indexes), reverse=True):
        if 0 <= index < len(items):
            del items[index]


def _remove_overlapping_page_blocks(
    items: List[Dict[str, Any]],
    page_no: int,
    bbox: Sequence[float],
    *,
    keep_index: Optional[int] = None,
) -> List[Any]:
    targets: List[int] = []
    for index, item in enumerate(items):
        if keep_index is not None and index == keep_index:
            continue
        block = item.get("block")
        if isinstance(block, (TableBlock, PageBreakBlock)):
            continue
        if _item_page(item) != page_no:
            continue
        block_bbox = _block_bbox(block)
        if block_bbox is None:
            continue
        if _center_in(block_bbox, bbox, margin=1.0) or _overlap_ratio(
            block_bbox, bbox
        ) >= 0.5:
            targets.append(index)
    removed = [items[index]["block"] for index in targets]
    _remove_block_indexes(items, targets)
    return removed


def _remove_contained_tables(
    items: List[Dict[str, Any]],
    page_no: int,
    bbox: Sequence[float],
    keep_index: Optional[int] = None,
) -> List[Any]:
    targets: List[int] = []
    for index, item in enumerate(items):
        if keep_index is not None and index == keep_index:
            continue
        block = item.get("block")
        if not isinstance(block, TableBlock):
            continue
        if _item_page(item) != page_no:
            continue
        block_bbox = _block_bbox(block)
        if block_bbox is None:
            continue
        if _bbox_contains(bbox, block_bbox):
            targets.append(index)
    removed = [items[index]["block"] for index in targets]
    _remove_block_indexes(items, targets)
    return removed


def _insert_item_for_page(
    items: List[Dict[str, Any]],
    item: Dict[str, Any],
    page_no: int,
    bbox: Sequence[float],
) -> int:
    page_indexes = [
        index
        for index, existing in enumerate(items)
        if _item_page(existing) == page_no
    ]
    if page_indexes:
        insert_at = None
        for index in page_indexes:
            existing_bbox = _block_bbox(items[index]["block"])
            if existing_bbox is not None and existing_bbox[1] > bbox[1]:
                insert_at = index
                break
        if insert_at is None:
            insert_at = page_indexes[-1] + 1
        items.insert(insert_at, item)
        return insert_at
    if page_no <= 1:
        items.insert(0, item)
        return 0
    seen = 0
    for index, existing in enumerate(items):
        if isinstance(existing["block"], PageBreakBlock):
            seen += 1
            if seen == page_no - 1:
                items.insert(index + 1, item)
                return index + 1
    items.append(item)
    return len(items) - 1


def _append_warning(
    warnings: List[IRWarning],
    warning: IRWarning,
) -> None:
    key = (warning.page, warning.code, warning.message)
    for existing in warnings:
        if (existing.page, existing.code, existing.message) == key:
            return
    warnings.append(warning)


def _claim_issue_categories(
    ctx: PassContext,
    categories: Sequence[str],
    consumed: List[Dict[str, Any]],
    seen: set,
) -> None:
    wanted = set(categories)
    if not wanted:
        return
    for issue in ctx.issues.problems():
        if issue.category not in wanted:
            continue
        key = (
            issue.category,
            issue.location,
            issue.detail,
            id(issue),
        )
        if key in seen:
            continue
        seen.add(key)
        consumed.append(copy.deepcopy(issue.to_dict()))


def _failure_categories(reasons: Sequence[str]) -> List[str]:
    categories: List[str] = []
    mapping = {
        "NESTED_TABLE": "nested_table",
        "CROSS_PAGE_TABLE": "cross_page_table",
        "BORDERLESS_TABLE": "unruled_table",
        "SUSPECT_UNDETECTED_TABLE": "unruled_table",
    }
    for reason in reasons:
        category = mapping.get(reason)
        if category and category not in categories:
            categories.append(category)
    return categories


class PdfTablePass(BasePass):
    """v1 模型表格趟：A 页模型表格区域裁剪识别、校验、回退与跨页合并。"""

    name = "table"
    version_id = "v1"

    def enabled(self, issues: Any, config: Any) -> bool:
        return bool(getattr(config, "enable_tables", False))

    def run(self, ctx: PassContext) -> PassResult:
        result = PassResult()
        config = ctx.config if ctx.config is not None else PdfSolverConfig()
        if not bool(getattr(config, "enable_tables", False)):
            result.skipped.append(
                SkippedItem(
                    reason="表格处理总开关未启用（enable_tables=false）",
                    category="table",
                )
            )
            return result

        facts_data = _load_facts_data(ctx)
        code_pages = _code_pages(ctx, facts_data)
        document, items = _load_items(ctx)
        target_reports: List[Dict[str, Any]] = []
        warnings: List[IRWarning] = []
        if document is None:
            result.unresolved.append(
                SkippedItem(
                    reason="缺少基线 document.json，无法执行 v1 表格趟",
                    category="table",
                )
            )
            result.extra["table_pass"] = {
                "targets": 0,
                "processed": 0,
                "fallbacks": 0,
                "merged_pairs": 0,
                "merge_executed": False,
                "tables": [],
                "warnings": [],
            }
            return result

        targets, pair_maps = _collect_targets(
            facts_data, code_pages, result
        )
        by_a = pair_maps.get("a") or {}
        by_b = pair_maps.get("b") or {}
        facts_by_page = {
            int(page.get("page")): page
            for page in (facts_data.get("pages") or [])
            if page.get("page") is not None
        }
        cross_pairs_raw = list(facts_data.get("cross_page_pairs") or [])
        cross_pairs_raw.extend(
            _mineru_continued_pairs(items, cross_pairs_raw)
        )
        if not targets and not cross_pairs_raw:
            result.notes.append("无需要 v1 处理的模型表格区域或跨页续表，保留 v0")
            result.extra["table_pass"] = {
                "targets": 0,
                "processed": 0,
                "fallbacks": 0,
                "merged_pairs": 0,
                "merge_executed": False,
                "tables": [],
                "warnings": [],
            }
            return result

        client = ctx.model_client
        client_available = client is not None and callable(
            getattr(client, "analyze_image", None)
        )
        process_targets = list(targets)
        if not client_available:
            for target in targets:
                result.skipped.append(
                    SkippedItem(
                        reason="模型客户端未提供或不可用，v1 跳过表格识别",
                        category=target["reasons"][0],
                        location=(
                            f"p{target['page']} table:{target['table_id']}"
                        ),
                        detail={
                            "page": target["page"],
                            "table_id": target["table_id"],
                        },
                    )
                )
            result.notes.append("模型客户端未提供，未执行 v1 表格识别")
            process_targets = []
            if not cross_pairs_raw:
                result.extra["table_pass"] = {
                    "targets": len(targets),
                    "processed": 0,
                    "fallbacks": 0,
                    "merged_pairs": 0,
                    "merge_executed": False,
                    "tables": [],
                    "warnings": [],
                }
                return result

        stats = result.model_calls
        touched = False
        recognized_blocks: Dict[Tuple[int, str], TableBlock] = {}
        model_keys: set = set()
        available_keys: set = set()
        fallback_count = 0
        consumed_seen: set = set()
        per_page_index: Dict[int, int] = {}

        pdf = pymupdf.open(str(Path(ctx.source_docx)))
        try:
            for target in process_targets:
                page_no = int(target["page"])
                table_id = str(target["table_id"])
                bbox = list(target["bbox"])
                fact = target["fact"]
                reasons = list(target["reasons"])
                location = f"p{page_no} table:{table_id}"
                per_page_index[page_no] = per_page_index.get(page_no, 0) + 1
                local_index = per_page_index[page_no]
                pdf_page = pdf[page_no - 1]
                existing_idx = _find_item_index(items, page_no, table_id)
                pair_a = by_a.get((page_no, table_id))
                pair_b = by_b.get((page_no, table_id))
                continues = bool(pair_a)
                continued = bool(pair_b)
                previous_table = None
                if continued and pair_b is not None:
                    base_key = (
                        int(pair_b.get("page_a")),
                        str(pair_b.get("table_a")),
                    )
                    base_block = recognized_blocks.get(base_key)
                    if base_block is None:
                        base_idx = _find_item_index(
                            items, base_key[0], base_key[1]
                        )
                        if base_idx is not None and isinstance(
                            items[base_idx]["block"], TableBlock
                        ):
                            base_block = items[base_idx]["block"]
                    if isinstance(base_block, TableBlock):
                        previous_table = _table_context_from_block(base_block)

                heading_path = _heading_path_for_target(
                    items, page_no, bbox, existing_idx
                )
                clue: Optional[int] = None
                if "HEADER_AMBIGUOUS" not in reasons:
                    raw_header_rows = fact.get("header_rows")
                    try:
                        parsed_rows = int(raw_header_rows)
                    except (TypeError, ValueError):
                        parsed_rows = 0
                    if parsed_rows > 0:
                        clue = min(parsed_rows, 10)
                prompt = build_table_prompt(
                    page_no=page_no,
                    table_id=table_id,
                    index=local_index,
                    heading_path=heading_path,
                    caption_hint=None,
                    header_rows=clue,
                    continued_from_previous=continued,
                    continues_following_page=continues,
                    ended_with_partial_row=None,
                    previous_table=previous_table,
                    image_candidates=_prompt_image_candidates(
                        facts_by_page.get(page_no) or {}, bbox
                    ),
                    cropped=True,
                )
                token = _safe_token(table_id)
                crop_path = ctx.layout.images_dir / f"p{page_no}-{token}.png"
                cropped = _render_clip(
                    pdf_page,
                    bbox,
                    crop_path,
                    int(getattr(config, "image_dpi", 150)),
                    padding=TABLE_CROP_PADDING_PT,
                )
                image_path = crop_path
                if not cropped:
                    full_path = (
                        ctx.layout.images_dir
                        / f"p{page_no}-{token}-full.png"
                    )
                    if _render_page(
                        pdf_page,
                        full_path,
                        int(getattr(config, "image_dpi", 150)),
                    ):
                        image_path = full_path
                        cropped = False
                        prompt = build_table_prompt(
                            page_no=page_no,
                            table_id=table_id,
                            index=local_index,
                            heading_path=heading_path,
                            caption_hint=None,
                            header_rows=clue,
                            continued_from_previous=continued,
                            continues_following_page=continues,
                            ended_with_partial_row=None,
                            previous_table=previous_table,
                            image_candidates=_prompt_image_candidates(
                                facts_by_page.get(page_no) or {}, bbox
                            ),
                            cropped=False,
                        )
                    else:
                        warning = IRWarning(
                            page=page_no,
                            code="TABLE_CROP_FAILED",
                            message=(
                                f"表格 {table_id} 裁图失败，无法调用模型识别"
                            ),
                        )
                        _append_warning(warnings, warning)
                        result.unresolved.append(
                            SkippedItem(
                                reason=f"表格 {table_id} 裁图失败，保留 v0 内容",
                                category=reasons[0],
                                location=location,
                                detail={
                                    "page": page_no,
                                    "table_id": table_id,
                                },
                            )
                        )
                        target_reports.append(
                            {
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "status": "crop_failed",
                            }
                        )
                        continue

                parsed, error = _request_table(
                    client,
                    image_path,
                    prompt,
                    table_id,
                    stats,
                )
                normalized_html = ""
                header_rows = 0
                caption: Optional[str] = None
                ended_partial: Optional[bool] = None
                html_warnings: List[Tuple[str, str]] = []
                parse_error = error
                if parsed is not None:
                    try:
                        normalized_html, node = analyze_table_html(
                            parsed.html, header_rows=clue
                        )
                        if not node.rows:
                            raise TableParseError(
                                "模型表格 HTML 没有有效行"
                            )
                        grid = layout_grid(node)
                        if grid.n_cols <= 0:
                            raise TableParseError(
                                "模型表格 HTML 列数为 0"
                            )
                        header_rows_raw = parsed.header_rows
                        if header_rows_raw is None:
                            header_rows_raw = (
                                clue
                                if clue is not None
                                else (
                                    1
                                    if len(node.rows) > 1
                                    else 0
                                )
                            )
                        header_rows = max(
                            0,
                            min(
                                int(header_rows_raw),
                                10,
                                len(node.rows),
                            ),
                        )
                        caption = (
                            parsed.caption.strip()
                            if parsed.caption
                            else None
                        )
                        ended_partial = parsed.ended_with_partial_row
                        html_warnings = list(node.warnings or [])
                    except Exception as exc:
                        stats.failures += 1
                        parse_error = (
                            f"表格 HTML 校验失败: {type(exc).__name__}: {exc}"
                        )
                        parsed = None
                if parsed is None:
                    warning = IRWarning(
                        page=page_no,
                        code="TABLE_MODEL_FAILED",
                        message=(
                            f"表格 {table_id} 模型识别失败，"
                            f"保留代码基线并记录未解决：{parse_error}"
                        ),
                    )
                    _append_warning(warnings, warning)
                    if existing_idx is not None:
                        result.unresolved.append(
                            SkippedItem(
                                reason=(
                                    f"表格 {table_id} 模型识别失败，保留代码基线: "
                                    f"{parse_error}"
                                ),
                                category=reasons[0],
                                location=location,
                                detail={
                                    "page": page_no,
                                    "table_id": table_id,
                                },
                            )
                        )
                        target_reports.append(
                            {
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "status": "failed_keep_code",
                                "error": parse_error,
                            }
                        )
                        touched = True
                        continue
                    rows = _fallback_rows(pdf_page, fact, bbox)
                    fallback_html = ""
                    fallback_header_rows = 0
                    if rows:
                        try:
                            fallback_html, fallback_header_rows = _table_html(
                                rows
                            )
                            fallback_html, fallback_node = analyze_table_html(
                                fallback_html,
                                header_rows=fallback_header_rows,
                            )
                            if not fallback_node.rows:
                                fallback_html = ""
                        except Exception:
                            fallback_html = ""
                    if not fallback_html:
                        result.unresolved.append(
                            SkippedItem(
                                reason=(
                                    f"表格 {table_id} 模型识别失败且代码"
                                    f"回退无可用文本表: {parse_error}"
                                ),
                                category=reasons[0],
                                location=location,
                                detail={
                                    "page": page_no,
                                    "table_id": table_id,
                                },
                            )
                        )
                        target_reports.append(
                            {
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "status": "failed_no_fallback",
                                "error": parse_error,
                            }
                        )
                        continue
                    fallback_prov = {
                        "source": "code",
                        "page": page_no,
                        "table_id": table_id,
                        "block_table_id": table_id,
                        "kind": "table",
                        "table_pass": "v1_fallback",
                        "fallback": True,
                        "fallback_reason": parse_error,
                        "trigger_reasons": reasons,
                        "header_rows": fallback_header_rows,
                        "continued_from_previous": continued,
                        "continues_following_page": continues,
                        "merged_table_ids": [table_id],
                        "merged_pages": [page_no],
                        "html_chars": len(fallback_html),
                    }
                    fallback_block = TableBlock(
                        type="table",
                        table_id=table_id,
                        html=fallback_html,
                        caption=caption,
                        header_rows=max(0, min(10, int(fallback_header_rows))),
                        continued_from_previous=continued,
                        continues_following_page=continues,
                        ended_with_partial_row=False,
                        source=SourceRef(
                            page=page_no,
                            block_ids=[table_id],
                            bbox=[round(float(value), 2) for value in bbox],
                        ),
                    )
                    removed = _remove_overlapping_page_blocks(
                        items, page_no, bbox
                    )
                    _insert_item_for_page(
                        items,
                        {"block": fallback_block, "prov": fallback_prov},
                        page_no,
                        bbox,
                    )
                    _append_warning(
                        warnings,
                        IRWarning(
                            page=page_no,
                            code="TABLE_FALLBACK_CODE_TEXT",
                            message=(
                                f"表格 {table_id} 模型识别失败，已回退为"
                                "代码纯文本表格（无合并单元格）"
                            ),
                        ),
                    )
                    result.mutations.append(
                        Mutation(
                            action="insert_table_fallback",
                            location=location,
                            category="unruled_table",
                            before={
                                "removed_blocks": len(removed),
                            },
                            after={
                                "table_id": table_id,
                                "rows": len(rows),
                                "header_rows": fallback_header_rows,
                            },
                            provenance={
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "error": parse_error,
                            },
                        )
                    )
                    fallback_count += 1
                    touched = True
                    available_keys.add((page_no, table_id))
                    recognized_blocks[(page_no, table_id)] = fallback_block
                    target_reports.append(
                        {
                            "page": page_no,
                            "table_id": table_id,
                            "reasons": reasons,
                            "status": "fallback_code_text",
                            "error": parse_error,
                        }
                    )
                    continue

                for code, message in html_warnings:
                    _append_warning(
                        warnings,
                        IRWarning(page=page_no, code=code, message=message),
                    )
                page_facts = facts_by_page.get(page_no) or {}
                cell_images, cell_image_rels = _crop_cell_images(
                    pdf_page,
                    page_no,
                    bbox,
                    page_facts,
                    token,
                    ctx.layout,
                    int(getattr(config, "image_dpi", 150)),
                    warnings,
                )
                old_block = (
                    items[existing_idx]["block"]
                    if existing_idx is not None
                    and isinstance(items[existing_idx]["block"], TableBlock)
                    else None
                )
                block_table_id = (
                    old_block.table_id if old_block is not None else table_id
                ) or table_id
                block_caption = (
                    caption
                    if caption
                    else (old_block.caption if old_block is not None else None)
                )
                block_ended = (
                    bool(ended_partial)
                    if ended_partial is not None
                    else (
                        bool(old_block.ended_with_partial_row)
                        if old_block is not None
                        else False
                    )
                )
                source_block_ids = (
                    list(old_block.source.block_ids)
                    if old_block is not None
                    and old_block.source is not None
                    else [table_id]
                )
                new_block = TableBlock(
                    type="table",
                    table_id=block_table_id,
                    html=normalized_html,
                    caption=block_caption,
                    header_rows=header_rows,
                    repeat_header_rows=None,
                    continued_from_previous=continued,
                    continues_following_page=continues,
                    ended_with_partial_row=block_ended,
                    images=cell_images,
                    source=SourceRef(
                        page=page_no,
                        block_ids=source_block_ids,
                        bbox=[round(float(value), 2) for value in bbox],
                    ),
                )
                provenance = {
                    "source": "model",
                    "page": page_no,
                    "table_id": table_id,
                    "block_table_id": block_table_id,
                    "kind": "table",
                    "strategy": fact.get("strategy", ""),
                    "ruled": bool(fact.get("ruled", False)),
                    "baseline_header_ambiguous": bool(
                        fact.get("header_ambiguous", False)
                    ),
                    "header_ambiguous": False,
                    "table_pass": "v1",
                    "model_table": True,
                    "trigger_reasons": reasons,
                    "header_rows": header_rows,
                    "model_header_rows": parsed.header_rows,
                    "continued_from_previous": continued,
                    "continues_following_page": continues,
                    "ended_with_partial_row": block_ended,
                    "html_chars": len(normalized_html),
                    "crop_asset": ctx.layout.relpath(image_path),
                    "cropped": bool(cropped),
                    "cell_images": cell_image_rels,
                    "html_warnings": [
                        {"code": code, "message": message}
                        for code, message in html_warnings
                    ],
                    "merged_table_ids": [table_id],
                    "merged_pages": [page_no],
                }
                if existing_idx is not None and old_block is not None:
                    old_prov = dict(items[existing_idx]["prov"])
                    provenance["baseline_source"] = old_prov.get(
                        "source", "code"
                    )
                    before_info = {
                        "table_id": old_block.table_id,
                        "source": old_prov.get("source", "code"),
                        "html_chars": len(old_block.html or ""),
                        "header_rows": old_block.header_rows,
                        "header_ambiguous": bool(
                            old_prov.get("header_ambiguous", False)
                        ),
                    }
                    items[existing_idx]["block"] = new_block
                    items[existing_idx]["prov"] = provenance
                    removed_nested = []
                    if "NESTED_TABLE" in reasons:
                        removed_nested = _remove_contained_tables(
                            items, page_no, bbox, keep_index=existing_idx
                        )
                    result.mutations.append(
                        Mutation(
                            action="replace_table",
                            location=location,
                            category=reasons[0],
                            before=before_info,
                            after={
                                "table_id": new_block.table_id,
                                "source": "model",
                                "html_chars": len(new_block.html),
                                "header_rows": header_rows,
                                "removed_nested_tables": len(removed_nested),
                            },
                            provenance={
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "crop_asset": provenance["crop_asset"],
                                "model_header_rows": parsed.header_rows,
                            },
                        )
                    )
                else:
                    removed = _remove_overlapping_page_blocks(
                        items, page_no, bbox
                    )
                    _insert_item_for_page(
                        items,
                        {"block": new_block, "prov": provenance},
                        page_no,
                        bbox,
                    )
                    result.mutations.append(
                        Mutation(
                            action="insert_table",
                            location=location,
                            category=reasons[0],
                            before={"removed_blocks": len(removed)},
                            after={
                                "table_id": new_block.table_id,
                                "source": "model",
                                "html_chars": len(new_block.html),
                                "header_rows": header_rows,
                            },
                            provenance={
                                "page": page_no,
                                "table_id": table_id,
                                "reasons": reasons,
                                "crop_asset": provenance["crop_asset"],
                            },
                        )
                    )
                available_keys.add((page_no, table_id))
                model_keys.add((page_no, table_id))
                recognized_blocks[(page_no, table_id)] = new_block
                touched = True
                _claim_issue_categories(
                    ctx,
                    _failure_categories(reasons),
                    result.issues_consumed,
                    consumed_seen,
                )
                target_reports.append(
                    {
                        "page": page_no,
                        "table_id": table_id,
                        "reasons": reasons,
                        "status": "model",
                        "header_rows": header_rows,
                        "model_header_rows": parsed.header_rows,
                        "crop_asset": provenance["crop_asset"],
                        "cropped": bool(cropped),
                        "html_chars": len(normalized_html),
                    }
                )
        finally:
            pdf.close()

        extra_pairs = _mineru_continued_pairs(items, cross_pairs_raw)
        if extra_pairs:
            cross_pairs_raw = list(cross_pairs_raw) + extra_pairs
        merged_count = 0
        merged_alias: Dict[Tuple[int, str], Tuple[int, str]] = {}
        for pair in cross_pairs_raw:
            try:
                key_a = (int(pair.get("page_a")), str(pair.get("table_a")))
                key_b = (int(pair.get("page_b")), str(pair.get("table_b")))
            except (TypeError, ValueError):
                continue
            base_key = merged_alias.get(key_a, key_a)
            base_idx = _find_pair_item_index(
                items, base_key[0], base_key[1], facts_by_page
            )
            b_idx = _find_pair_item_index(
                items, key_b[0], key_b[1], facts_by_page
            )
            if base_idx is None or b_idx is None or base_idx >= b_idx:
                continue
            between = items[base_idx + 1 : b_idx]
            if any(
                not isinstance(item["block"], PageBreakBlock)
                for item in between
            ):
                _append_warning(
                    warnings,
                    IRWarning(
                        page=key_b[0],
                        code="TABLE_MERGE_BLOCKED",
                        message=(
                            f"跨页表 {key_a[1]} 与 {key_b[1]} 之间存在其他内容块，"
                            "未合并"
                        ),
                    ),
                )
                result.unresolved.append(
                    SkippedItem(
                        reason=(
                            f"跨页表 {key_a[1]} 与 {key_b[1]} 之间存在其他"
                            "内容块，未合并"
                        ),
                        category="cross_page_table",
                        location=f"p{key_b[0]} table:{key_b[1]}",
                        detail={
                            "page_a": key_a[0],
                            "table_a": key_a[1],
                            "page_b": key_b[0],
                            "table_b": key_b[1],
                        },
                    )
                )
                continue
            block_a = items[base_idx]["block"]
            block_b = items[b_idx]["block"]
            if not isinstance(block_a, TableBlock) or not isinstance(
                block_b, TableBlock
            ):
                continue
            copy_a = copy.deepcopy(block_a)
            copy_b = copy.deepcopy(block_b)
            copy_a.continues_following_page = True
            copy_b.continued_from_previous = True
            copy_b.table_id = copy_a.table_id or copy_b.table_id
            merge_warnings: List[IRWarning] = []
            try:
                merged_blocks = merge_cross_page_tables(
                    [copy_a, copy_b], merge_warnings
                )
            except Exception:
                merged_blocks = []
            for warning in merge_warnings:
                _append_warning(warnings, warning)
            if len(merged_blocks) != 1 or not isinstance(
                merged_blocks[0], TableBlock
            ):
                _append_warning(
                    warnings,
                    IRWarning(
                        page=key_b[0],
                        code="TABLE_MERGE_FAILED",
                        message=(
                            f"跨页表 {key_a[1]} 与 {key_b[1]} 未能合并，"
                            "已保留为独立表格"
                        ),
                    ),
                )
                result.unresolved.append(
                    SkippedItem(
                        reason=(
                            f"跨页表 {key_a[1]} 与 {key_b[1]} 未能合并，"
                            "已保留为独立表格"
                        ),
                        category="cross_page_table",
                        location=f"p{key_b[0]} table:{key_b[1]}",
                        detail={
                            "page_a": key_a[0],
                            "table_a": key_a[1],
                            "page_b": key_b[0],
                            "table_b": key_b[1],
                        },
                    )
                )
                continue
            merged_block = merged_blocks[0]
            prov_a = dict(items[base_idx]["prov"])
            prov_b = dict(items[b_idx]["prov"])
            merged_ids = list(prov_a.get("merged_table_ids") or [base_key[1]])
            for item_id in prov_b.get("merged_table_ids") or [key_b[1]]:
                if item_id not in merged_ids:
                    merged_ids.append(item_id)
            merged_pages = list(prov_a.get("merged_pages") or [base_key[0]])
            for page_value in prov_b.get("merged_pages") or [key_b[0]]:
                if page_value not in merged_pages:
                    merged_pages.append(page_value)
            source_a = str(prov_a.get("source") or "code")
            source_b = str(prov_b.get("source") or "code")
            merged_sources = list(prov_a.get("merged_sources") or [source_a])
            if source_b not in merged_sources:
                merged_sources.append(source_b)
            prov_a.update(
                {
                    "source": source_a,
                    "page": base_key[0],
                    "table_id": base_key[1],
                    "block_table_id": merged_block.table_id,
                    "table_pass": "v1",
                    "model_table": bool(
                        prov_a.get("model_table")
                        or prov_b.get("model_table")
                        or source_a == "model"
                        or source_b == "model"
                    ),
                    "merged_sources": merged_sources,
                    "merged_table_ids": merged_ids,
                    "merged_pages": merged_pages,
                    "merged_from": merged_ids,
                    "merged_from_table_ids": merged_ids,
                    "merged_from_pages": merged_pages,
                    "merged": True,
                    "continued_from_previous": bool(
                        merged_block.continued_from_previous
                    ),
                    "continues_following_page": bool(
                        merged_block.continues_following_page
                    ),
                    "ended_with_partial_row": bool(
                        merged_block.ended_with_partial_row
                    ),
                    "html_chars": len(merged_block.html or ""),
                }
            )
            items[base_idx]["block"] = merged_block
            items[base_idx]["prov"] = prov_a
            for remove_index in range(b_idx, base_idx, -1):
                del items[remove_index]
            merged_alias[key_b] = base_key
            merged_count += 1
            touched = True
            _claim_issue_categories(
                ctx,
                ["cross_page_table"],
                result.issues_consumed,
                consumed_seen,
            )
            result.mutations.append(
                Mutation(
                    action="merge_table",
                    location=f"p{key_b[0]} table:{key_b[1]}",
                    category="cross_page_table",
                    before={
                        "base_table_id": key_a[1],
                        "following_table_id": key_b[1],
                    },
                    after={
                        "table_id": merged_block.table_id,
                        "merged_table_ids": merged_ids,
                        "merged_pages": merged_pages,
                        "pages": merged_pages,
                    },
                    provenance={
                        "base_page": base_key[0],
                        "following_page": key_b[0],
                        "base_table_id": base_key[1],
                        "following_table_id": key_b[1],
                        "merged_table_ids": merged_ids,
                        "merged_pages": merged_pages,
                    },
                )
            )

        existing_warning_keys = {
            (item.page, item.code, item.message)
            for item in document.warnings
        }
        for warning in warnings:
            key = (warning.page, warning.code, warning.message)
            if key in existing_warning_keys:
                continue
            existing_warning_keys.add(key)
            document.warnings.append(warning)
        result.extra["table_pass"] = {
            "targets": len(targets),
            "processed": len(model_keys),
            "fallbacks": fallback_count,
            "merged_pairs": merged_count,
            "merge_executed": merged_count > 0,
            "tables": target_reports,
            "warnings": [
                warning.model_dump(mode="json") for warning in warnings
            ],
            "prompt_version": TABLE_PROMPT_VERSION,
        }
        result.model_calls.duration_seconds = round(
            result.model_calls.duration_seconds, 3
        )
        if model_keys or fallback_count or merged_count:
            result.notes.append(
                f"v1 模型表格趟识别 {len(model_keys)} 张，回退 "
                f"{fallback_count} 张，合并跨页表 {merged_count} 对"
            )
        if not touched:
            return result
        if not (model_keys or fallback_count or merged_count):
            return result
        for index, item in enumerate(items):
            item["prov"]["index"] = index
        document.blocks = [item["block"] for item in items]
        write_pdf_document_docx(
            document, Path(ctx.output_docx), config
        )
        write_json_atomic(
            ctx.work_dir / "document.json",
            document.model_dump(mode="json"),
        )
        write_json_atomic(
            ctx.work_dir / "provenance.json",
            [item["prov"] for item in items],
        )
        result.changed = True
        return result
