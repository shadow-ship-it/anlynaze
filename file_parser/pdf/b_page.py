from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf

from doc2llm.document.alignment import align_page
from doc2llm.llm_client.parser import parse_page_result
from doc2llm.llm_client.prompts import build_page_prompt
from doc2llm.pdf2img.annotator import annotate_page
from doc2llm.pdf2img.layout import is_page_number_text
from doc2llm.pdf2img.renderer import RenderedPage
from doc2llm.schema import (
    FigureBlock,
    HeadingBlock,
    ListBlock,
    ParagraphBlock,
    SourceRef,
    TableBlock,
    Warning,
)

from ..layout import OutputLayout
from .facts import PageFacts
from .gates import PageGateResult
from .paragraph_merge import join_wrapped_lines

_TAG_RE = re.compile(r"<[^>]+>")
_SPACE_RE = re.compile(r"\s+")
_HEADING_TYPES = {"heading", "title"}
_PARAGRAPH_TYPES = {"paragraph", "text", "body", "plain_text"}
_LIST_TYPES = {"list"}
_TABLE_TYPES = {"table"}
_FIGURE_TYPES = {"figure", "image", "picture"}
_FORMULA_TYPES = {"formula", "equation", "interline_equation", "inline_equation"}
_SKIP_TYPES = {
    "header",
    "footer",
    "page_header",
    "page_footer",
    "page_number",
    "header_footer",
    "discarded",
}


def _compact(text: Any) -> str:
    return _SPACE_RE.sub(" ", str(text or "")).strip()


def _non_space_len(text: str) -> int:
    return sum(1 for char in str(text or "") if not char.isspace())


def _strip_html_len(html: str) -> int:
    return _non_space_len(_TAG_RE.sub(" ", html or ""))


def _render_page_png(
    page: pymupdf.Page,
    output_path: Path,
    dpi: int,
) -> Optional[Tuple[Path, int, int]]:
    try:
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(output_path))
        if output_path.is_file() and output_path.stat().st_size > 0:
            return output_path, int(pix.width), int(pix.height)
    except Exception:
        pass
    return None


def _render_clip(
    page: pymupdf.Page,
    bbox: Sequence[float],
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


def placeholder_b_page(
    pdf_page: pymupdf.Page,
    page_facts: PageFacts,
    layout: OutputLayout,
    image_dpi: int,
    warnings: List[Warning],
    *,
    b_route: str = "vlm",
    b_reason: str = "phase1_placeholder",
    failed: bool = False,
) -> Tuple[List[Any], List[Dict[str, Any]]]:
    image_path = layout.images_dir / f"p{page_facts.page}-page.png"
    rendered = _render_page_png(pdf_page, image_path, image_dpi)
    if rendered is not None:
        block = FigureBlock(
            type="figure",
            image_id=f"page-{page_facts.page}",
            image_path=str(image_path.resolve()),
            width_pt=(
                round(page_facts.width_pt, 2) if page_facts.width_pt else None
            ),
            source=SourceRef(
                page=page_facts.page,
                block_ids=[f"page-{page_facts.page}"],
                bbox=[0.0, 0.0, page_facts.width_pt, page_facts.height_pt],
            ),
        )
        provenance = {
            "source": "model",
            "page": page_facts.page,
            "kind": "figure",
            "b_route": b_route,
            "b_reason": b_reason,
            "placeholder": True,
            "asset": layout.relpath(image_path),
            "failed": bool(failed),
        }
        return [block], [provenance]
    warnings.append(
        Warning(
            page=page_facts.page,
            code="B_PAGE_PLACEHOLDER_FAILED",
            message="B 类页整页占位图片生成失败",
        )
    )
    fallback = ParagraphBlock(
        type="paragraph",
        text=f"【第 {page_facts.page} 页模型基线占位】",
        source=SourceRef(page=page_facts.page),
    )
    provenance = {
        "source": "model",
        "page": page_facts.page,
        "kind": "paragraph",
        "b_route": b_route,
        "b_reason": b_reason,
        "placeholder": True,
        "failed": True,
    }
    return [fallback], [provenance]


def _valid_bbox(value: Any) -> Optional[Tuple[float, float, float, float]]:
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        return None
    try:
        numbers = [float(item) for item in value]
    except (TypeError, ValueError):
        return None
    if not all(math.isfinite(item) for item in numbers):
        return None
    x0, y0, x1, y1 = numbers
    x0, x1 = min(x0, x1), max(x0, x1)
    y0, y1 = min(y0, y1), max(y0, y1)
    if x1 <= x0 or y1 <= y0:
        return None
    return x0, y0, x1, y1


def _align_bbox(
    raw_bbox: Any,
    page_facts: PageFacts,
    raw_page: Dict[str, Any],
) -> Optional[Tuple[float, float, float, float]]:
    bbox = _valid_bbox(raw_bbox)
    if bbox is None:
        return None
    width_pt = float(page_facts.width_pt or 0)
    height_pt = float(page_facts.height_pt or 0)
    if width_pt <= 0 or height_pt <= 0:
        return None
    x0, y0, x1, y1 = bbox
    if max(abs(x0), abs(y0), abs(x1), abs(y1)) <= 1.0001:
        x0, x1 = x0 * width_pt, x1 * width_pt
        y0, y1 = y0 * height_pt, y1 * height_pt
    else:
        raw_width = raw_page.get("width")
        raw_height = raw_page.get("height")
        try:
            rw = float(raw_width) if raw_width is not None else 0.0
            rh = float(raw_height) if raw_height is not None else 0.0
        except (TypeError, ValueError):
            rw = rh = 0.0
        if rw > 0 and rh > 0 and (
            abs(rw - width_pt) > 0.5 or abs(rh - height_pt) > 0.5
        ):
            x0, x1 = x0 * width_pt / rw, x1 * width_pt / rw
            y0, y1 = y0 * height_pt / rh, y1 * height_pt / rh
    x0 = max(0.0, min(width_pt, x0))
    x1 = max(0.0, min(width_pt, x1))
    y0 = max(0.0, min(height_pt, y0))
    y1 = max(0.0, min(height_pt, y1))
    if x1 - x0 <= 0.5 or y1 - y0 <= 0.5:
        return None
    return (
        round(x0, 2),
        round(y0, 2),
        round(x1, 2),
        round(y1, 2),
    )


def _materialize_figure(
    block: FigureBlock,
    page_facts: PageFacts,
    pdf_page: pymupdf.Page,
    layout: OutputLayout,
    image_dpi: int,
    *,
    prefix: str,
    index: int,
    warnings: List[Warning],
) -> Optional[str]:
    page_no = page_facts.page
    bbox = _valid_bbox(
        block.source.bbox if block.source is not None else None
    )
    if bbox is None:
        for candidate in page_facts.image_candidates:
            if candidate.image_id == block.image_id:
                bbox = _valid_bbox(candidate.bbox)
                break
    if bbox is None:
        full = layout.images_dir / f"p{page_no}-page.png"
        if _render_page_png(pdf_page, full, image_dpi) is not None:
            block.image_path = str(full.resolve())
            block.width_pt = (
                block.width_pt
                or round(page_facts.width_pt, 2)
                if page_facts.width_pt
                else block.width_pt
            )
            return layout.relpath(full)
        return None
    output = layout.images_dir / f"p{page_no}-{prefix}-fig-{index:02d}.png"
    if not _render_clip(pdf_page, bbox, output, image_dpi):
        warnings.append(
            Warning(
                page=page_no,
                code=f"{prefix.upper()}_FIGURE_CROP_FAILED",
                message=f"图片块 {block.image_id or index} 裁图失败，已跳过",
            )
        )
        return None
    block.image_path = str(output.resolve())
    if block.width_pt is None:
        block.width_pt = round(bbox[2] - bbox[0], 2)
    if block.source is None:
        block.source = SourceRef(page=page_no)
    if block.source.bbox is None:
        block.source.bbox = [round(float(value), 2) for value in bbox]
    return layout.relpath(output)


def _extract_vision_text(block: Any) -> str:
    if isinstance(block, (HeadingBlock, ParagraphBlock)):
        return _compact(
            block.text or "".join(run.text for run in (block.runs or []))
        )
    if isinstance(block, ListBlock):
        return " ".join(_compact(item) for item in block.items)
    return ""


def _candidate_union_bbox(page_facts: PageFacts, block_ids: Any) -> Optional[tuple]:
    layout = getattr(page_facts, "layout", None)
    candidates = getattr(layout, "text_candidates", None) or []
    wanted = {str(item) for item in (block_ids or []) if item}
    boxes = []
    for candidate in candidates:
        if str(getattr(candidate, "block_id", "") or "") not in wanted:
            continue
        box = getattr(candidate, "bbox", None)
        if isinstance(box, (list, tuple)) and len(box) == 4:
            boxes.append([float(v) for v in box])
    if not boxes:
        return None
    return (
        min(b[0] for b in boxes),
        min(b[1] for b in boxes),
        max(b[2] for b in boxes),
        max(b[3] for b in boxes),
    )


def _vlm_blocks(
    result_page: Any,
    page_facts: PageFacts,
    pdf_page: pymupdf.Page,
    layout: OutputLayout,
    image_dpi: int,
    b_reason: str,
    warnings: List[Warning],
    *,
    merge_paragraphs: bool = False,
) -> Tuple[List[Any], List[Dict[str, Any]]]:
    blocks: List[Any] = []
    provenances: List[Dict[str, Any]] = []
    figure_index = 0
    for block in result_page.blocks:
        if isinstance(block, (HeadingBlock, ParagraphBlock)):
            if not _extract_vision_text(block):
                continue
        elif isinstance(block, ListBlock):
            if not any(_compact(item) for item in block.items):
                continue
        elif isinstance(block, FigureBlock):
            figure_index += 1
            asset = _materialize_figure(
                block,
                page_facts,
                pdf_page,
                layout,
                image_dpi,
                prefix="vlm",
                index=figure_index,
                warnings=warnings,
            )
            if asset is None:
                continue
        elif isinstance(block, TableBlock):
            if "<table" not in str(block.html or "").lower():
                continue
        else:
            continue
        if block.source is None:
            block.source = SourceRef(page=page_facts.page)
        elif block.source.page is None:
            block.source.page = page_facts.page
        provenance: Dict[str, Any] = {
            "source": "model",
            "page": page_facts.page,
            "kind": block.type,
            "vlm": True,
            "b_route": "vlm",
            "b_reason": b_reason,
        }
        if getattr(block, "id", ""):
            provenance["block_id"] = str(block.id)
        if isinstance(block, TableBlock):
            provenance["table_id"] = block.table_id
        if isinstance(block, FigureBlock):
            provenance["image_id"] = block.image_id
            provenance["asset"] = _figure_asset(layout, block)
            if block.source is not None and block.source.bbox:
                provenance["bbox"] = list(block.source.bbox)
        if merge_paragraphs and isinstance(block, ParagraphBlock):
            if not block.runs:
                block.text = join_wrapped_lines(block.text)
            elif block.text and "\n" in block.text:
                block.text = join_wrapped_lines(block.text)
            if (
                block.source is not None
                and not block.source.bbox
                and block.source.block_ids
            ):
                bbox = _candidate_union_bbox(
                    page_facts, block.source.block_ids
                )
                if bbox is not None:
                    block.source.bbox = list(bbox)
        blocks.append(block)
        provenances.append(provenance)
    return blocks, provenances


def _figure_asset(layout: OutputLayout, block: FigureBlock) -> str:
    raw = getattr(block, "image_path", None)
    if not raw:
        return ""
    try:
        return layout.relpath(Path(raw))
    except Exception:
        return ""


def extract_vlm_b_page(
    pdf_doc: pymupdf.Document,
    page_facts: PageFacts,
    gate: PageGateResult,
    layout: OutputLayout,
    config: Any,
    model_client: Any,
    *,
    b_reason: str,
    warnings: List[Warning],
) -> Tuple[List[Any], List[Dict[str, Any]], Dict[str, Any]]:
    """B 页 VLM 兜底：页级 hybrid/vision 一次产出 H/I/T 全部块。"""
    page_no = page_facts.page
    evidence: Dict[str, Any] = {
        "route": "vlm",
        "reason": b_reason,
        "mode": gate.baseline_mode or "vlm",
        "blocks": 0,
        "model_calls": 0,
        "raw_path": "",
    }
    if model_client is None:
        blocks, provenances = placeholder_b_page(
            pdf_doc[page_no - 1],
            page_facts,
            layout,
            int(getattr(config, "image_dpi", 150)),
            warnings,
            b_reason=b_reason,
            failed=False,
        )
        evidence["placeholder"] = True
        return blocks, provenances, evidence

    mode = (
        "vision"
        if page_facts.full_page_image or not page_facts.has_text_layer
        else "hybrid"
    )
    evidence["mode"] = mode
    pdf_page = pdf_doc[page_no - 1]
    page_path = layout.images_dir / f"p{page_no}-page.png"
    rendered = _render_page_png(
        pdf_page, page_path, int(getattr(config, "image_dpi", 150))
    )
    if rendered is None:
        warnings.append(
            Warning(
                page=page_no,
                code="B_PAGE_RENDER_FAILED",
                message="B 类页渲染失败，改以文字占位",
            )
        )
        return placeholder_b_page(
            pdf_page,
            page_facts,
            layout,
            int(getattr(config, "image_dpi", 150)),
            warnings,
            b_reason=b_reason,
            failed=True,
        ) + (evidence,)
    _, width_px, height_px = rendered
    image_path = page_path
    if mode == "hybrid":
        rendered_page = RenderedPage(
            page_no=page_no,
            image_path=page_path,
            width_px=width_px,
            height_px=height_px,
            page_width_pt=float(page_facts.width_pt),
            page_height_pt=float(page_facts.height_pt),
            scale_x=width_px / max(float(page_facts.width_pt), 1.0),
            scale_y=height_px / max(float(page_facts.height_pt), 1.0),
        )
        annotated = layout.images_dir / f"p{page_no}-annotated.png"
        try:
            image_path = annotate_page(
                rendered_page, page_facts.layout, output_path=annotated
            )
        except Exception:
            image_path = page_path
    prompt = build_page_prompt(
        page_no,
        mode,
        page_facts.layout,
        None,
        decompose=False,
    )
    try:
        evidence["model_calls"] = 1
        raw = model_client.analyze_image(Path(image_path), prompt)
        raw_text = str(raw or "")
        try:
            raw_dir = Path(layout.work_dir) / "vlm_raw"
            raw_dir.mkdir(parents=True, exist_ok=True)
            raw_file = raw_dir / f"p{page_no}.txt"
            raw_file.write_text(raw_text, encoding="utf-8")
            evidence["raw_path"] = layout.relpath(raw_file)
            evidence["raw_chars"] = len(raw_text)
        except Exception as write_exc:
            evidence["raw_write_error"] = (
                f"{type(write_exc).__name__}: {write_exc}"
            )
        result_page = parse_page_result(raw_text, page_no)
        result_page.mode = mode
        if mode == "hybrid":
            result_page = align_page(result_page, page_facts.layout)
        blocks, provenances = _vlm_blocks(
            result_page,
            page_facts,
            pdf_page,
            layout,
            int(getattr(config, "image_dpi", 150)),
            b_reason,
            warnings,
            merge_paragraphs=bool(
                getattr(config, "pdf_baseline_merge_paragraphs", False)
            ),
        )
    except Exception as exc:
        warnings.append(
            Warning(
                page=page_no,
                code="B_PAGE_VLM_FAILED",
                message=f"B 类页 VLM 提取失败，已回退整页占位: {exc}",
            )
        )
        blocks, provenances = placeholder_b_page(
            pdf_page,
            page_facts,
            layout,
            int(getattr(config, "image_dpi", 150)),
            warnings,
            b_reason=b_reason,
            failed=True,
        )
        evidence["failed"] = True
        evidence["error"] = f"{type(exc).__name__}: {exc}"
        evidence["blocks"] = len(blocks)
        return blocks, provenances, evidence
    if not blocks:
        warnings.append(
            Warning(
                page=page_no,
                code="B_PAGE_VLM_EMPTY",
                message="B 类页 VLM 未返回有效块，已回退整页占位",
            )
        )
        blocks, provenances = placeholder_b_page(
            pdf_page,
            page_facts,
            layout,
            int(getattr(config, "image_dpi", 150)),
            warnings,
            b_reason=b_reason,
            failed=True,
        )
        evidence["failed"] = True
        evidence["blocks"] = len(blocks)
        return blocks, provenances, evidence
    evidence["blocks"] = len(blocks)
    return blocks, provenances, evidence


def _normalize_raw_type(raw_type: Any) -> str:
    value = str(raw_type or "").strip().lower()
    if value in _HEADING_TYPES:
        return "heading"
    if value in _PARAGRAPH_TYPES:
        return "paragraph"
    if value in _LIST_TYPES:
        return "list"
    if value in _TABLE_TYPES:
        return "table"
    if value in _FIGURE_TYPES:
        return "figure"
    if value in _FORMULA_TYPES:
        return "formula"
    return value


def _raw_text(raw: Dict[str, Any]) -> str:
    for key in ("text", "content", "title", "label"):
        value = raw.get(key)
        if isinstance(value, str) and value.strip():
            return value
    runs = raw.get("runs")
    if isinstance(runs, list):
        return "".join(
            str(item.get("text") or "")
            for item in runs
            if isinstance(item, dict)
        )
    return ""


def _raw_list_items(raw: Dict[str, Any]) -> List[str]:
    items: List[str] = []
    source = raw.get("items")
    if isinstance(source, list):
        for item in source:
            if isinstance(item, str) and item.strip():
                items.append(item)
            elif isinstance(item, dict):
                text = _raw_text(item)
                if text.strip():
                    items.append(text)
    if not items:
        text = _raw_text(raw)
        items = [line.strip() for line in text.splitlines() if line.strip()]
    return items


def _parse_int(value: Any, default: int, minimum: int, maximum: int) -> int:
    if isinstance(value, bool):
        return default
    try:
        number = int(value)
    except (TypeError, ValueError):
        return default
    return max(minimum, min(maximum, number))


def mineru_blocks_for_page(
    raw_page: Dict[str, Any],
    page_facts: PageFacts,
    pdf_page: pymupdf.Page,
    layout: OutputLayout,
    config: Any,
    warnings: List[Warning],
) -> Tuple[
    List[Any],
    List[Dict[str, Any]],
    Dict[str, Any],
    List[str],
]:
    """把 MinerU 单页原始块转成 IR 块并做坐标对齐。"""
    page_no = page_facts.page
    raw_blocks = raw_page.get("blocks")
    errors: List[str] = []
    blocks: List[Any] = []
    provenances: List[Dict[str, Any]] = []
    stats: Dict[str, Any] = {
        "raw_blocks": len(raw_blocks) if isinstance(raw_blocks, list) else 0,
        "blocks": 0,
        "char_count": 0,
        "heading_hits": 0,
        "table_hits": 0,
        "table_html_fallbacks": 0,
        "figure_hits": 0,
        "formula_hits": 0,
    }
    if not isinstance(raw_blocks, list):
        return blocks, provenances, stats, ["blocks 不是数组"]
    figure_index = 0
    image_dpi = int(getattr(config, "image_dpi", 150))
    for raw_index, raw in enumerate(raw_blocks):
        if not isinstance(raw, dict):
            errors.append(f"blocks[{raw_index}] 不是对象")
            continue
        raw_type = str(raw.get("type") or "").strip().lower()
        if raw_type in _SKIP_TYPES:
            continue
        kind = _normalize_raw_type(raw_type)
        bbox = _align_bbox(raw.get("bbox"), page_facts, raw_page)
        source = SourceRef(
            page=page_no,
            block_ids=[
                str(raw.get("id") or raw.get("block_id") or "")
            ]
            if (raw.get("id") or raw.get("block_id"))
            else [],
            bbox=[float(value) for value in bbox] if bbox is not None else None,
        )
        provenance: Dict[str, Any] = {
            "source": "mineru",
            "page": page_no,
            "b_route": "mineru",
            "m_block_type": str(raw.get("m_type") or raw_type),
        }
        if "continues_prev" in raw:
            provenance["continues_prev"] = bool(raw.get("continues_prev"))
        if raw_page.get("prev_page_original") is not None:
            try:
                provenance["prev_page_original"] = int(
                    raw_page["prev_page_original"]
                )
            except (TypeError, ValueError):
                pass
        if bbox is not None:
            provenance["bbox"] = [float(value) for value in bbox]
        block: Any = None
        text = _raw_text(raw)
        if kind == "heading":
            text = _compact(text)
            if not text:
                continue
            block = HeadingBlock(
                type="heading",
                level=_parse_int(raw.get("level"), 1, 0, 6),
                text=text,
                source=source,
                id=str(raw.get("id") or ""),
            )
            stats["heading_hits"] += 1
            stats["char_count"] += _non_space_len(text)
            provenance["kind"] = "heading"
        elif kind == "paragraph":
            text = str(text or "").strip()
            if (
                text
                and bool(
                    getattr(config, "pdf_baseline_merge_paragraphs", False)
                )
                and str(raw.get("m_type") or raw_type).strip().lower()
                not in ("code", "index")
            ):
                text = join_wrapped_lines(text)
            if not text:
                continue
            if is_page_number_text(text):
                continue
            block = ParagraphBlock(
                type="paragraph",
                text=text,
                source=source,
                id=str(raw.get("id") or ""),
            )
            stats["char_count"] += _non_space_len(text)
            provenance["kind"] = "paragraph"
        elif kind == "list":
            items = _raw_list_items(raw)
            if not any(_compact(item) for item in items):
                continue
            ordered = raw.get("ordered")
            if ordered is None:
                ordered = bool(
                    re.match(r"^\s*(?:\d+[.、)）]|[（(]\d+[）)])", items[0])
                )
            block = ListBlock(
                type="list",
                ordered=bool(ordered),
                items=items,
                source=source,
                id=str(raw.get("id") or ""),
            )
            stats["char_count"] += sum(_non_space_len(item) for item in items)
            provenance["kind"] = "list"
        elif kind == "table":
            html = str(
                raw.get("html")
                or raw.get("table_html")
                or raw.get("table_body")
                or raw.get("content")
                or ""
            ).strip()
            if "<table" not in html.lower():
                figure_index += 1
                image_id = str(
                    raw.get("image_id")
                    or raw.get("id")
                    or f"m-tblfig-p{page_no}-{figure_index}"
                )
                caption = raw.get("caption")
                figure = FigureBlock(
                    type="figure",
                    image_id=image_id,
                    caption=str(caption) if caption else None,
                    source=source,
                )
                asset = _materialize_figure(
                    figure,
                    page_facts,
                    pdf_page,
                    layout,
                    image_dpi,
                    prefix="mineru",
                    index=figure_index,
                    warnings=warnings,
                )
                stats["table_html_fallbacks"] = (
                    int(stats.get("table_html_fallbacks") or 0) + 1
                )
                warnings.append(
                    Warning(
                        page=page_no,
                        code="MINERU_TABLE_MISSING_HTML",
                        message=(
                            f"MinerU 表格块 blocks[{raw_index}] 缺少有效 <table> HTML，"
                            "已降级为图片块保留，交后续图片趟处理"
                        ),
                    )
                )
                provenance["mineru_table_fallback"] = "missing_html"
                if asset is None:
                    fallback_text = (
                        str(caption or text or "").strip()
                        or "表格（MinerU 未返回有效 HTML，区域图像保留失败）"
                    )
                    block = ParagraphBlock(
                        type="paragraph",
                        text=fallback_text,
                        source=source,
                        id=str(raw.get("id") or ""),
                    )
                    stats["char_count"] += _non_space_len(fallback_text)
                    provenance["kind"] = "paragraph"
                else:
                    block = figure
                    stats["figure_hits"] += 1
                    provenance["kind"] = "figure"
                    provenance["image_id"] = image_id
                    provenance["asset"] = asset
                    provenance["pending_pass"] = "v2"
            else:
                table_id = str(
                    raw.get("table_id") or f"m-t-p{page_no}-{raw_index + 1}"
                )
                caption = raw.get("caption")
                block = TableBlock(
                    type="table",
                    table_id=table_id,
                    html=html,
                    caption=str(caption) if caption else None,
                    header_rows=_parse_int(raw.get("header_rows"), 1, 0, 10),
                    source=source,
                    id=str(raw.get("id") or ""),
                )
                stats["table_hits"] += 1
                stats["char_count"] += _strip_html_len(html)
                provenance["kind"] = "table"
                provenance["table_id"] = table_id
        elif kind == "formula":
            formula = str(
                raw.get("latex")
                or raw.get("formula")
                or raw.get("text")
                or raw.get("content")
                or ""
            ).strip()
            if not formula:
                continue
            block = ParagraphBlock(
                type="paragraph",
                text=formula,
                source=source,
                id=str(raw.get("id") or ""),
            )
            stats["formula_hits"] += 1
            stats["char_count"] += _non_space_len(formula)
            provenance["kind"] = "formula"
            provenance["formula"] = formula
        elif kind == "figure":
            figure_index += 1
            image_id = str(
                raw.get("image_id")
                or raw.get("id")
                or f"m-img-p{page_no}-{figure_index}"
            )
            figure = FigureBlock(
                type="figure",
                image_id=image_id,
                caption=(
                    str(raw.get("caption"))
                    if raw.get("caption")
                    else None
                ),
                source=source,
            )
            asset = _materialize_figure(
                figure,
                page_facts,
                pdf_page,
                layout,
                image_dpi,
                prefix="mineru",
                index=figure_index,
                warnings=warnings,
            )
            if asset is None:
                continue
            block = figure
            stats["figure_hits"] += 1
            provenance["kind"] = "figure"
            provenance["image_id"] = image_id
            provenance["asset"] = asset
            provenance["pending_pass"] = "v2"
        else:
            text = str(text or "").strip()
            if not text:
                continue
            block = ParagraphBlock(
                type="paragraph",
                text=text,
                source=source,
                id=str(raw.get("id") or ""),
            )
            stats["char_count"] += _non_space_len(text)
            provenance["kind"] = "paragraph"
        if block is None:
            continue
        blocks.append(block)
        provenances.append(provenance)
    stats["blocks"] = len(blocks)
    return blocks, provenances, stats, errors
