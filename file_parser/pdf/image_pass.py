from __future__ import annotations

import hashlib
import json
import re
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf
from lxml import html as lxml_html

from doc2llm.cache import CACHE_VERSION as SUMMARY_CACHE_VERSION
from doc2llm.cache import summary_cache_key
from doc2llm.llm_client.parser import load_json
from doc2llm.llm_client.prompts import (
    FIGURE_PROMPT_VERSION,
    build_figure_prompt,
)
from doc2llm.schema import (
    Document,
    FigureBlock,
    HeadingBlock,
    ListBlock,
    PageBreakBlock,
    ParagraphBlock,
    SourceRef,
    TableBlock,
    Warning as IRWarning,
)
from doc2llm.tables import TableParseError, analyze_table_html, layout_grid

from ..layout import write_json_atomic
from ..models import Mutation, PassResult, SkippedItem
from ..passes import BasePass, PassContext
from .baseline import write_pdf_document_docx
from .config import PdfSolverConfig
from .table_pass import (
    _append_warning,
    _as_bbox,
    _block_bbox,
    _claim_issue_categories,
    _code_pages,
    _heading_path_for_target,
    _item_page,
    _load_facts_data,
    _load_items,
    _render_clip,
    _safe_token,
)

PDF_IMAGE_PROMPT_VERSION = "pdf-image-v1"
_IMAGE_CATEGORY = "pdf_images"
_CONTENT_KINDS = ("photo", "chart", "formula", "table", "text")
_SPACE_RE = re.compile(r"\s+")
_IMG_SRC_RE = re.compile(
    r"""<img\b[^>]*\bsrc\s*=\s*["']?([^"'\s>]+)""", re.IGNORECASE
)

_PDF_IMAGE_PROMPT_SUFFIX = (
    "\n\nPDF 图片分类补充要求（仍只输出一个 JSON 对象，不要 Markdown 围栏或额外文字）：\n"
    "在原有字段（image_id、caption、summary、ocr_text）基础上增加 content_kind 字段，"
    "取值必须是 photo、chart、formula、table、text 之一：\n"
    "- 普通照片/示意图：content_kind=photo；\n"
    "- 折线图/柱状图/流程图等图表：content_kind=chart；\n"
    "- 公式图片：content_kind=formula，并在 formula 字段给出 LaTeX 公式；\n"
    "- 表格截图：content_kind=table，并尽量在 table_html 字段给出单层 <table> HTML"
    "（可含 colspan/rowspan）；\n"
    "- 纯文字截图：content_kind=text，并在 ocr_text 字段给出完整文字。\n"
    "summary 仍需填写；不要省略或改动其余字段。"
)


class _ModelResponseError(ValueError):
    pass


def _clean_text(text: str) -> str:
    return "".join(
        ch
        for ch in str(text or "")
        if ch in "\t\n\r"
        or 0x20 <= ord(ch) <= 0xD7FF
        or 0xE000 <= ord(ch) <= 0xFFFD
        or 0x10000 <= ord(ch) <= 0x10FFFF
    )


def _collapse_text(text: Any) -> str:
    cleaned = _clean_text(str(text or "")).strip()
    return _SPACE_RE.sub(" ", cleaned)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _normalize_content_kind(raw: Any, *, fallback: str = "photo") -> str:
    value = str(raw or "").strip().lower()
    aliases = {
        "table_screenshot": "table",
        "table screenshot": "table",
        "text_screenshot": "text",
        "text screenshot": "text",
        "formula_image": "formula",
        "chart_image": "chart",
        "diagram": "chart",
        "diagram_image": "chart",
        "image": "photo",
        "picture": "photo",
        "photo_image": "photo",
    }
    value = aliases.get(value, value)
    if value in _CONTENT_KINDS:
        return value
    if "formula" in value or "公式" in value:
        return "formula"
    if "table" in value or "表格" in value:
        return "table"
    if "text" in value or "文字" in value or "文本" in value:
        return "text"
    if (
        "chart" in value
        or "diagram" in value
        or "图表" in value
        or "图示" in value
        or "示意" in value
    ):
        return "chart"
    return fallback if fallback in _CONTENT_KINDS else "photo"


def _optional_header_rows(value: Any) -> Optional[int]:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = int(value)
    except (TypeError, ValueError):
        return None
    if number < 0:
        return None
    return number


def _normalize_result_fields(
    data: Dict[str, Any],
    *,
    fallback_kind: str,
    image_id: str = "",
) -> Dict[str, Any]:
    if not isinstance(data, dict):
        raise _ModelResponseError("模型返回 JSON 顶层不是对象")
    raw_kind = data.get("content_kind", data.get("kind", data.get("type")))
    summary = _collapse_text(
        data.get("summary", data.get("description", ""))
    )
    ocr_text = _collapse_text(
        data.get("ocr_text", data.get("ocr", data.get("text", "")))
    )
    formula = _collapse_text(
        data.get(
            "formula",
            data.get("latex", data.get("formula_latex", "")),
        )
    )
    caption = _collapse_text(data.get("caption", ""))
    raw_html = data.get("table_html", data.get("html", ""))
    table_html = (
        _clean_text(raw_html).strip()
        if isinstance(raw_html, str)
        else ""
    )
    if not str(raw_kind or "").strip():
        if table_html:
            kind = "table"
        elif formula:
            kind = "formula"
        else:
            kind = (
                fallback_kind
                if fallback_kind in _CONTENT_KINDS
                else "photo"
            )
    else:
        kind = _normalize_content_kind(raw_kind, fallback=fallback_kind)
    if kind == "formula" and not formula:
        formula = summary or ocr_text
    if kind == "text" and not ocr_text:
        ocr_text = summary
    if kind in ("photo", "chart"):
        if not (summary or ocr_text):
            raise _ModelResponseError("图片摘要结果为空")
        if not summary:
            summary = ocr_text
    elif kind == "formula":
        if not (formula or summary or ocr_text):
            raise _ModelResponseError("公式图片结果为空")
    elif kind == "table":
        if not (summary or ocr_text or table_html):
            raise _ModelResponseError(
                "表格截图结果缺少摘要、OCR 或 table_html"
            )
    elif kind == "text":
        if not (ocr_text or summary):
            raise _ModelResponseError("文字截图结果为空")
    return {
        "content_kind": kind,
        "caption": caption,
        "summary": summary,
        "ocr_text": ocr_text,
        "formula": formula,
        "table_html": table_html,
        "header_rows": _optional_header_rows(data.get("header_rows")),
    }


def _parse_pdf_image_response(
    raw: Any, *, fallback_kind: str
) -> Dict[str, Any]:
    text = "" if raw is None else str(raw)
    if not text.strip():
        raise _ModelResponseError("模型返回为空")
    try:
        data = load_json(text)
    except Exception as exc:
        message = str(exc) or type(exc).__name__
        raise _ModelResponseError(message) from exc
    return _normalize_result_fields(
        data, fallback_kind=fallback_kind
    )


def _display_text(parsed: Dict[str, Any]) -> str:
    kind = parsed["content_kind"]
    if kind == "formula":
        body = (
            parsed["formula"] or parsed["summary"] or parsed["ocr_text"]
        )
        prefix = "图片公式："
    elif kind == "text":
        body = parsed["ocr_text"] or parsed["summary"]
        prefix = "图片文字："
    elif kind == "table":
        body = parsed["summary"] or parsed["ocr_text"]
        prefix = "图片表格："
        if not body:
            body = "（见下方重建表格）"
    else:
        body = parsed["summary"] or parsed["ocr_text"]
        prefix = "图片摘要："
    return prefix + _collapse_text(body)


def _plain_block_text(block: Any) -> str:
    if isinstance(block, (HeadingBlock, ParagraphBlock)):
        return str(block.text or "")
    if isinstance(block, ListBlock):
        return " ".join(str(item or "") for item in (block.items or []))
    if isinstance(block, TableBlock):
        return str(block.caption or "")
    if isinstance(block, FigureBlock):
        return str(block.caption or "")
    return ""


def _neighbor_context(
    items: Sequence[Dict[str, Any]], index: int, page_no: int
) -> Tuple[str, str]:
    def gather(step: int, limit: int = 2) -> str:
        parts: List[str] = []
        cursor = index + step
        while 0 <= cursor < len(items) and len(parts) < limit:
            item = items[cursor]
            block = item.get("block")
            if isinstance(block, PageBreakBlock):
                break
            if _item_page(item) != page_no:
                break
            text = _collapse_text(_plain_block_text(block))
            if text:
                parts.append(text)
            cursor += step
        if step < 0:
            parts.reverse()
        return " ".join(parts)[:300]

    return gather(-1), gather(1)


def _table_html_image_ids(html: str) -> List[str]:
    ids: List[str] = []
    for match in _IMG_SRC_RE.finditer(str(html or "")):
        image_id = match.group(1).strip()
        if image_id and image_id not in ids:
            ids.append(image_id)
    return ids


def _append_text_to_cell_image(
    html: str, image_id: str, text: str
) -> Tuple[str, bool]:
    if not html or not image_id or not text:
        return html, False
    try:
        wrapper = lxml_html.fragment_fromstring(
            html, create_parent="div"
        )
    except Exception:
        return html, False
    updated = False
    for img in wrapper.iter("img"):
        src = str(img.get("src") or "").strip()
        if src != image_id:
            continue
        existing = str(img.tail or "").strip()
        if text in existing:
            updated = True
            continue
        img.tail = f"{existing} {text}".strip() if existing else text
        updated = True
    if not updated:
        return html, False
    table = next(wrapper.iter("table"), None)
    if table is None:
        return html, False
    return lxml_html.tostring(table, encoding="unicode"), True


def _existing_path(value: Any, work_dir: Path) -> Optional[Path]:
    text = str(value or "").strip()
    if not text:
        return None
    raw = Path(text).expanduser()
    if not raw.is_absolute():
        raw = work_dir / raw
    try:
        if raw.is_file():
            return raw.resolve()
    except OSError:
        return None
    return None


def _asset_rel(ctx: PassContext, path: Path, fallback: str = "") -> str:
    try:
        return ctx.layout.relpath(path)
    except Exception:
        return str(fallback or "")


def _record_base(
    *,
    page_no: int,
    image_id: str,
    kind: str,
    table_id: str = "",
    asset: str = "",
    prov: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    prov = prov or {}
    return {
        "page": page_no,
        "image_id": image_id,
        "kind": kind,
        "cell_image": kind == "cell_image",
        "table_id": table_id,
        "asset": asset,
        "sha256": "",
        "content_kind": str(prov.get("kind") or ""),
        "caption": "",
        "summary": "",
        "ocr_text": "",
        "formula": "",
        "table_rebuilt": False,
        "whole_page": False,
        "cache_hit": False,
        "disposition": "",
        "status": "pending",
        "reason": "",
        "mutation": "",
    }


def _skip_b_page(
    result: PassResult,
    skipped_pages: set,
    page_no: int,
) -> None:
    if page_no in skipped_pages:
        return
    skipped_pages.add(page_no)
    result.skipped.append(
        SkippedItem(
            reason="B 类页图片由模型基线处理，v2 跳过",
            category=_IMAGE_CATEGORY,
            location=f"p{page_no}",
            detail={"page": page_no, "route": "model"},
        )
    )


def _mineru_pending_v2(prov: Dict[str, Any]) -> bool:
    return (
        str(prov.get("source") or "") == "mineru"
        and str(prov.get("pending_pass") or "") == "v2"
    )


def _figure_already_processed(
    block: FigureBlock, prov: Dict[str, Any]
) -> bool:
    if prov.get("image_pass") == "v2" or prov.get("model_figure"):
        return True
    if _mineru_pending_v2(prov):
        return False
    if str(block.summary or "").strip():
        return True
    source = str(prov.get("source") or "")
    return bool(source and source != "code")


def _collect_targets(
    items: Sequence[Dict[str, Any]],
    code_pages: set,
    facts_data: Dict[str, Any],
    result: PassResult,
) -> Tuple[
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[int],
]:
    targets: List[Dict[str, Any]] = []
    records: List[Dict[str, Any]] = []
    skipped_b_pages: List[int] = []
    skipped_set: set = set()
    images_by_page: Dict[int, Dict[str, Dict[str, Any]]] = {}
    for page in facts_data.get("pages") or []:
        try:
            page_no = int(page.get("page"))
        except (TypeError, ValueError):
            continue
        mapping: Dict[str, Dict[str, Any]] = {}
        for raw in page.get("images") or []:
            image_id = str(raw.get("image_id") or "")
            if image_id:
                mapping[image_id] = raw
        images_by_page[page_no] = mapping

    for index, item in enumerate(items):
        block = item.get("block")
        if isinstance(block, (PageBreakBlock,)) or block is None:
            continue
        page_no = _item_page(item)
        if page_no is None:
            continue
        prov = dict(item.get("prov") or {})
        page_images = images_by_page.get(page_no) or {}

        if isinstance(block, FigureBlock):
            image_id = (
                str(block.image_id or "").strip()
                or str(prov.get("image_id") or "").strip()
            )
            if not image_id:
                image_id = f"img-p{page_no}-{index + 1}"
            if page_no not in code_pages and not _mineru_pending_v2(prov):
                _skip_b_page(result, skipped_set, page_no)
                skipped_b_pages.append(page_no)
                continue
            if bool(prov.get("placeholder")):
                result.skipped.append(
                    SkippedItem(
                        reason=f"图片块 {image_id} 为模型基线占位，v2 跳过",
                        category=_IMAGE_CATEGORY,
                        location=f"p{page_no} figure:{image_id}",
                        detail={"page": page_no, "image_id": image_id},
                    )
                )
                continue
            if _figure_already_processed(block, prov):
                record = _record_base(
                    page_no=page_no,
                    image_id=image_id,
                    kind="figure",
                    asset=str(prov.get("asset") or ""),
                    prov=prov,
                )
                record.update(
                    {
                        "content_kind": str(
                            prov.get("content_kind")
                            or prov.get("kind")
                            or ""
                        ),
                        "caption": block.caption or "",
                        "summary": block.summary or "",
                        "ocr_text": block.ocr_text or "",
                        "disposition": "already_processed",
                        "status": "already_processed",
                        "reason": "provenance 显示图片已由模型处理，v2 跳过",
                    }
                )
                records.append(record)
                continue
            info = page_images.get(image_id) or {}
            bbox = (
                _block_bbox(block)
                or _as_bbox(info.get("bbox"))
            )
            raw_kind = str(
                info.get("kind") or prov.get("kind") or ""
            ).lower()
            fallback_kind = (
                "chart"
                if raw_kind in ("vector", "chart", "diagram")
                else "photo"
            )
            heading_bbox = (
                list(bbox)
                if bbox is not None
                else [0.0, 1e9, 0.0, 1e9]
            )
            record = _record_base(
                page_no=page_no,
                image_id=image_id,
                kind="figure",
                asset=str(prov.get("asset") or ""),
                prov=prov,
            )
            record["caption"] = block.caption or ""
            records.append(record)
            targets.append(
                {
                    "type": "figure",
                    "page": page_no,
                    "image_id": image_id,
                    "item_index": index,
                    "block": block,
                    "prov": prov,
                    "bbox": bbox,
                    "fallback_kind": fallback_kind,
                    "record": record,
                    "location": f"p{page_no} figure:{image_id}",
                    "table_id": "",
                    "caption_hint": block.caption or "",
                    "heading_path": _heading_path_for_target(
                        items, page_no, heading_bbox, index
                    ),
                }
            )
            continue

        if isinstance(block, TableBlock):
            image_ids = _table_html_image_ids(block.html)
            if not image_ids:
                continue
            table_id = str(block.table_id or prov.get("table_id") or "")
            if page_no not in code_pages and not _mineru_pending_v2(prov):
                _skip_b_page(result, skipped_set, page_no)
                skipped_b_pages.append(page_no)
                continue
            cell_results = (
                prov.get("cell_image_results")
                if isinstance(prov.get("cell_image_results"), dict)
                else {}
            )
            for image_id in image_ids:
                existing_result = cell_results.get(image_id)
                if (
                    isinstance(existing_result, dict)
                    and existing_result.get("disposition")
                    == "processed"
                ):
                    rel = ""
                    raw_rels = prov.get("cell_images")
                    if isinstance(raw_rels, dict):
                        rel = str(raw_rels.get(image_id) or "")
                    record = _record_base(
                        page_no=page_no,
                        image_id=image_id,
                        kind="cell_image",
                        table_id=table_id,
                        asset=rel,
                        prov=prov,
                    )
                    record.update(
                        {
                            "content_kind": str(
                                existing_result.get("content_kind") or ""
                            ),
                            "summary": str(
                                existing_result.get("summary") or ""
                            ),
                            "ocr_text": str(
                                existing_result.get("ocr_text") or ""
                            ),
                            "formula": str(
                                existing_result.get("formula") or ""
                            ),
                            "disposition": "already_processed",
                            "status": "already_processed",
                            "reason": "provenance 显示单元格图片已由 v2 处理，v2 跳过",
                        }
                    )
                    records.append(record)
                    continue
                info = page_images.get(image_id) or {}
                bbox = _as_bbox(info.get("bbox"))
                table_bbox = _block_bbox(block)
                raw_kind = str(
                    info.get("kind") or prov.get("kind") or ""
                ).lower()
                fallback_kind = (
                    "chart"
                    if raw_kind in ("vector", "chart", "diagram")
                    else "photo"
                )
                heading_bbox = (
                    list(table_bbox)
                    if table_bbox is not None
                    else [0.0, 1e9, 0.0, 1e9]
                )
                record = _record_base(
                    page_no=page_no,
                    image_id=image_id,
                    kind="cell_image",
                    table_id=table_id,
                    asset="",
                    prov=prov,
                )
                record["caption"] = block.caption or ""
                records.append(record)
                targets.append(
                    {
                        "type": "cell_image",
                        "page": page_no,
                        "image_id": image_id,
                        "item_index": index,
                        "block": block,
                        "prov": prov,
                        "bbox": bbox,
                        "fallback_kind": fallback_kind,
                        "record": record,
                        "location": (
                            f"p{page_no} table:{table_id} "
                            f"image:{image_id}"
                        ),
                        "table_id": table_id,
                        "caption_hint": block.caption or "",
                        "heading_path": _heading_path_for_target(
                            items, page_no, heading_bbox, index
                        ),
                        "before": str(block.caption or ""),
                        "after": "",
                    }
                )
            continue

    for target in targets:
        if "before" not in target:
            index = int(target["item_index"])
            before, after = _neighbor_context(
                items, index, int(target["page"])
            )
            target["before"] = before
            target["after"] = after
    return targets, records, skipped_b_pages


def _resolve_target_asset(
    ctx: PassContext,
    target: Dict[str, Any],
    pdf: Optional[pymupdf.Document],
    result: PassResult,
    warnings: List[IRWarning],
) -> bool:
    page_no = int(target["page"])
    image_id = str(target["image_id"])
    kind = target["type"]
    block = target["block"]
    prov = target.get("prov") or {}
    record = target["record"]
    path: Optional[Path] = None
    asset = ""
    rerendered = False

    if kind == "figure":
        existing = _existing_path(
            getattr(block, "image_path", None), ctx.work_dir
        )
        if existing is None:
            existing = _existing_path(prov.get("asset"), ctx.work_dir)
        if existing is not None:
            path = existing
            asset = _asset_rel(
                ctx, existing, str(prov.get("asset") or "")
            )
        else:
            bbox = target.get("bbox")
            if pdf is not None and bbox is not None:
                output = (
                    ctx.layout.images_dir
                    / f"p{page_no}-v2-fig-{_safe_token(image_id)}.png"
                )
                if _render_clip(
                    pdf[page_no - 1],
                    bbox,
                    output,
                    int(getattr(ctx.config, "image_dpi", 150)),
                ):
                    path = output.resolve()
                    asset = _asset_rel(ctx, path)
                    rerendered = True
            if path is None:
                reason = (
                    f"图片块 {image_id} 缺少本地图片文件且无法重新裁图"
                )
                record.update(
                    {
                        "disposition": "unprocessed",
                        "status": "asset_missing",
                        "reason": reason,
                    }
                )
                result.unresolved.append(
                    SkippedItem(
                        reason=reason,
                        category=_IMAGE_CATEGORY,
                        location=target["location"],
                        detail={
                            "page": page_no,
                            "image_id": image_id,
                            "kind": kind,
                        },
                    )
                )
                _append_warning(
                    warnings,
                    IRWarning(
                        page=page_no,
                        code="FIGURE_CROP_FAILED",
                        message=reason,
                    ),
                )
                return False
    else:
        raw_images = getattr(block, "images", None)
        existing = (
            _existing_path(
                (raw_images or {}).get(image_id)
                if isinstance(raw_images, dict)
                else None,
                ctx.work_dir,
            )
        )
        if existing is None:
            raw_rels = prov.get("cell_images")
            if isinstance(raw_rels, dict):
                existing = _existing_path(
                    raw_rels.get(image_id), ctx.work_dir
                )
        if existing is not None:
            path = existing
            raw_rels = prov.get("cell_images")
            fallback_rel = (
                str(raw_rels.get(image_id) or "")
                if isinstance(raw_rels, dict)
                else ""
            )
            asset = _asset_rel(ctx, existing, fallback_rel)
        else:
            bbox = target.get("bbox")
            if pdf is not None and bbox is not None:
                output = (
                    ctx.layout.images_dir
                    / f"p{page_no}-v2-cell-{_safe_token(image_id)}.png"
                )
                if _render_clip(
                    pdf[page_no - 1],
                    bbox,
                    output,
                    int(getattr(ctx.config, "image_dpi", 150)),
                ):
                    path = output.resolve()
                    asset = _asset_rel(ctx, path)
                    rerendered = True
            if path is None:
                reason = (
                    f"表格 {target.get('table_id') or ''} 单元格图片 "
                    f"{image_id} 缺少本地图片文件且无法重新裁图"
                )
                record.update(
                    {
                        "disposition": "unprocessed",
                        "status": "asset_missing",
                        "reason": reason,
                    }
                )
                result.unresolved.append(
                    SkippedItem(
                        reason=reason,
                        category=_IMAGE_CATEGORY,
                        location=target["location"],
                        detail={
                            "page": page_no,
                            "image_id": image_id,
                            "table_id": target.get("table_id") or "",
                        },
                    )
                )
                _append_warning(
                    warnings,
                    IRWarning(
                        page=page_no,
                        code="TABLE_CELL_IMAGE_CROP_FAILED",
                        message=reason,
                    ),
                )
                return False

    try:
        digest = _sha256_file(path)
    except OSError as exc:
        reason = f"图片 {image_id} 文件读取失败: {type(exc).__name__}: {exc}"
        record.update(
            {
                "disposition": "unprocessed",
                "status": "read_failed",
                "reason": reason,
            }
        )
        result.unresolved.append(
            SkippedItem(
                reason=reason,
                category=_IMAGE_CATEGORY,
                location=target["location"],
                detail={"page": page_no, "image_id": image_id},
            )
        )
        _append_warning(
            warnings,
            IRWarning(
                page=page_no,
                code="FIGURE_SUMMARY_FAILED",
                message=reason,
            ),
        )
        return False

    target["local_path"] = str(path)
    target["asset"] = asset
    target["sha256"] = digest
    target["rerendered"] = rerendered
    record["asset"] = asset
    record["sha256"] = digest
    return True


def _cache_fingerprint(
    client: Any, config: Any
) -> Dict[str, Any]:
    model = ""
    base_url = ""
    thinking_disabled = False
    llm = getattr(client, "llm_client", None) if client is not None else None
    cfg = getattr(llm, "cfg", None) if llm is not None else None
    if cfg is not None:
        model = str(getattr(cfg, "model", "") or "")
        base_url = str(getattr(cfg, "base_url", "") or "")
        raw_thinking = getattr(cfg, "thinking_disabled", None)
        if raw_thinking is not None:
            thinking_disabled = bool(raw_thinking)
    fingerprint: Dict[str, Any] = {
        "prompt_version": (
            f"{FIGURE_PROMPT_VERSION}+{PDF_IMAGE_PROMPT_VERSION}"
        ),
        "figure_prompt_version": FIGURE_PROMPT_VERSION,
        "pdf_image_prompt_version": PDF_IMAGE_PROMPT_VERSION,
        "model": model,
        "base_url": base_url,
        "thinking_disabled": thinking_disabled,
    }
    if bool(getattr(config, "figure_ocr_text", False)):
        fingerprint["ocr_text"] = True
    return fingerprint


def _read_cache_entry(
    path: Path, fallback_kind: str
) -> Optional[Dict[str, Any]]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(payload, dict):
        return None
    if payload.get("cache_version") != SUMMARY_CACHE_VERSION:
        return None
    raw_kind = payload.get("content_kind")
    if not str(raw_kind or "").strip():
        if not str(payload.get("summary") or "").strip():
            return None
    raw = {
        "content_kind": raw_kind,
        "caption": payload.get("caption", ""),
        "summary": payload.get("summary", ""),
        "ocr_text": payload.get("ocr_text", ""),
        "formula": payload.get("formula", ""),
        "table_html": payload.get("table_html", ""),
        "header_rows": payload.get("header_rows"),
    }
    try:
        return _normalize_result_fields(
            raw, fallback_kind=fallback_kind
        )
    except _ModelResponseError:
        return None


def _write_cache_entry(
    path: Path,
    target: Dict[str, Any],
    parsed: Dict[str, Any],
    digest: str,
    fingerprint: Dict[str, Any],
    key: str,
) -> None:
    payload = {
        "cache_version": SUMMARY_CACHE_VERSION,
        "key": key,
        "image_digest": digest,
        "created_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "fingerprint": dict(fingerprint),
        "image_id": target["image_id"],
        "caption": parsed["caption"],
        "summary": parsed["summary"],
        "ocr_text": parsed["ocr_text"],
        "content_kind": parsed["content_kind"],
        "formula": parsed["formula"],
        "table_html": parsed["table_html"],
        "header_rows": parsed.get("header_rows"),
    }
    try:
        write_json_atomic(path, payload)
    except OSError:
        pass


def _build_image_prompt(
    target: Dict[str, Any], config: Any
) -> str:
    prompt = build_figure_prompt(
        image_id=str(target["image_id"]),
        page_no=int(target["page"]),
        heading_path=list(target.get("heading_path") or []),
        before=str(target.get("before") or ""),
        after=str(target.get("after") or ""),
        caption_hint=(
            str(target.get("caption_hint") or "") or None
        ),
        extract_text=bool(getattr(config, "figure_ocr_text", False)),
    )
    if target.get("type") == "cell_image":
        prompt += (
            "\n这张图片位于表格单元格内，摘要将回填到对应单元格；"
            "表格截图仍按表格规则输出 table_html。"
        )
    return prompt + _PDF_IMAGE_PROMPT_SUFFIX


def _rebuild_screenshot_table(
    target: Dict[str, Any],
    block: FigureBlock,
    parsed: Dict[str, Any],
) -> Tuple[Optional[TableBlock], Dict[str, Any], str]:
    page_no = int(target["page"])
    image_id = str(target["image_id"])
    raw_html = str(parsed.get("table_html") or "").strip()
    if not raw_html:
        return None, {}, "模型返回缺少 table_html"
    clue = parsed.get("header_rows")
    if clue is not None:
        clue = max(0, min(10, int(clue)))
    try:
        normalized, node = analyze_table_html(
            raw_html, header_rows=clue
        )
        if not node.rows:
            raise TableParseError("模型表格 HTML 没有有效行")
        grid = layout_grid(node)
        if grid.n_cols <= 0:
            raise TableParseError("模型表格 HTML 列数为 0")
        if clue is not None:
            header_rows_raw = clue
        elif node.header_rows > 0:
            header_rows_raw = node.header_rows
        else:
            header_rows_raw = 1 if len(node.rows) > 1 else 0
        header_rows = max(
            0, min(int(header_rows_raw), 10, len(node.rows))
        )
        table_id = f"img-t-p{page_no}-{_safe_token(image_id)}"
        bbox = target.get("bbox")
        source = getattr(block, "source", None)
        if source is None or getattr(source, "page", None) is None:
            source = SourceRef(
                page=page_no,
                block_ids=[image_id],
                bbox=(
                    [round(float(value), 2) for value in bbox]
                    if bbox is not None
                    else None
                ),
            )
        caption = parsed.get("caption") or getattr(
            block, "caption", None
        )
        table_block = TableBlock(
            type="table",
            table_id=table_id,
            html=normalized,
            caption=caption or None,
            header_rows=header_rows,
            source=source,
            images={},
        )
        info = {
            "table_id": table_id,
            "rows": len(node.rows),
            "header_rows": header_rows,
            "grid_cols": grid.n_cols,
            "html_chars": len(normalized),
        }
        return table_block, info, ""
    except Exception as exc:
        return None, {}, str(exc) or type(exc).__name__


def _apply_figure_result(
    ctx: PassContext,
    target: Dict[str, Any],
    items: List[Dict[str, Any]],
    result: PassResult,
    warnings: List[IRWarning],
    config: Any,
) -> bool:
    item = items[int(target["item_index"])]
    block = item.get("block")
    record = target["record"]
    parsed = target["parsed"]
    page_no = int(target["page"])
    image_id = str(target["image_id"])
    if not isinstance(block, FigureBlock):
        reason = f"图片块 {image_id} 在文档中已不存在，v2 跳过"
        record.update(
            {
                "disposition": "unprocessed",
                "status": "not_found",
                "reason": reason,
            }
        )
        result.unresolved.append(
            SkippedItem(
                reason=reason,
                category=_IMAGE_CATEGORY,
                location=target["location"],
                detail={"page": page_no, "image_id": image_id},
            )
        )
        return False
    prov_old = dict(item.get("prov") or {})
    asset = str(
        target.get("asset") or prov_old.get("asset") or ""
    )
    old_source = str(prov_old.get("source") or "code")
    baseline_kind = str(prov_old.get("kind") or "")
    prompt_version = (
        f"{FIGURE_PROMPT_VERSION}+{PDF_IMAGE_PROMPT_VERSION}"
    )
    cache_hit = bool(target.get("cache_hit"))
    display = _display_text(parsed)
    content_kind = parsed["content_kind"]

    if content_kind == "table":
        table_block, info, rebuild_error = _rebuild_screenshot_table(
            target, block, parsed
        )
        if table_block is not None:
            table_id = str(info["table_id"])
            caption = table_block.caption or ""
            provenance = {
                "source": "model",
                "baseline_source": old_source,
                "baseline_kind": baseline_kind,
                "kind": "table",
                "page": page_no,
                "image_id": image_id,
                "baseline_image_id": image_id,
                "table_id": table_id,
                "block_table_id": table_id,
                "table_pass": "v2",
                "image_pass": "v2",
                "model_table": True,
                "model_figure": True,
                "image_table": True,
                "table_rebuilt": True,
                "content_kind": "table",
                "trigger_reasons": ["image_table_rebuild"],
                "header_rows": int(info["header_rows"]),
                "caption": caption,
                "html_chars": int(info["html_chars"]),
                "sha256": str(target.get("sha256") or ""),
                "cache_hit": cache_hit,
                "asset": asset,
                "prompt_version": prompt_version,
                "pdf_prompt_version": PDF_IMAGE_PROMPT_VERSION,
            }
            bbox = target.get("bbox")
            if bbox is not None:
                provenance["bbox"] = [
                    round(float(value), 2) for value in bbox
                ]
            item["block"] = table_block
            item["prov"] = provenance
            result.mutations.append(
                Mutation(
                    action="replace_figure_with_table",
                    location=target["location"],
                    category=_IMAGE_CATEGORY,
                    before={
                        "type": "figure",
                        "image_id": image_id,
                        "source": old_source,
                        "asset": str(prov_old.get("asset") or ""),
                    },
                    after={
                        "type": "table",
                        "table_id": table_id,
                        "rows": int(info["rows"]),
                        "header_rows": int(info["header_rows"]),
                        "html_chars": int(info["html_chars"]),
                    },
                    provenance={
                        "source": "image_pass",
                        "version": "v2",
                        "page": page_no,
                        "image_id": image_id,
                        "table_id": table_id,
                        "sha256": str(target.get("sha256") or ""),
                        "asset": asset,
                        "cache_hit": cache_hit,
                    },
                )
            )
            record.update(
                {
                    "disposition": "processed",
                    "status": "ok",
                    "reason": "",
                    "content_kind": "table",
                    "summary": display,
                    "ocr_text": parsed["ocr_text"],
                    "formula": parsed["formula"],
                    "caption": caption,
                    "table_rebuilt": True,
                    "mutation": "replace_figure_with_table",
                    "cache_hit": cache_hit,
                    "asset": asset,
                }
            )
            return True
        result.notes.append(
            f"图片 {image_id} 表格 HTML 无法重建为表格，"
            f"已保留图片并写入摘要: {rebuild_error}"
        )
        _append_warning(
            warnings,
            IRWarning(
                page=page_no,
                code="FIGURE_TABLE_REBUILD_FAILED",
                message=(
                    f"图片 {image_id} 表格 HTML 无法重建为表格，"
                    f"已保留图片并写入摘要: {rebuild_error}"
                ),
            ),
        )

    if target.get("rerendered") and target.get("local_path"):
        block.image_path = str(Path(target["local_path"]).resolve())
    old_summary = block.summary or ""
    old_caption = block.caption or ""
    caption = parsed.get("caption") or block.caption
    block.summary = display
    block.caption = caption
    if parsed.get("ocr_text"):
        block.ocr_text = parsed["ocr_text"]
    provenance = dict(prov_old)
    provenance.update(
        {
            "source": "model",
            "baseline_source": old_source,
            "baseline_kind": baseline_kind,
            "kind": "figure",
            "page": page_no,
            "image_id": image_id,
            "content_kind": content_kind,
            "image_pass": "v2",
            "model_figure": True,
            "caption": caption or "",
            "summary_chars": len(display),
            "ocr_chars": len(block.ocr_text or ""),
            "formula_chars": len(parsed["formula"]),
            "table_rebuilt": False,
            "sha256": str(target.get("sha256") or ""),
            "asset": asset,
            "cache_hit": cache_hit,
            "prompt_version": prompt_version,
            "pdf_prompt_version": PDF_IMAGE_PROMPT_VERSION,
        }
    )
    item["block"] = block
    item["prov"] = provenance
    action = "update_figure_summary"
    result.mutations.append(
        Mutation(
            action=action,
            location=target["location"],
            category=_IMAGE_CATEGORY,
            before={
                "type": "figure",
                "image_id": image_id,
                "summary_chars": len(old_summary),
                "caption": old_caption,
                "asset": str(prov_old.get("asset") or ""),
            },
            after={
                "type": "figure",
                "image_id": image_id,
                "content_kind": content_kind,
                "summary": display,
                "caption": caption or "",
                "summary_chars": len(display),
                "ocr_chars": len(block.ocr_text or ""),
                "table_rebuilt": False,
            },
            provenance={
                "source": "image_pass",
                "version": "v2",
                "page": page_no,
                "image_id": image_id,
                "sha256": str(target.get("sha256") or ""),
                "asset": asset,
                "cache_hit": cache_hit,
            },
        )
    )
    record.update(
        {
            "disposition": "processed",
            "status": "ok",
            "reason": "",
            "content_kind": content_kind,
            "summary": display,
            "ocr_text": block.ocr_text or "",
            "formula": parsed["formula"],
            "caption": caption or "",
            "table_rebuilt": False,
            "mutation": action,
            "cache_hit": cache_hit,
            "asset": asset,
        }
    )
    return True


def _apply_cell_result(
    target: Dict[str, Any],
    items: List[Dict[str, Any]],
    result: PassResult,
    warnings: List[IRWarning],
) -> bool:
    item = items[int(target["item_index"])]
    block = item.get("block")
    record = target["record"]
    parsed = target["parsed"]
    page_no = int(target["page"])
    image_id = str(target["image_id"])
    if not isinstance(block, TableBlock):
        reason = f"表格中的图片 {image_id} 已不存在，v2 跳过"
        record.update(
            {
                "disposition": "unprocessed",
                "status": "not_found",
                "reason": reason,
            }
        )
        result.unresolved.append(
            SkippedItem(
                reason=reason,
                category=_IMAGE_CATEGORY,
                location=target["location"],
                detail={"page": page_no, "image_id": image_id},
            )
        )
        return False
    display = _display_text(parsed)
    old_html = block.html or ""
    new_html, found = _append_text_to_cell_image(
        old_html, image_id, display
    )
    if not found:
        reason = (
            f"表格 {block.table_id or target.get('table_id') or ''} "
            f"中未找到图片 {image_id} 的 <img> 引用，v2 跳过摘要回填"
        )
        record.update(
            {
                "disposition": "unprocessed",
                "status": "ref_missing",
                "reason": reason,
            }
        )
        result.unresolved.append(
            SkippedItem(
                reason=reason,
                category=_IMAGE_CATEGORY,
                location=target["location"],
                detail={
                    "page": page_no,
                    "image_id": image_id,
                    "table_id": target.get("table_id") or "",
                },
            )
        )
        _append_warning(
            warnings,
            IRWarning(
                page=page_no,
                code="TABLE_CELL_IMAGE_REF_MISSING",
                message=reason,
            ),
        )
        return False
    try:
        normalized, node = analyze_table_html(
            new_html,
            header_rows=max(0, int(block.header_rows or 0)),
        )
        if not node.rows:
            raise TableParseError("表格 HTML 没有有效行")
    except Exception as exc:
        reason = (
            f"表格 {block.table_id or target.get('table_id') or ''} "
            f"单元格图片 {image_id} 摘要回填后 HTML 校验失败: {exc}"
        )
        record.update(
            {
                "disposition": "unprocessed",
                "status": "html_invalid",
                "reason": reason,
            }
        )
        result.unresolved.append(
            SkippedItem(
                reason=reason,
                category=_IMAGE_CATEGORY,
                location=target["location"],
                detail={
                    "page": page_no,
                    "image_id": image_id,
                    "table_id": target.get("table_id") or "",
                },
            )
        )
        _append_warning(
            warnings,
            IRWarning(
                page=page_no,
                code="TABLE_CELL_IMAGE_UPDATE_FAILED",
                message=reason,
            ),
        )
        return False
    block.html = normalized
    if target.get("rerendered") and target.get("local_path"):
        images = dict(block.images or {})
        images[image_id] = str(Path(target["local_path"]).resolve())
        block.images = images
    prov = dict(item.get("prov") or {})
    cell_results = (
        dict(prov.get("cell_image_results") or {})
        if isinstance(prov.get("cell_image_results"), dict)
        else {}
    )
    asset = str(target.get("asset") or "")
    cache_hit = bool(target.get("cache_hit"))
    cell_results[image_id] = {
        "disposition": "processed",
        "status": "ok",
        "content_kind": parsed["content_kind"],
        "caption": parsed["caption"],
        "summary": display,
        "ocr_text": parsed["ocr_text"],
        "formula": parsed["formula"],
        "sha256": str(target.get("sha256") or ""),
        "asset": asset,
        "cache_hit": cache_hit,
    }
    prov["cell_image_results"] = cell_results
    prov["cell_image_pass"] = "v2"
    if asset:
        rels = (
            dict(prov.get("cell_images") or {})
            if isinstance(prov.get("cell_images"), dict)
            else {}
        )
        rels[image_id] = asset
        prov["cell_images"] = rels
    item["prov"] = prov
    action = "append_table_cell_image_summary"
    result.mutations.append(
        Mutation(
            action=action,
            location=target["location"],
            category=_IMAGE_CATEGORY,
            before={
                "table_id": block.table_id,
                "image_id": image_id,
                "html_chars": len(old_html),
            },
            after={
                "table_id": block.table_id,
                "image_id": image_id,
                "content_kind": parsed["content_kind"],
                "summary": display,
                "ocr_text": parsed["ocr_text"],
                "html_chars": len(normalized),
            },
            provenance={
                "source": "image_pass",
                "version": "v2",
                "page": page_no,
                "table_id": block.table_id,
                "image_id": image_id,
                "sha256": str(target.get("sha256") or ""),
                "asset": asset,
                "cache_hit": cache_hit,
            },
        )
    )
    record.update(
        {
            "disposition": "processed",
            "status": "ok",
            "reason": "",
            "content_kind": parsed["content_kind"],
            "summary": display,
            "ocr_text": parsed["ocr_text"],
            "formula": parsed["formula"],
            "caption": parsed["caption"],
            "table_rebuilt": False,
            "mutation": action,
            "cache_hit": cache_hit,
            "asset": asset,
        }
    )
    return True


def _apply_failure(
    target: Dict[str, Any],
    result: PassResult,
    warnings: List[IRWarning],
) -> None:
    record = target["record"]
    status = str(target.get("error_status") or "model_failed")
    reason = str(target.get("error") or "模型调用失败")
    record.update(
        {
            "disposition": "unprocessed",
            "status": status,
            "reason": reason,
        }
    )
    detail = {
        "page": int(target["page"]),
        "image_id": str(target["image_id"]),
        "kind": target["type"],
        "table_id": str(target.get("table_id") or ""),
    }
    skipped = SkippedItem(
        reason=reason,
        category=_IMAGE_CATEGORY,
        location=target["location"],
        detail=detail,
    )
    if status in ("no_model_client", "budget_exhausted"):
        result.skipped.append(skipped)
        return
    result.unresolved.append(skipped)
    _append_warning(
        warnings,
        IRWarning(
            page=int(target["page"]),
            code="FIGURE_SUMMARY_FAILED",
            message=(
                f"图片块 {target['image_id']} 摘要失败: {reason}"
            ),
        ),
    )


class PdfImagePass(BasePass):
    """v2 图片趟：A 页图块摘要/OCR、截图表格重建与 v1 表格内图片回填。"""

    name = "image"
    version_id = "v2"

    def enabled(self, issues: Any, config: Any) -> bool:
        return bool(getattr(config, "enable_images", False))

    def run(self, ctx: PassContext) -> PassResult:
        result = PassResult()
        started = time.perf_counter()
        config = (
            ctx.config if ctx.config is not None else PdfSolverConfig()
        )
        if not bool(getattr(config, "enable_images", False)):
            result.skipped.append(
                SkippedItem(
                    reason="图片处理总开关未启用（enable_images=false）",
                    category="image",
                )
            )
            return result

        facts_data = _load_facts_data(ctx)
        code_pages = _code_pages(ctx, facts_data)
        document, items = _load_items(ctx)
        warnings: List[IRWarning] = []
        records: List[Dict[str, Any]] = []
        if document is None:
            result.unresolved.append(
                SkippedItem(
                    reason="缺少基线 document.json，无法执行 v2 图片趟",
                    category=_IMAGE_CATEGORY,
                )
            )
            result.extra["images"] = []
            result.extra["image_pass"] = {
                "targets": 0,
                "figure_targets": 0,
                "cell_targets": 0,
                "processed": 0,
                "already_processed": 0,
                "unprocessed": 0,
                "cache_hits": 0,
                "table_rebuilt": 0,
                "budget_exhausted": 0,
                "skipped_b_pages": [],
                "warnings": [],
                "prompt_version": (
                    f"{FIGURE_PROMPT_VERSION}+{PDF_IMAGE_PROMPT_VERSION}"
                ),
                "pdf_prompt_version": PDF_IMAGE_PROMPT_VERSION,
                "figure_prompt_version": FIGURE_PROMPT_VERSION,
                "images": [],
            }
            return result

        targets, records, skipped_b_pages = _collect_targets(
            items, code_pages, facts_data, result
        )
        figure_targets = sum(
            1 for item in targets if item["type"] == "figure"
        )
        cell_targets = sum(
            1 for item in targets if item["type"] == "cell_image"
        )
        if not targets:
            result.notes.append(
                "无需要 v2 处理的图片区域，保留原版"
            )
            result.extra["images"] = records
            result.extra["image_pass"] = {
                "targets": 0,
                "figure_targets": 0,
                "cell_targets": 0,
                "processed": 0,
                "already_processed": sum(
                    1
                    for item in records
                    if item.get("disposition") == "already_processed"
                ),
                "unprocessed": 0,
                "cache_hits": 0,
                "table_rebuilt": 0,
                "budget_exhausted": 0,
                "skipped_b_pages": sorted(set(skipped_b_pages)),
                "warnings": [],
                "prompt_version": (
                    f"{FIGURE_PROMPT_VERSION}+{PDF_IMAGE_PROMPT_VERSION}"
                ),
                "pdf_prompt_version": PDF_IMAGE_PROMPT_VERSION,
                "figure_prompt_version": FIGURE_PROMPT_VERSION,
                "images": records,
            }
            return result

        stats = result.model_calls
        pdf: Optional[pymupdf.Document] = None
        try:
            try:
                pdf = pymupdf.open(str(Path(ctx.source_docx)))
            except Exception:
                pdf = None

            pending: List[Dict[str, Any]] = []
            for target in targets:
                if _resolve_target_asset(
                    ctx, target, pdf, result, warnings
                ):
                    pending.append(target)
        finally:
            if pdf is not None:
                pdf.close()

        cache_root = ctx.work_dir / ".cache" / "summaries"
        if pending:
            client = ctx.model_client
            client_available = client is not None and callable(
                getattr(client, "analyze_image", None)
            )
            fingerprint = _cache_fingerprint(client, config)
            prepared: List[Dict[str, Any]] = []
            for target in pending:
                key = summary_cache_key(
                    str(target["sha256"]), fingerprint
                )
                target["cache_key"] = key
                cached = _read_cache_entry(
                    cache_root / f"{key}.json",
                    str(target.get("fallback_kind") or "photo"),
                )
                if cached is not None:
                    target["parsed"] = cached
                    target["cache_hit"] = True
                    stats.cache_hits += 1
                else:
                    prepared.append(target)

            if prepared and not client_available:
                one_reason = "模型客户端未提供或不可用，v2 跳过图片处理"
                for target in prepared:
                    target["error"] = one_reason
                    target["error_status"] = "no_model_client"
            elif prepared:
                max_calls = int(
                    getattr(config, "image_summary_max_calls", 50)
                    or 0
                )
                concurrency = max(
                    1,
                    int(
                        getattr(config, "figure_concurrency", 1) or 1
                    ),
                )
                groups: List[
                    Tuple[str, List[Dict[str, Any]]]
                ] = []
                grouped: Dict[str, List[Dict[str, Any]]] = {}
                for target in prepared:
                    digest = str(target["sha256"])
                    if digest in grouped:
                        grouped[digest].append(target)
                    else:
                        bucket = [target]
                        grouped[digest] = bucket
                        groups.append((digest, bucket))
                jobs: List[
                    Tuple[str, List[Dict[str, Any]], Dict[str, Any]]
                ] = []
                for digest, bucket in groups:
                    if stats.calls >= max_calls:
                        reason = (
                            "图片模型调用预算已用尽"
                            f"（image_summary_max_calls={max_calls}）"
                        )
                        for target in bucket:
                            target["error"] = reason
                            target["error_status"] = (
                                "budget_exhausted"
                            )
                        continue
                    stats.calls += 1
                    jobs.append((digest, bucket, bucket[0]))

                def call_model(
                    job: Tuple[
                        str, List[Dict[str, Any]], Dict[str, Any]
                    ]
                ) -> Tuple[Optional[str], str, float]:
                    _digest, _bucket, rep = job
                    prompt = _build_image_prompt(rep, config)
                    call_started = time.perf_counter()
                    try:
                        raw = client.analyze_image(
                            Path(str(rep["local_path"])), prompt
                        )
                        return raw, "", time.perf_counter() - call_started
                    except Exception as exc:
                        return (
                            None,
                            (
                                "模型调用失败: "
                                f"{type(exc).__name__}: {exc}"
                            ),
                            time.perf_counter() - call_started,
                        )

                if concurrency > 1 and len(jobs) > 1:
                    with ThreadPoolExecutor(
                        max_workers=min(concurrency, len(jobs))
                    ) as pool:
                        call_results = list(pool.map(call_model, jobs))
                else:
                    call_results = [
                        call_model(job) for job in jobs
                    ]
                for job, call_result in zip(jobs, call_results):
                    digest, bucket, rep = job
                    raw, error, duration = call_result
                    stats.duration_seconds += duration
                    if error:
                        stats.failures += 1
                        for target in bucket:
                            target["error"] = error
                            target["error_status"] = "model_failed"
                        continue
                    try:
                        parsed = _parse_pdf_image_response(
                            raw,
                            fallback_kind=str(
                                rep.get("fallback_kind") or "photo"
                            ),
                        )
                    except _ModelResponseError as exc:
                        stats.failures += 1
                        parse_error = (
                            f"模型返回无法解析: {exc}"
                        )
                        for target in bucket:
                            target["error"] = parse_error
                            target["error_status"] = (
                                "model_response_invalid"
                            )
                        continue
                    _write_cache_entry(
                        cache_root
                        / f"{str(rep['cache_key'])}.json",
                        rep,
                        parsed,
                        digest,
                        fingerprint,
                        str(rep["cache_key"]),
                    )
                    for position, target in enumerate(bucket):
                        target["parsed"] = parsed
                        target["cache_hit"] = position > 0
                        if position > 0:
                            stats.cache_hits += 1

        touched = False
        processed_count = 0
        table_rebuilt = 0
        for target in pending:
            if "parsed" in target:
                if target["type"] == "figure":
                    changed = _apply_figure_result(
                        ctx,
                        target,
                        items,
                        result,
                        warnings,
                        config,
                    )
                else:
                    changed = _apply_cell_result(
                        target, items, result, warnings
                    )
                if changed:
                    touched = True
                    processed_count += 1
                    if target["record"].get("table_rebuilt"):
                        table_rebuilt += 1
            else:
                _apply_failure(target, result, warnings)

        for warning in warnings:
            _append_warning(document.warnings, warning)
        processed_count = sum(
            1
            for item in records
            if item.get("disposition") == "processed"
        )
        already_count = sum(
            1
            for item in records
            if item.get("disposition") == "already_processed"
        )
        unprocessed_count = sum(
            1
            for item in records
            if item.get("disposition") == "unprocessed"
        )
        table_rebuilt = sum(
            1 for item in records if item.get("table_rebuilt")
        )
        budget_exhausted = sum(
            1
            for item in records
            if item.get("status") == "budget_exhausted"
        )
        stats.duration_seconds = round(stats.duration_seconds, 3)
        result.extra["images"] = records
        result.extra["image_pass"] = {
            "targets": len(targets),
            "figure_targets": figure_targets,
            "cell_targets": cell_targets,
            "processed": processed_count,
            "already_processed": already_count,
            "unprocessed": unprocessed_count,
            "cache_hits": int(stats.cache_hits),
            "table_rebuilt": table_rebuilt,
            "budget_exhausted": budget_exhausted,
            "skipped_b_pages": sorted(set(skipped_b_pages)),
            "warnings": [
                warning.model_dump(mode="json")
                for warning in warnings
            ],
            "prompt_version": (
                f"{FIGURE_PROMPT_VERSION}+{PDF_IMAGE_PROMPT_VERSION}"
            ),
            "pdf_prompt_version": PDF_IMAGE_PROMPT_VERSION,
            "figure_prompt_version": FIGURE_PROMPT_VERSION,
            "images": records,
        }
        if processed_count or already_count or unprocessed_count:
            result.notes.append(
                f"v2 图片趟处理 {processed_count} 张，表格重建 "
                f"{table_rebuilt} 张，已处理 {already_count} 张，"
                f"未处理 {unprocessed_count} 张"
            )
        if touched:
            _claim_issue_categories(
                ctx,
                ["pdf_images"],
                result.issues_consumed,
                set(),
            )
        if not touched:
            return result
        for index, item in enumerate(items):
            item["prov"]["index"] = index
        document.blocks = [item["block"] for item in items]
        write_pdf_document_docx(
            document,
            Path(ctx.output_docx),
            config,
            figure_text_mode="both",
            figure_ocr_text=bool(
                getattr(config, "figure_ocr_text", False)
            ),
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
