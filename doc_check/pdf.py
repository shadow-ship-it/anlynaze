# -*- coding: utf-8 -*-
"""PDF 检测：优先从共享 pymupdf pdf_facts 派生，缺失 pymupdf 时回退 pdfplumber。

迁移后各类问题的 locator 均为显示坐标（page + bbox）：
- heading_as_body: {kind: line, page, bbox, text_hash, text, ...}
- pdf_images:      一条汇总 + items[{page, bbox, xref, kind: bitmap|vector}]
- nested_table:    {kind: table, page, bboxes: [outer, inner], ...}
- cross_page_table:{kind: table, pages: [p, p+1], bboxes: [...], ...}
- unruled_table:   {kind: table, page, bbox, ruled: false, ...}
- scanned_pdf / landscape_pdf: {kind: document, pages: [...]}

pdf_images 口径变化说明：旧实现统计每页嵌入位图；现改为 facts 的
image_candidates（含矢量聚类，已过滤页眉页脚装饰与文字覆盖截图）。
"""

import hashlib
import math
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .checks import Checks
from .deps import HAS_PDFPLUMBER, HAS_PYMUPDF, pdfplumber
from .errors import CheckError
from .headings import heading_text_cue
from .logging_setup import LOG
from .models import Issue

SCANNED_TEXT_CHAR_THRESHOLD = 15
PDF_DOC_MAJORITY_RATIO = 0.6


def _bbox_contains(outer: Sequence[float], inner: Sequence[float],
                   margin: float = 2.0) -> bool:
    return (outer[0] - margin <= inner[0]
            and outer[1] - margin <= inner[1]
            and outer[2] + margin >= inner[2]
            and outer[3] + margin >= inner[3])


def _bbox_list(value: Any) -> Optional[List[float]]:
    if value is None:
        return None
    try:
        numbers = [round(float(item), 2) for item in value]
    except (TypeError, ValueError):
        return None
    return numbers if len(numbers) == 4 else None


def _pdf_text_hash(text: str) -> str:
    normalized = " ".join((text or "").replace("\u00a0", " ").split())
    digest = hashlib.sha1(normalized.encode("utf-8")).hexdigest()
    return "sha1:" + digest


# ---------------------------------------------------------------------------
# pdf_facts 派生（pymupdf，优先路径）
# ---------------------------------------------------------------------------


def _page_center_in_tables(
    x: float, y: float, tables: Sequence[Any]
) -> bool:
    for table in tables or []:
        bbox = _bbox_list(getattr(table, "bbox", None))
        if bbox is None:
            continue
        if bbox[0] <= x <= bbox[2] and bbox[1] <= y <= bbox[3]:
            return True
    return False


def _facts_scanned_pages(facts: Any) -> List[Any]:
    pages: List[Any] = []
    for page in facts.pages:
        if int(getattr(page, "char_count", 0) or 0) >= SCANNED_TEXT_CHAR_THRESHOLD:
            continue
        has_image = bool(getattr(page, "full_page_image", False)) or bool(
            getattr(page, "image_candidates", None)
        )
        if has_image:
            pages.append(page)
    return pages


def _facts_scanned_issue(facts: Any) -> Optional[Issue]:
    total = int(getattr(facts, "page_count", 0) or len(facts.pages))
    pages = _facts_scanned_pages(facts)
    if not total or len(pages) < max(
        1, int(math.ceil(total * PDF_DOC_MAJORITY_RATIO))
    ):
        return None
    numbers = [int(page.page) for page in pages]
    details = [
        {
            "page": int(page.page),
            "bbox": [0.0, 0.0, round(float(page.width_pt), 2),
                     round(float(page.height_pt), 2)],
            "char_count": int(page.char_count),
            "full_page_image": bool(page.full_page_image),
            "image_count": len(page.image_candidates or []),
        }
        for page in pages
    ]
    return Issue(
        category="scanned_pdf",
        location="全文",
        detail="疑似扫描件：%d/%d 页几乎没有可提取文字（第 %s 页）" % (
            len(numbers), total,
            "、".join(str(item) for item in numbers[:20])
            + ("…" if len(numbers) > 20 else ""),
        ),
        locator={
            "kind": "document",
            "pages": numbers,
            "total_pages": total,
            "page_details": details,
        },
    )


def _facts_landscape_issue(facts: Any) -> Optional[Issue]:
    pages = list(facts.pages)
    total = len(pages) or int(getattr(facts, "page_count", 0) or 0)
    if not total:
        return None
    landscape = [
        page for page in pages
        if float(page.width_pt) > float(page.height_pt)
    ]
    if len(landscape) < max(
        1, int(math.ceil(total * PDF_DOC_MAJORITY_RATIO))
    ):
        return None
    numbers = [int(page.page) for page in landscape]
    return Issue(
        category="landscape_pdf",
        location="全文",
        detail="疑似横版页面 / PPT 转 PDF：%d/%d 页为横向（第 %s 页）" % (
            len(numbers), total,
            "、".join(str(item) for item in numbers[:20])
            + ("…" if len(numbers) > 20 else ""),
        ),
        locator={
            "kind": "document",
            "pages": numbers,
            "total_pages": total,
            "page_details": [
                {
                    "page": int(page.page),
                    "bbox": [0.0, 0.0, round(float(page.width_pt), 2),
                             round(float(page.height_pt), 2)],
                    "width_pt": round(float(page.width_pt), 2),
                    "height_pt": round(float(page.height_pt), 2),
                }
                for page in landscape
            ],
        },
    )


def _facts_image_items(
    facts: Any,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    items: List[Dict[str, Any]] = []
    page_counts: List[Dict[str, Any]] = []
    for page in facts.pages:
        candidates = list(getattr(page, "image_candidates", None) or [])
        if not candidates:
            continue
        page_no = int(page.page)
        page_counts.append({"page": page_no, "count": len(candidates)})
        for candidate in candidates:
            items.append({
                "page": page_no,
                "image_id": str(getattr(candidate, "image_id", "") or ""),
                "bbox": _bbox_list(getattr(candidate, "bbox", None)),
                "xref": int(getattr(candidate, "xref", 0) or 0),
                "kind": str(getattr(candidate, "kind", "") or "bitmap"),
                "in_table": bool(getattr(candidate, "in_table", False)),
            })
    return items, page_counts


def _facts_images_issue(facts: Any) -> Optional[Issue]:
    items, page_counts = _facts_image_items(facts)
    if not items:
        return None
    return Issue(
        category="pdf_images",
        location="全文",
        detail="包含图片：第 %s 页（共 %d 张）" % (
            "、".join(
                "%d页%d张" % (item["page"], item["count"])
                for item in page_counts[:20]
            ) + ("…" if len(page_counts) > 20 else ""),
            len(items),
        ),
        locator={
            "kind": "images",
            "pages": [item["page"] for item in page_counts],
            "page_counts": page_counts,
            "total": len(items),
            "items": items,
        },
    )


def _facts_heading_as_body_issues(facts: Any) -> List[Issue]:
    if not facts.pages:
        return []
    try:
        from file_parser.pdf.facts import HEADER_FOOTER_RATIO
    except Exception:
        HEADER_FOOTER_RATIO = 0.08

    toc_pages = {
        int(item) for item in (getattr(facts, "toc_pages", None) or [])
    }
    records: List[Tuple[int, Any, str, float, bool, bool]] = []
    size_counter: Counter = Counter()
    for page in facts.pages:
        page_no = int(page.page)
        if page_no in toc_pages or bool(getattr(page, "toc_hint", False)):
            continue
        tables = list(getattr(page, "tables", None) or [])
        width = float(getattr(page, "width_pt", 0.0) or 0.0)
        height = float(getattr(page, "height_pt", 0.0) or 0.0)
        for line in getattr(page, "lines", None) or []:
            text = str(getattr(line, "text", "") or "").strip()
            if not text:
                continue
            bbox = _bbox_list(getattr(line, "bbox", None))
            if bbox is None:
                continue
            center_x = (bbox[0] + bbox[2]) / 2.0
            center_y = (bbox[1] + bbox[3]) / 2.0
            if height > 0 and (
                center_y < height * HEADER_FOOTER_RATIO
                or center_y > height * (1.0 - HEADER_FOOTER_RATIO)
            ):
                continue
            if _page_center_in_tables(center_x, center_y, tables):
                continue
            size = float(getattr(line, "font_size", 0.0) or 0.0)
            bold = bool(getattr(line, "bold", False))
            centered = bool(
                width > 0 and abs(center_x - width / 2.0) < 24.0
            )
            records.append((page_no, line, text, size, bold, centered))
            size_counter[round(size * 2) / 2] += len(text)
    if not records or not size_counter:
        return []
    body_size = float(size_counter.most_common(1)[0][0])
    cues: List[Tuple[int, Any, str, float, bool, bool, List[str]]] = []
    styled_heading_exists = False
    for page_no, line, text, size, bold, centered in records:
        cue = heading_text_cue(
            text, bold=bold, size=size, body_size=body_size,
            centered=centered,
        )
        cues.append((page_no, line, text, size, bold, centered, cue))
        if cue and (bold or size > body_size + 1.0):
            styled_heading_exists = True
    if not styled_heading_exists:
        return []
    found: List[Issue] = []
    for page_no, line, text, size, bold, _centered, cue in cues:
        if bold or size > body_size + 1.0:
            continue
        if not any(reason in ("编号样式", "常见标题词") for reason in cue):
            continue
        bbox = _bbox_list(getattr(line, "bbox", None))
        found.append(Issue(
            category="heading_as_body",
            location="第 %d 页" % page_no,
            detail="疑似标题使用正文字号/未加粗（%s）：%s" % (
                "、".join(cue),
                text[:40] + ("…" if len(text) > 40 else ""),
            ),
            locator={
                "kind": "line",
                "page": page_no,
                "bbox": bbox,
                "text_hash": _pdf_text_hash(text),
                "text": text,
                "font_size": size,
                "bold": bold,
                "reasons": list(cue),
                "source": "pdf_facts",
            },
        ))
    return found


def _facts_nested_table_issues(facts: Any) -> List[Issue]:
    tables_by_page: Dict[int, Dict[str, Any]] = {}
    for page in facts.pages:
        page_no = int(page.page)
        tables_by_page[page_no] = {
            str(table.table_id): table
            for table in (getattr(page, "tables", None) or [])
        }
    found: List[Issue] = []
    seen: set = set()
    for pair in getattr(facts, "nested_pairs", None) or []:
        if not isinstance(pair, dict):
            continue
        try:
            page_no = int(pair.get("page"))
        except (TypeError, ValueError):
            continue
        outer_id = str(pair.get("outer") or "")
        inner_id = str(pair.get("inner") or "")
        if not outer_id or not inner_id or outer_id == inner_id:
            continue
        key = (page_no, outer_id, inner_id)
        if key in seen:
            continue
        seen.add(key)
        outer = tables_by_page.get(page_no, {}).get(outer_id)
        inner = tables_by_page.get(page_no, {}).get(inner_id)
        outer_bbox = _bbox_list(getattr(outer, "bbox", None))
        inner_bbox = _bbox_list(getattr(inner, "bbox", None))
        found.append(Issue(
            category="nested_table",
            location="第 %d 页" % page_no,
            detail=(
                "疑似嵌套表格：一个表格区域位于另一个表格内部"
                "（%s 包含 %s）" % (outer_id, inner_id)
            ),
            locator={
                "kind": "table",
                "page": page_no,
                "table_id": outer_id,
                "nested_table_id": inner_id,
                "table_ids": [outer_id, inner_id],
                "bbox": outer_bbox,
                "bboxes": [outer_bbox, inner_bbox],
                "strategy": str(getattr(outer, "strategy", "") or ""),
            },
        ))
    return found


def _facts_cross_page_table_issues(facts: Any) -> List[Issue]:
    tables_by_page: Dict[int, Dict[str, Any]] = {}
    for page in facts.pages:
        page_no = int(page.page)
        tables_by_page[page_no] = {
            str(table.table_id): table
            for table in (getattr(page, "tables", None) or [])
        }
    found: List[Issue] = []
    seen: set = set()
    for pair in getattr(facts, "cross_page_pairs", None) or []:
        if not isinstance(pair, dict):
            continue
        try:
            page_a = int(pair.get("page_a"))
            page_b = int(pair.get("page_b"))
        except (TypeError, ValueError):
            continue
        table_a_id = str(pair.get("table_a") or "")
        table_b_id = str(pair.get("table_b") or "")
        key = (page_a, table_a_id, page_b, table_b_id)
        if key in seen:
            continue
        seen.add(key)
        table_a = tables_by_page.get(page_a, {}).get(table_a_id)
        table_b = tables_by_page.get(page_b, {}).get(table_b_id)
        bbox_a = _bbox_list(getattr(table_a, "bbox", None))
        bbox_b = _bbox_list(getattr(table_b, "bbox", None))
        try:
            col_count = int(pair.get("col_count") or 0)
        except (TypeError, ValueError):
            col_count = 0
        if not col_count and table_a is not None:
            col_count = int(getattr(table_a, "col_count", 0) or 0)
        detail = "疑似跨页表格：表格贴底并在下一页顶部继续"
        if col_count:
            detail += "（%d 列）" % col_count
        found.append(Issue(
            category="cross_page_table",
            location="第 %d-%d 页" % (page_a, page_b),
            detail=detail,
            locator={
                "kind": "table",
                "page": page_a,
                "pages": [page_a, page_b],
                "table_id": table_a_id,
                "table_ids": [table_a_id, table_b_id],
                "bbox": bbox_a,
                "bboxes": [bbox_a, bbox_b],
                "col_count": col_count,
                "overlap_ratio": pair.get("overlap_ratio"),
            },
        ))
    return found


def _suspect_bbox_from_page(page: Any) -> Optional[List[float]]:
    evidence = getattr(page, "suspect_evidence", None) or {}
    boxes: List[List[float]] = []
    for line in evidence.get("lines") or []:
        if not isinstance(line, dict):
            continue
        bbox = _bbox_list(line.get("bbox"))
        if bbox is not None:
            boxes.append(bbox)
    if not boxes:
        return None
    return [
        round(min(item[0] for item in boxes), 2),
        round(min(item[1] for item in boxes), 2),
        round(max(item[2] for item in boxes), 2),
        round(max(item[3] for item in boxes), 2),
    ]


def _facts_unruled_table_issues(facts: Any) -> List[Issue]:
    found: List[Issue] = []
    for page in facts.pages:
        page_no = int(page.page)
        tables = {
            str(table.table_id): table
            for table in (getattr(page, "tables", None) or [])
        }
        candidates: List[Tuple[float, float, str, Issue]] = []
        for table_id in getattr(page, "borderless_table_ids", None) or []:
            tid = str(table_id)
            table = tables.get(tid)
            if table is None:
                continue
            bbox = _bbox_list(getattr(table, "bbox", None))
            row_count = int(getattr(table, "row_count", 0) or 0)
            col_count = int(getattr(table, "col_count", 0) or 0)
            detail = "疑似无框线表：未检测到完整框线"
            if row_count or col_count:
                detail += "（%d 行 %d 列）" % (row_count, col_count)
            locator = {
                "kind": "table",
                "page": page_no,
                "table_id": tid,
                "bbox": bbox,
                "ruled": False,
                "strategy": str(getattr(table, "strategy", "") or "text"),
                "source": "borderless",
                "row_count": row_count,
                "col_count": col_count,
                "header_ambiguous": bool(
                    getattr(table, "header_ambiguous", False)
                ),
                "cell_images": int(getattr(table, "cell_images", 0) or 0),
            }
            issue = Issue(
                category="unruled_table",
                location="第 %d 页" % page_no,
                detail=detail,
                locator=locator,
            )
            y = bbox[1] if bbox else 0.0
            x = bbox[0] if bbox else 0.0
            candidates.append((y, x, tid, issue))
        if bool(getattr(page, "suspect_undetected_table", False)):
            bbox = _suspect_bbox_from_page(page)
            if bbox is not None:
                evidence = getattr(page, "suspect_evidence", None) or {}
                aligned = int(evidence.get("aligned_columns") or 0)
                line_count = len(evidence.get("lines") or [])
                tid = "suspect-p%d-1" % page_no
                detail = "疑似未检出表格：连续多行文本按列对齐"
                if aligned:
                    detail += "（%d 列对齐，%d 行）" % (aligned, line_count)
                locator = {
                    "kind": "table",
                    "page": page_no,
                    "table_id": tid,
                    "bbox": bbox,
                    "ruled": False,
                    "strategy": "suspect",
                    "source": "suspect",
                    "aligned_columns": aligned,
                    "line_count": line_count,
                }
                issue = Issue(
                    category="unruled_table",
                    location="第 %d 页" % page_no,
                    detail=detail,
                    locator=locator,
                )
                candidates.append((bbox[1], bbox[0], tid, issue))
        candidates.sort(key=lambda item: (item[0], item[1], item[2]))
        found.extend(item[3] for item in candidates)
    return found


def _issues_from_facts(facts: Any, checks: Checks) -> List[Issue]:
    issues: List[Issue] = []
    if checks.scanned:
        scanned = _facts_scanned_issue(facts)
        if scanned is not None:
            issues.append(scanned)
    if checks.landscape:
        landscape = _facts_landscape_issue(facts)
        if landscape is not None:
            issues.append(landscape)
    if checks.images:
        images = _facts_images_issue(facts)
        if images is not None:
            issues.append(images)
    if checks.headings:
        issues.extend(_facts_heading_as_body_issues(facts))
    if checks.nested_enabled():
        issues.extend(_facts_nested_table_issues(facts))
    if checks.cross_page_enabled():
        issues.extend(_facts_cross_page_table_issues(facts))
    unruled_enabled = getattr(checks, "unruled_enabled", None)
    if callable(unruled_enabled):
        if unruled_enabled():
            issues.extend(_facts_unruled_table_issues(facts))
    elif checks.tables:
        issues.extend(_facts_unruled_table_issues(facts))
    return issues


def _load_pdf_facts(path: Path) -> Optional[Any]:
    if not HAS_PYMUPDF:
        return None
    try:
        from file_parser.pdf.facts import build_pdf_facts
    except ImportError:
        return None
    return build_pdf_facts(path)


# ---------------------------------------------------------------------------
# pdfplumber 回退路径（保留旧实现，pymupdf 不可用时使用）
# ---------------------------------------------------------------------------


def _pdf_lines(page: Any) -> List[Tuple[str, float, bool, bool]]:
    """返回 (文本, 字号, 是否粗体, 是否居中)。"""
    result: List[Tuple[str, float, bool, bool]] = []
    try:
        raw_lines = page.extract_text_lines(return_chars=True)
    except Exception:
        raw_lines = []
    bold_markers = ("bold", "black", "heavy", "semibold")
    for line in raw_lines:
        text = (line.get("text") or "").strip()
        chars = line.get("chars") or []
        if not text or not chars:
            continue
        # 单次遍历收集字号、粗体与横向边界，避免反复扫描同一批字符。
        size = 0.0
        bold = False
        x0 = x1 = None
        for char in chars:
            try:
                size = max(size, float(char.get("size") or 0))
            except (TypeError, ValueError):
                pass
            if not bold:
                font = str(char.get("fontname") or "").lower()
                bold = any(marker in font for marker in bold_markers)
            try:
                left = float(char["x0"])
                right = float(char["x1"])
            except (KeyError, TypeError, ValueError):
                continue
            x0 = left if x0 is None else min(x0, left)
            x1 = right if x1 is None else max(x1, right)
        if x0 is None or x1 is None:
            centered = False
        else:
            centered = abs(((x0 + x1) / 2) - float(page.width) / 2) < 24
        result.append((text, size, bold, centered))
    return result


def _landscape_issue(
    pages_info: Sequence[Tuple[float, float, List[Dict[str, Any]]]],
) -> Optional[Issue]:
    """大部分页面为横向时判为问题（大概率是 PPT 转出的 PDF）。"""
    total = len(pages_info)
    if not total:
        return None
    landscape = [index for index, (width, height, _infos)
                 in enumerate(pages_info, 1) if width > height]
    if len(landscape) < max(
        1, int(math.ceil(total * PDF_DOC_MAJORITY_RATIO))
    ):
        return None
    return Issue(
        category="landscape_pdf",
        location="全文",
        detail="疑似横版页面 / PPT 转 PDF：%d/%d 页为横向（第 %s 页）" % (
            len(landscape), total,
            "、".join(str(item) for item in landscape[:20])
            + ("…" if len(landscape) > 20 else ""),
        ),
        locator={
            "kind": "document",
            "pages": landscape,
            "total_pages": total,
        },
    )


def _scanned_pdf_issue(total: int, scanned_pages: Sequence[int]) -> Optional[Issue]:
    if total and len(scanned_pages) >= max(
        1, int(math.ceil(total * PDF_DOC_MAJORITY_RATIO))
    ):
        return Issue(
            category="scanned_pdf",
            location="全文",
            detail="疑似扫描件：%d/%d 页几乎没有可提取文字（第 %s 页）" % (
                len(scanned_pages), total,
                "、".join(str(item) for item in scanned_pages[:20])
                + ("…" if len(scanned_pages) > 20 else ""),
            ),
            locator={
                "kind": "document",
                "pages": list(scanned_pages),
                "total_pages": total,
            },
        )
    return None


def _pdf_images_issue(
    image_pages: Sequence[Tuple[int, int]],
) -> Optional[Issue]:
    if not image_pages:
        return None
    total = sum(int(item[1]) for item in image_pages)
    return Issue(
        category="pdf_images",
        location="全文",
        detail="包含图片：第 %s 页（共 %d 张）" % (
            "、".join("%d页%d张" % item for item in image_pages[:20])
            + ("…" if len(image_pages) > 20 else ""),
            total,
        ),
        locator={
            "kind": "images",
            "pages": [int(item[0]) for item in image_pages],
            "page_counts": [
                {"page": int(item[0]), "count": int(item[1])}
                for item in image_pages
            ],
            "total": total,
        },
    )


def _pdf_heading_as_body_issues(
    page_lines: Sequence[Tuple[int, str, float, bool, bool]],
    size_counter: Counter,
) -> List[Issue]:
    if not page_lines or not size_counter:
        return []
    body_size = float(size_counter.most_common(1)[0][0])
    cues = [
        heading_text_cue(text, bold=bold, size=size,
                         body_size=body_size, centered=centered)
        for _page, text, size, bold, centered in page_lines
    ]
    styled_heading_exists = any(
        (size > body_size + 1.0 or bold) and bool(cue)
        for cue, (_page, _text, size, bold, _centered)
        in zip(cues, page_lines)
    )
    if not styled_heading_exists:
        return []
    found: List[Issue] = []
    for cue, (page_no, text, size, bold, _centered) in zip(cues, page_lines):
        if bold or size > body_size + 1.0:
            continue
        if not any(reason in ("编号样式", "常见标题词") for reason in cue):
            continue
        found.append(Issue(
            category="heading_as_body",
            location="第 %d 页" % page_no,
            detail="疑似标题使用正文字号/未加粗（%s）：%s" % (
                "、".join(cue),
                text[:40] + ("…" if len(text) > 40 else ""),
            ),
            locator={
                "kind": "line",
                "page": page_no,
                "text": text,
                "text_hash": _pdf_text_hash(text),
                "reasons": list(cue),
            },
        ))
    return found


def _pdf_nested_table_issues(
    pages_info: Sequence[Tuple[float, float, List[Dict[str, Any]]]],
) -> List[Issue]:
    found: List[Issue] = []
    for page_no, (_width, _height, infos) in enumerate(pages_info, 1):
        for first in infos:
            contained = [
                second for second in infos
                if second is not first
                and _bbox_contains(first["bbox"], second["bbox"])
            ]
            if contained:
                inner = contained[0]
                found.append(Issue(
                    category="nested_table",
                    location="第 %d 页" % page_no,
                    detail="疑似嵌套表格：一个表格区域位于另一个表格内部",
                    locator={
                        "kind": "table",
                        "page": page_no,
                        "bbox": _bbox_list(first.get("bbox")),
                        "bboxes": [
                            _bbox_list(first.get("bbox")),
                            _bbox_list(inner.get("bbox")),
                        ],
                    },
                ))
    return found


def _pdf_cross_page_table_issues(
    pages_info: Sequence[Tuple[float, float, List[Dict[str, Any]]]],
) -> List[Issue]:
    found: List[Issue] = []
    for index in range(len(pages_info) - 1):
        _w1, h1, current = pages_info[index]
        _w2, h2, following = pages_info[index + 1]
        if not current or not following:
            continue
        last = max(current, key=lambda item: item["bbox"][3])
        first = min(following, key=lambda item: item["bbox"][1])
        if last["bbox"][3] < h1 * 0.88 or first["bbox"][1] > h2 * 0.12:
            continue
        if last["cols"] < 2 or last["cols"] != first["cols"]:
            continue
        overlap = (min(last["bbox"][2], first["bbox"][2])
                   - max(last["bbox"][0], first["bbox"][0]))
        width = min(last["bbox"][2] - last["bbox"][0],
                    first["bbox"][2] - first["bbox"][0])
        if width > 0 and overlap / width >= 0.6:
            found.append(Issue(
                category="cross_page_table",
                location="第 %d-%d 页" % (index + 1, index + 2),
                detail="疑似跨页表格：表格贴底并在下一页顶部继续（%d 列）"
                       % last["cols"],
                locator={
                    "kind": "table",
                    "page": index + 1,
                    "pages": [index + 1, index + 2],
                    "bbox": _bbox_list(last.get("bbox")),
                    "bboxes": [
                        _bbox_list(last.get("bbox")),
                        _bbox_list(first.get("bbox")),
                    ],
                    "col_count": last["cols"],
                },
            ))
    return found


@dataclass
class _PdfScan:
    total: int = 0
    page_lines: List[Tuple[int, str, float, bool, bool]] = field(
        default_factory=list
    )
    size_counter: Counter = field(default_factory=Counter)
    scanned_pages: List[int] = field(default_factory=list)
    image_pages: List[Tuple[int, int]] = field(default_factory=list)
    pages_info: List[Tuple[float, float, List[Dict[str, Any]]]] = field(
        default_factory=list
    )


def _collect_pdf_scan(path: Path) -> _PdfScan:
    """一次遍历 PDF，收集文字、图片、表格和页面尺寸信息。"""
    if not HAS_PDFPLUMBER:
        raise CheckError("缺少 pdfplumber，请运行 pip install pdfplumber")
    scan = _PdfScan()
    try:
        with pdfplumber.open(str(path)) as pdf:
            scan.total = len(pdf.pages)
            for page in pdf.pages:
                page_no = page.page_number
                text = (page.extract_text() or "").strip()
                try:
                    images = page.images or []
                except Exception:
                    images = []
                if images:
                    scan.image_pages.append((page_no, len(images)))

                area = max(1.0, float(page.width) * float(page.height))
                covered = 0.0
                for image in images:
                    try:
                        width = float(image["x1"]) - float(image["x0"])
                        height = float(image["bottom"]) - float(image["top"])
                        covered += max(0.0, width) * max(0.0, height)
                    except Exception:
                        pass
                covered = min(covered, area)
                if len(text) < SCANNED_TEXT_CHAR_THRESHOLD and (
                    images or covered > area * 0.2
                ):
                    scan.scanned_pages.append(page_no)

                for line_text, size, bold, centered in _pdf_lines(page):
                    scan.size_counter[round(size * 2) / 2] += len(line_text)
                    scan.page_lines.append(
                        (page_no, line_text, size, bold, centered)
                    )

                table_infos: List[Dict[str, Any]] = []
                try:
                    tables = page.find_tables()
                except Exception as exc:
                    LOG.debug("第 %d 页表格识别失败: %s", page_no, exc)
                    tables = []
                for table in tables:
                    try:
                        columns = len(table.columns)
                    except Exception:
                        columns = 0
                    if not columns and table.rows:
                        try:
                            columns = len(table.rows[0].cells)
                        except Exception:
                            columns = 0
                    table_infos.append({"bbox": tuple(table.bbox),
                                        "cols": columns})
                scan.pages_info.append(
                    (float(page.width), float(page.height), table_infos)
                )
    except CheckError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise CheckError("PDF 解析失败（可能已加密或损坏）：%s" % exc)
    return scan


def _inspect_pdf_legacy(
    path: Path, checks: Checks
) -> Tuple[List[Issue], List[str]]:
    scan = _collect_pdf_scan(path)
    issues: List[Issue] = []
    total = scan.total
    page_lines = scan.page_lines
    size_counter = scan.size_counter
    scanned_pages = scan.scanned_pages
    image_pages = scan.image_pages
    pages_info = scan.pages_info

    if checks.scanned:
        scanned = _scanned_pdf_issue(total, scanned_pages)
        if scanned is not None:
            issues.append(scanned)

    # 横版页面（大概率是 PPT 转出的 PDF）
    if checks.landscape:
        landscape = _landscape_issue(pages_info)
        if landscape is not None:
            issues.append(landscape)

    if checks.images:
        images = _pdf_images_issue(image_pages)
        if images is not None:
            issues.append(images)

    if checks.headings:
        issues.extend(_pdf_heading_as_body_issues(page_lines, size_counter))
    if checks.nested_enabled():
        issues.extend(_pdf_nested_table_issues(pages_info))
    if checks.cross_page_enabled():
        issues.extend(_pdf_cross_page_table_issues(pages_info))
    notes = [
        "detector: pdfplumber（pymupdf/pdf_facts 不可用，回退旧路径）"
    ]
    return issues, notes


def inspect_pdf(path: Path,
                checks: Optional[Checks] = None) -> Tuple[List[Issue], List[str]]:
    if checks is None:
        checks = Checks()
    facts: Optional[Any] = None
    if HAS_PYMUPDF:
        try:
            facts = _load_pdf_facts(path)
        except Exception as exc:  # noqa: BLE001
            raise CheckError("PDF 解析失败（可能已加密或损坏）：%s" % exc)
    if facts is not None:
        issues = _issues_from_facts(facts, checks)
        notes = [
            "detector: pymupdf (pdf_facts %s)"
            % str(getattr(facts, "facts_version", "") or "unknown")
        ]
        if checks.images:
            notes.append(
                "pdf_images 口径: pdf_facts.image_candidates"
                "（含矢量聚类，已过滤页眉页脚装饰）"
            )
        return issues, notes
    return _inspect_pdf_legacy(path, checks)
