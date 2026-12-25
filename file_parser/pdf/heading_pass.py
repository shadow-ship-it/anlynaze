from __future__ import annotations

import copy
import hashlib
import json
import re
import time
from collections import Counter
from pathlib import Path
from statistics import median
from typing import Any, Dict, List, Optional, Sequence, Tuple

from doc2llm.pdf2img.layout import PageLayout, SpanInfo, TextCandidate
from doc2llm.pdf2img.toc import TocEntry, parse_toc
from doc2llm.schema import (
    Document,
    HeadingBlock,
    ListBlock,
    PageBreakBlock,
    ParagraphBlock,
    Run,
    SourceRef,
)

from doc_check.headings import heading_text_cue

from ..docx.heading_pass import _parse_llm_response
from ..layout import write_json_atomic
from ..models import Mutation, PassResult, QualityGateResult, SkippedItem
from ..passes import BasePass, PassContext
from ..report import problem_stats
from .baseline import write_pdf_document_docx
from .config import PdfSolverConfig
from .facts import build_pdf_facts
from .gates import classify_document
from .table_pass import (
    _as_bbox,
    _block_bbox,
    _center_in,
    _code_pages,
    _item_page,
    _load_facts_data,
    _load_items,
)

PDF_HEADING_PROMPT_VERSION = "pdf-heading-v1"
_PDF_HEADING_CACHE_VERSION = "v1"
_HEADING_CATEGORY = "heading_as_body"
_BATCH_SIZE = 20
_MAX_LEVEL = 6
_MAX_TEXT_LEN = 80

_PAGE_LOCATION_RE = re.compile(r"第\s*(\d+)(?:\s*[-~—–]\s*\d+)?\s*页")
_NUM_DOT_SPACE_RE = re.compile(r"(?<=\d)\s*\.\s*(?=\d)")


def _clean_heading_text(text: Any) -> str:
    value = " ".join(str(text or "").split())
    return _NUM_DOT_SPACE_RE.sub(".", value)

_PDF_HEADING_PROMPT = (
    "你是文档结构分析助手。以下候选来自 PDF A 类页的文本层与标题检测/门禁结果。\n"
    "请判断每个候选行是否为标题，并给出标题层级（1~6）。\n"
    "只依据给定的 PDF 文本与格式元数据判断，不要改写或生成正文；"
    "表格内文字、图/表题注、正文句子不是标题。\n"
    "文档现有标题层级画像：{profile}\n"
    "原 PDF 目录提示（可能为空，仅供参考）：{toc_hint}\n"
    "候选段落：\n{candidates}\n"
    "仅输出一个 JSON 对象，不要输出 markdown 或额外说明，格式："
    '{{"results":[{{"id":"0","is_heading":true,"level":1}},'
    '{{"id":"1","is_heading":false}}]}}\n'
    "规则：is_heading=false 表示正文/非标题；is_heading=true 时 level 必须为 1~6 的整数；"
    "目录提示仅在可信时参考，若与候选不符则以候选本身为准。"
)


def _load_cache(path) -> Dict[str, Any]:
    if not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def _normalize_cached_pdf(raw: Any) -> Optional[Dict[str, Any]]:
    if not isinstance(raw, dict):
        return None
    is_heading = raw.get("is_heading")
    if not isinstance(is_heading, bool):
        return None
    if not is_heading:
        return {"is_heading": False, "level": None}
    level_raw = raw.get("level")
    if isinstance(level_raw, bool):
        return None
    try:
        level = int(level_raw)
    except (TypeError, ValueError):
        return None
    if not 1 <= level <= _MAX_LEVEL:
        return None
    return {"is_heading": True, "level": level}


def _cache_key(
    text: str,
    meta: Dict[str, Any],
    profile_sig: str,
) -> str:
    from ..docx.toc import normalize_match_text

    payload = "|".join(
        (
            _PDF_HEADING_CACHE_VERSION,
            normalize_match_text(text),
            f"fs={round(float(meta.get('font_size') or 0.0), 2)}",
            f"b={int(bool(meta.get('bold')))}",
            f"c={int(bool(meta.get('centered')))}",
            profile_sig,
        )
    )
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()


def _issue_page(issue: Any) -> Optional[int]:
    locator = issue.locator if isinstance(issue.locator, dict) else {}
    for key in ("page", "pdf_page", "page_no"):
        value = locator.get(key)
        if isinstance(value, bool) or value in (None, ""):
            continue
        try:
            return int(value)
        except (TypeError, ValueError):
            continue
    for text in (issue.location, issue.detail):
        match = _PAGE_LOCATION_RE.search(str(text or ""))
        if match:
            return int(match.group(1))
    return None


def _issue_target_text(issue: Any) -> str:
    locator = issue.locator if isinstance(issue.locator, dict) else {}
    for key in ("text", "line_text", "target_text", "title"):
        value = locator.get(key)
        if isinstance(value, str) and value.strip():
            return value.strip()
    raw = str(issue.detail or "").strip()
    if not raw:
        return ""
    text = ""
    if "）：" in raw:
        text = raw.split("）：", 1)[1]
    else:
        colon = max(raw.rfind("："), raw.rfind(":"))
        if colon >= 0:
            text = raw[colon + 1 :]
    text = text.strip()
    while text.endswith(("…", "...")):
        text = text[:-1].rstrip()
    return text.strip()


def _issue_bbox(issue: Any) -> Optional[Tuple[float, float, float, float]]:
    locator = issue.locator if isinstance(issue.locator, dict) else {}
    for key in ("bbox", "line_bbox", "target_bbox"):
        bbox = _as_bbox(locator.get(key))
        if bbox is not None:
            return bbox
    return None


def _page_facts_map(facts_data: Dict[str, Any]) -> Dict[int, Dict[str, Any]]:
    result: Dict[int, Dict[str, Any]] = {}
    for page in facts_data.get("pages") or []:
        if not isinstance(page, dict) or page.get("page") is None:
            continue
        try:
            page_no = int(page.get("page"))
        except (TypeError, ValueError):
            continue
        result[page_no] = page
    return result


def _page_lines_map(facts_data: Dict[str, Any]) -> Dict[int, List[dict]]:
    result: Dict[int, List[dict]] = {}
    for page_no, page in _page_facts_map(facts_data).items():
        lines = []
        for raw in page.get("lines") or []:
            if not isinstance(raw, dict):
                continue
            text = str(raw.get("text") or "").strip()
            bbox = _as_bbox(raw.get("bbox"))
            if not text or bbox is None:
                continue
            item = dict(raw)
            item["text"] = text
            item["_bbox"] = bbox
            lines.append(item)
        lines.sort(key=lambda item: (item["_bbox"][1], item["_bbox"][0]))
        result[page_no] = lines
    return result


def _force_heading_pages(
    ctx: PassContext, facts_data: Dict[str, Any]
) -> set:
    baseline = ctx.baseline or {}
    raw = baseline.get("force_heading_pages")
    if isinstance(raw, list):
        pages = set()
        for item in raw:
            try:
                pages.add(int(item))
            except (TypeError, ValueError):
                continue
        return pages
    routing_path = ctx.work_dir / "routing.json"
    if routing_path.is_file():
        try:
            routing = json.loads(routing_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            routing = {}
        pages = set()
        for item in (routing.get("pages") if isinstance(routing, dict) else []) or []:
            if not isinstance(item, dict):
                continue
            if not item.get("force_heading_pass"):
                continue
            if item.get("route") not in (None, "", "code"):
                continue
            try:
                pages.add(int(item.get("page")))
            except (TypeError, ValueError):
                continue
        return pages
    try:
        facts = build_pdf_facts(ctx.source_docx)
        decision = classify_document(facts, ctx.config)
        return {
            int(item.page) for item in decision.pages if item.force_heading_pass
        }
    except Exception:
        return set()


def _page_body_size(lines: Sequence[dict]) -> float:
    sizes = []
    for line in lines:
        try:
            size = float(line.get("font_size") or 0.0)
        except (TypeError, ValueError):
            size = 0.0
        if size > 0:
            sizes.append(round(size * 2.0) / 2.0)
    if not sizes:
        return 0.0
    counts = Counter(sizes)
    return float(counts.most_common(1)[0][0])


def _is_centered_bbox(
    bbox: Sequence[float], page_width: float
) -> bool:
    if page_width <= 0:
        return False
    left, _, right, _ = bbox
    if (right - left) >= page_width * 0.8:
        return False
    center = (left + right) / 2.0
    return abs(center - page_width / 2.0) <= page_width * 0.08


def _block_flat_text(block: Any) -> str:
    if isinstance(block, ListBlock):
        return "\n".join(str(item or "") for item in (block.items or []))
    runs = getattr(block, "runs", None) or []
    joined = "".join(str(getattr(run, "text", "") or "") for run in runs)
    if joined:
        return joined
    return str(getattr(block, "text", "") or "")


def _split_text_lines(text: str) -> List[Dict[str, Any]]:
    result: List[Dict[str, Any]] = []
    length = len(text)
    start = 0
    while start <= length:
        newline = text.find("\n", start)
        if newline == -1:
            raw = text[start:length]
            end = length
        else:
            raw = text[start:newline]
            end = newline
        raw = raw.rstrip("\r")
        left = len(raw) - len(raw.lstrip())
        right = len(raw.rstrip())
        if right > left:
            result.append(
                {
                    "index": len(result),
                    "text": raw[left:right],
                    "start": start + left,
                    "end": start + right,
                    "bbox": None,
                    "page_line": None,
                }
            )
        if newline == -1:
            break
        start = newline + 1
    return result


def _segments_from_facts(
    flat_text: str, inner_lines: Sequence[Tuple[dict, str, Tuple[float, float, float, float]]]
) -> List[Dict[str, Any]]:
    orig_indices = [
        index for index, char in enumerate(flat_text) if not char.isspace()
    ]
    compact_text = "".join(flat_text[index] for index in orig_indices)
    if not compact_text:
        return []
    segments: List[Dict[str, Any]] = []
    cursor = 0
    for line, line_text, line_bbox in inner_lines:
        compact_line = "".join(line_text.split())
        if not compact_line:
            continue
        found = compact_text.find(compact_line, cursor)
        if found < 0:
            found = compact_text.find(compact_line)
        if found < 0:
            start_pos = cursor
            end_pos = min(len(compact_text), cursor + len(compact_line))
        else:
            start_pos = found
            end_pos = found + len(compact_line)
        if end_pos <= start_pos or start_pos >= len(orig_indices):
            continue
        start_orig = orig_indices[start_pos]
        end_orig = orig_indices[min(end_pos, len(orig_indices)) - 1] + 1
        segment_text = flat_text[start_orig:end_orig].strip() or line_text
        segments.append(
            {
                "index": len(segments),
                "text": segment_text,
                "start": start_orig,
                "end": end_orig,
                "bbox": line_bbox,
                "page_line": line,
            }
        )
        cursor = max(cursor, end_pos)
    return segments


def _attach_fact_lines_for_list(
    segments: List[Dict[str, Any]],
    inner_lines: Sequence[Tuple[dict, str, Tuple[float, float, float, float]]],
) -> None:
    cursor = 0
    for segment in segments:
        compact_seg = "".join(segment["text"].split())
        if not compact_seg:
            continue
        for index in range(cursor, len(inner_lines)):
            line, line_text, line_bbox = inner_lines[index]
            compact_line = "".join(line_text.split())
            if not compact_line:
                continue
            if compact_seg in compact_line or compact_line in compact_seg:
                segment["bbox"] = line_bbox
                segment["page_line"] = line
                cursor = index + 1
                break


def _block_segments(
    block: Any,
    block_bbox: Optional[Sequence[float]],
    page_lines: Sequence[dict],
) -> List[Dict[str, Any]]:
    if isinstance(block, ListBlock):
        items = [str(item or "") for item in (block.items or [])]
        segments: List[Dict[str, Any]] = []
        cursor = 0
        for item in items:
            text = item.strip()
            start = cursor
            end = cursor + len(item)
            if text:
                segments.append(
                    {
                        "index": len(segments),
                        "text": text,
                        "start": start,
                        "end": end,
                        "bbox": None,
                        "page_line": None,
                    }
                )
            cursor += len(item) + 1
        inner_lines = []
        for line in page_lines:
            line_text = str(line.get("text") or "").strip()
            line_bbox = line.get("_bbox") or _as_bbox(line.get("bbox"))
            if not line_text or line_bbox is None:
                continue
            if block_bbox and not _center_in(line_bbox, block_bbox, margin=2.5):
                continue
            inner_lines.append((line, line_text, line_bbox))
        _attach_fact_lines_for_list(segments, inner_lines)
        for segment in segments:
            if segment["bbox"] is None:
                segment["bbox"] = block_bbox
        return segments

    flat_text = _block_flat_text(block)
    if not flat_text.strip():
        return []
    inner_lines = []
    for line in page_lines:
        line_text = str(line.get("text") or "").strip()
        line_bbox = line.get("_bbox") or _as_bbox(line.get("bbox"))
        if not line_text or line_bbox is None:
            continue
        if block_bbox and not _center_in(line_bbox, block_bbox, margin=2.5):
            continue
        inner_lines.append((line, line_text, line_bbox))
    inner_lines.sort(key=lambda item: (item[2][1], item[2][0]))
    if inner_lines:
        segments = _segments_from_facts(flat_text, inner_lines)
        if segments:
            return segments
    segments = _split_text_lines(flat_text)
    if not segments and flat_text.strip():
        segments = [
            {
                "index": 0,
                "text": flat_text.strip(),
                "start": 0,
                "end": len(flat_text),
                "bbox": block_bbox,
                "page_line": None,
            }
        ]
    for segment in segments:
        if segment["bbox"] is None:
            segment["bbox"] = block_bbox
    return segments


def _line_meta(
    segment: Dict[str, Any],
    block: Any,
    page_facts: Dict[str, Any],
) -> Dict[str, Any]:
    page_line = segment.get("page_line") or {}
    bbox = segment.get("bbox") or _as_bbox(page_line.get("bbox"))
    if bbox is None:
        bbox = _block_bbox(block)
    font_size = page_line.get("font_size")
    try:
        font_size = float(font_size) if font_size is not None else 0.0
    except (TypeError, ValueError):
        font_size = 0.0
    if font_size <= 0:
        sizes = []
        for run in getattr(block, "runs", None) or []:
            try:
                value = float(getattr(run, "size_pt", 0) or 0)
            except (TypeError, ValueError):
                value = 0.0
            if value > 0:
                sizes.append(value)
        font_size = float(median(sizes)) if sizes else 0.0
    bold = bool(page_line.get("bold"))
    if not bold:
        runs = getattr(block, "runs", None) or []
        bold_runs = [run for run in runs if bool(getattr(run, "bold", False))]
        if runs and len(bold_runs) >= max(1, len(runs) // 2):
            bold = True
    width_pt = 0.0
    try:
        width_pt = float(page_facts.get("width_pt") or 0.0)
    except (TypeError, ValueError):
        width_pt = 0.0
    centered = bool(bbox) and _is_centered_bbox(bbox, width_pt)
    return {
        "font_size": round(font_size, 2),
        "bold": bold,
        "centered": centered,
        "bbox": list(bbox) if bbox else None,
        "width_pt": width_pt,
    }


def _line_context(
    page_lines: Sequence[dict],
    segment: Dict[str, Any],
) -> Tuple[str, str]:
    if not page_lines:
        return "", ""
    target_bbox = segment.get("bbox")
    target_text = segment.get("text") or ""
    index = -1
    best_distance = None
    for pos, line in enumerate(page_lines):
        bbox = line.get("_bbox") or _as_bbox(line.get("bbox"))
        if not bbox:
            continue
        line_text_norm = " ".join(str(line.get("text") or "").split())
        target_text_norm = " ".join(target_text.split())
        if line_text_norm == target_text_norm:
            if not target_bbox:
                index = pos
                break
            distance = abs(bbox[1] - target_bbox[1]) + abs(bbox[0] - target_bbox[0])
            if best_distance is None or distance < best_distance:
                best_distance = distance
                index = pos
        elif target_bbox and not target_text:
            if _center_in(bbox, target_bbox, margin=2.5):
                index = pos
                break
    before = ""
    after = ""
    if index >= 0:
        for pos in range(index - 1, -1, -1):
            text = " ".join(str(page_lines[pos].get("text") or "").split())
            if text:
                before = text[:120]
                break
        for pos in range(index + 1, len(page_lines)):
            text = " ".join(str(page_lines[pos].get("text") or "").split())
            if text:
                after = text[:120]
                break
    return before, after


def _line_in_table(
    page_facts: Dict[str, Any], bbox: Optional[Sequence[float]]
) -> bool:
    if bbox is None:
        return False
    for raw in page_facts.get("tables") or []:
        if not isinstance(raw, dict):
            continue
        table_bbox = _as_bbox(raw.get("bbox"))
        if table_bbox and _center_in(bbox, table_bbox):
            return True
    return False


def _toc_from_facts(
    facts_data: Dict[str, Any],
) -> Tuple[List[int], List[TocEntry]]:
    layouts: Dict[int, PageLayout] = {}
    for page_no, page in _page_facts_map(facts_data).items():
        candidates: List[TextCandidate] = []
        for index, line in enumerate(page.get("lines") or []):
            if not isinstance(line, dict):
                continue
            text = str(line.get("text") or "").strip()
            bbox = _as_bbox(line.get("bbox"))
            if not text or bbox is None:
                continue
            try:
                size = float(line.get("font_size") or 0.0)
            except (TypeError, ValueError):
                size = 0.0
            bold = bool(line.get("bold"))
            span = SpanInfo(
                text=text,
                bbox=tuple(bbox),
                size=size,
                font="",
                flags=16 if bold else 0,
                color=0,
                line_no=0,
            )
            candidates.append(
                TextCandidate(
                    block_id=f"p{page_no}-l{index + 1}",
                    bbox=tuple(bbox),
                    text=text,
                    font_size=size,
                    bold=bold,
                    font="",
                    spans=[span],
                )
            )
        try:
            width_pt = float(page.get("width_pt") or 0.0)
            height_pt = float(page.get("height_pt") or 0.0)
            rotation = int(page.get("rotation") or 0)
            char_count = int(page.get("char_count") or 0)
        except (TypeError, ValueError):
            width_pt = height_pt = 0.0
            rotation = char_count = 0
        layouts[page_no] = PageLayout(
            page=page_no,
            width_pt=width_pt,
            height_pt=height_pt,
            rotation=rotation,
            char_count=char_count,
            text_candidates=candidates,
            image_candidates=[],
        )
    if not layouts:
        return [], []
    try:
        toc_pages, entries = parse_toc(layouts)
    except Exception:
        return [], []
    pages = [int(page) for page in (toc_pages or [])]
    return pages, list(entries or [])


def _toc_hint_text(entries: Sequence[TocEntry]) -> str:
    if not entries:
        return "无"
    compact = "；".join(
        f"{entry.title}({entry.level}级)" for entry in entries[:20]
    )
    suffix = "；……" if len(entries) > 20 else ""
    return f"共 {len(entries)} 条：{compact}{suffix}"


def _match_toc_entry(
    text: str,
    entries: Sequence[TocEntry],
    used: set,
    threshold: float,
    excluded: Optional[set] = None,
) -> Tuple[Optional[Tuple[int, TocEntry, float]], bool]:
    from ..docx.heading_structure import (
        _match_score_normalized,
        normalize_match_text,
    )

    excluded = excluded or set()
    text_norm = normalize_match_text(text)
    scored: List[Tuple[float, int, TocEntry]] = []
    running_best = 0.0
    for index, entry in enumerate(entries):
        if index in used or index in excluded:
            continue
        score = _match_score_normalized(
            text_norm,
            normalize_match_text(entry.title),
            running_best - 1e-6,
        )
        if score > 0:
            scored.append((score, index, entry))
            if score > running_best:
                running_best = score
    if not scored:
        return None, False
    scored.sort(key=lambda item: item[0], reverse=True)
    best_score, best_index, best_entry = scored[0]
    if best_score < threshold:
        return None, False
    if len(scored) > 1 and abs(scored[1][0] - best_score) < 1e-6:
        return None, True
    return (best_index, best_entry, best_score), False


def _validate_pdf_toc_entries(entries: Sequence[TocEntry]) -> Dict[int, str]:
    from ..docx.toc import normalize_match_text

    invalid: Dict[int, str] = {}
    groups: Dict[str, List[Tuple[int, int]]] = {}
    for index, entry in enumerate(entries):
        try:
            level = int(entry.level)
        except (TypeError, ValueError):
            level = 0
        if not 1 <= level <= 9:
            invalid[index] = "目录条目层级非法"
        key = normalize_match_text(entry.title)
        if key:
            groups.setdefault(key, []).append((index, level))
    for values in groups.values():
        levels = {level for _index, level in values}
        if len(values) > 1 and len(levels) > 1:
            for index, _level in values:
                invalid[index] = "目录中同一目标出现冲突层级"
    return invalid


def _heading_profile(items: Sequence[Dict[str, Any]], code_pages: set) -> str:
    counts: Counter = Counter()
    for item in items:
        block = item.get("block")
        if not isinstance(block, HeadingBlock):
            continue
        page = _item_page(item)
        prov = item.get("prov") or {}
        if page is not None and page not in code_pages:
            continue
        if str(prov.get("source") or "code") != "code":
            continue
        if str(prov.get("heading_pass") or "") == "v3":
            continue
        try:
            level = int(block.level)
        except (TypeError, ValueError):
            continue
        if 1 <= level <= _MAX_LEVEL:
            counts[level] += 1
    if not counts:
        return "无"
    return "；".join(
        f"{level}级标题={counts[level]} 处"
        for level in sorted(counts)
    )


def _profile_signature(profile_text: str) -> str:
    return hashlib.sha1(profile_text.encode("utf-8")).hexdigest()[:12]


def _block_identifier(block: Any, prov: Dict[str, Any], page_no: int) -> str:
    if getattr(block, "id", ""):
        return str(block.id)
    block_id = str(prov.get("block_id") or "")
    if block_id:
        return block_id
    source = getattr(block, "source", None)
    if source is not None and getattr(source, "block_ids", None):
        return str(source.block_ids[0])
    return f"p{page_no}-{getattr(block, 'type', 'block')}"


def _base_record(
    *,
    item_index: int,
    block: Any,
    prov: Dict[str, Any],
    page_no: Optional[int],
    line_index: Optional[int],
    text: str,
    locator: Optional[Dict[str, Any]],
    issue: Any = None,
    bbox: Optional[Sequence[float]] = None,
) -> Dict[str, Any]:
    level_before = (
        int(block.level) if isinstance(block, HeadingBlock) else None
    )
    if isinstance(block, HeadingBlock):
        style_before = f"Heading {level_before}"
    elif isinstance(block, ListBlock):
        style_before = "List"
    else:
        style_before = "Normal"
    return {
        "paragraph": None,
        "page": page_no,
        "block_index": item_index,
        "block_id": _block_identifier(block, prov, page_no or 0),
        "line_index": line_index,
        "text": _clean_heading_text(text),
        "source": str(prov.get("source") or "code"),
        "locator": copy.deepcopy(locator) if isinstance(locator, dict) else {},
        "issue_location": issue.location if issue is not None else "",
        "toc_level": None,
        "llm_level": None,
        "level_before": level_before,
        "level": None,
        "style_before": style_before,
        "style_after": "",
        "matched_by": "",
        "cache_hit": False,
        "disposition": "unprocessed",
        "status": "",
        "reason": "",
        "bbox": list(bbox) if bbox else None,
    }


def _skip_record(
    record: Dict[str, Any],
    result: PassResult,
    *,
    status: str,
    reason: str,
    page_no: Optional[int],
    category: str = _HEADING_CATEGORY,
    location: str = "",
    unresolved: bool = False,
) -> None:
    record["disposition"] = "unprocessed"
    record["status"] = status
    record["reason"] = reason
    item = SkippedItem(
        reason=reason,
        category=category,
        location=location or (f"第 {page_no} 页" if page_no else ""),
        detail={
            "page": page_no,
            "text": record.get("text", ""),
            "block_id": record.get("block_id", ""),
            "line_index": record.get("line_index"),
        },
    )
    if unresolved:
        result.unresolved.append(item)
    else:
        result.skipped.append(item)


def _slice_runs(
    runs: Sequence[Run], start: int, end: int
) -> List[Run]:
    pieces: List[Run] = []
    cursor = 0
    for run in runs or []:
        text = str(run.text or "")
        run_start = cursor
        run_end = cursor + len(text)
        cursor = run_end
        left = max(start, run_start)
        right = min(end, run_end)
        if right <= left:
            continue
        piece = text[left - run_start : right - run_start]
        if piece:
            pieces.append(run.model_copy(update={"text": piece}))
    while pieces:
        trimmed = pieces[0].text.lstrip()
        if trimmed:
            pieces[0] = pieces[0].model_copy(update={"text": trimmed})
            break
        pieces.pop(0)
    while pieces:
        trimmed = pieces[-1].text.rstrip()
        if trimmed:
            pieces[-1] = pieces[-1].model_copy(update={"text": trimmed})
            break
        pieces.pop()
    return pieces


def _clear_run_formatting(runs: Sequence[Run]) -> List[Run]:
    return [Run(text=str(run.text or "")) for run in runs if run.text]


def _heading_runs(
    runs: Sequence[Run],
    *,
    clear_direct_formatting: bool,
) -> List[Run]:
    if clear_direct_formatting:
        return _clear_run_formatting(runs)
    return [run.model_copy() for run in runs]


def _bbox_union(
    boxes: Sequence[Optional[Sequence[float]]],
) -> Optional[List[float]]:
    valid = [box for box in boxes if box is not None and len(box) == 4]
    if not valid:
        return None
    return [
        round(min(float(box[0]) for box in valid), 2),
        round(min(float(box[1]) for box in valid), 2),
        round(max(float(box[2]) for box in valid), 2),
        round(max(float(box[3]) for box in valid), 2),
    ]


def _copy_style(block: Any):
    style = getattr(block, "style", None)
    if style is None:
        return None
    return style.model_copy()


def _centered_style(block: Any, meta: Dict[str, Any]):
    style = _copy_style(block)
    if meta.get("centered"):
        if style is None:
            from doc2llm.schema import ParagraphStyle

            style = ParagraphStyle(align="center")
        elif getattr(style, "align", None) is None:
            style = style.model_copy(update={"align": "center"})
    return style


class PdfHeadingPass(BasePass):
    name = "heading"
    version_id = "v3"

    def enabled(self, issues: Any, config: Any) -> bool:
        return bool(getattr(config, "enable_headings", False))

    def run(self, ctx: PassContext) -> PassResult:
        started = time.perf_counter()
        result = PassResult()
        config = ctx.config
        facts_data = _load_facts_data(ctx)
        code_pages = _code_pages(ctx, facts_data)
        force_pages = _force_heading_pages(ctx, facts_data)
        page_facts = _page_facts_map(facts_data)
        lines_by_page = _page_lines_map(facts_data)
        document, items = _load_items(ctx)
        if document is None:
            result.extra["headings"] = []
            result.extra["heading_pass"] = {
                "targets": 0,
                "processed": 0,
                "unprocessed": 0,
                "cache_hits": 0,
                "budget_exhausted": 0,
                "force_pages": sorted(force_pages),
                "skipped_b_pages": [],
                "warnings": [],
                "prompt_version": PDF_HEADING_PROMPT_VERSION,
                "headings": [],
            }
            result.notes.append("缺少 document.json，v3 标题趟跳过")
            return result

        records: List[Dict[str, Any]] = []
        targets: List[Dict[str, Any]] = []
        targets_by_key: Dict[Tuple[int, int], Dict[str, Any]] = {}
        skipped_b_pages = set()
        headings = [item for item in items if isinstance(item, dict)]
        profile_text = _heading_profile(items, code_pages)
        profile_sig = _profile_signature(profile_text)
        toc_pages, toc_entries = _toc_from_facts(facts_data)
        toc_enabled = bool(getattr(config, "enable_toc_heading_levels", False))
        strict_toc = bool(toc_enabled and toc_entries)
        relevel_b_pages = bool(
            getattr(config, "relevel_b_pages", False)
        )
        invalid_toc_entries = (
            _validate_pdf_toc_entries(toc_entries) if strict_toc else {}
        )
        if invalid_toc_entries:
            for index in sorted(invalid_toc_entries):
                entry = toc_entries[index]
                result.unresolved.append(
                    SkippedItem(
                        reason=f"目录条目无效：{invalid_toc_entries[index]}",
                        category="toc",
                        location=f"第 {entry.page_no} 页（目录）",
                        detail={
                            "code": "toc_entry_unresolved",
                            "text": entry.title,
                            "level": entry.level,
                            "page": entry.page_no,
                            "reason": invalid_toc_entries[index],
                        },
                    )
                )
        try:
            match_threshold = float(getattr(config, "match_threshold", 0.8))
        except (TypeError, ValueError):
            match_threshold = 0.8

        segment_cache: Dict[int, List[Dict[str, Any]]] = {}

        def segments_for(item_index: int, item: Dict[str, Any]) -> List[Dict[str, Any]]:
            if item_index not in segment_cache:
                block = item.get("block")
                page_no = _item_page(item)
                if (
                    relevel_b_pages
                    and page_no is not None
                    and page_no not in code_pages
                    and isinstance(block, HeadingBlock)
                ):
                    flat = str(block.text or _block_flat_text(block) or "")
                    text = flat.strip()
                    segment_cache[item_index] = (
                        [
                            {
                                "index": 0,
                                "text": text,
                                "start": 0,
                                "end": len(flat),
                                "bbox": _block_bbox(block),
                                "page_line": None,
                            }
                        ]
                        if text
                        else []
                    )
                else:
                    segment_cache[item_index] = _block_segments(
                        block,
                        _block_bbox(block),
                        lines_by_page.get(page_no or -1, []),
                    )
            return segment_cache[item_index]

        eligible_cache: Dict[Tuple[int, int], Dict[str, Any]] = {}
        eligible_by_page: Dict[int, List[Dict[str, Any]]] = {}

        def build_eligible_sources() -> None:
            for item_index, item in enumerate(items):
                block = item.get("block")
                if not isinstance(
                    block, (ParagraphBlock, HeadingBlock, ListBlock)
                ):
                    continue
                page_no = _item_page(item)
                if page_no is None:
                    continue
                prov = item.get("prov") or {}
                if page_no not in code_pages:
                    if not (
                        relevel_b_pages
                        and isinstance(block, HeadingBlock)
                    ):
                        continue
                elif str(prov.get("source") or "code") != "code":
                    continue
                segments = segments_for(item_index, item)
                for segment in segments:
                    if not str(segment.get("text") or "").strip():
                        continue
                    key = (item_index, int(segment["index"]))
                    if key in eligible_cache:
                        continue
                    meta = _line_meta(
                        segment, block, page_facts.get(page_no, {})
                    )
                    context_before, context_after = _line_context(
                        lines_by_page.get(page_no, []), segment
                    )
                    entry = {
                        "key": key,
                        "item_index": item_index,
                        "item": item,
                        "block": block,
                        "prov": prov,
                        "page": page_no,
                        "segment": segment,
                        "meta": meta,
                        "context_before": context_before,
                        "context_after": context_after,
                        "already_processed": (
                            str(prov.get("heading_pass") or "") == "v3"
                        ),
                    }
                    eligible_cache[key] = entry
                    eligible_by_page.setdefault(page_no, []).append(entry)

        def eligible_target_sources() -> List[Dict[str, Any]]:
            if not eligible_cache:
                build_eligible_sources()
            return list(eligible_cache.values())

        def eligible_sources_for_page(page_no: int) -> List[Dict[str, Any]]:
            if not eligible_cache:
                build_eligible_sources()
            return eligible_by_page.get(int(page_no), [])

        def make_target(
            source: Dict[str, Any],
            *,
            issue: Any = None,
            locator: Optional[Dict[str, Any]] = None,
        ) -> Dict[str, Any]:
            key = source["key"]
            existing = targets_by_key.get(key)
            if existing is not None:
                if issue is not None:
                    existing["issues"].append(issue)
                    if existing.get("issue") is None:
                        existing["issue"] = issue
                        existing["record"]["issue_location"] = issue.location
                        existing["record"]["locator"] = copy.deepcopy(
                            issue.locator or {}
                        )
                return existing
            block = source["block"]
            prov = source["prov"]
            page_no = source["page"]
            segment = source["segment"]
            meta = source["meta"]
            record = _base_record(
                item_index=source["item_index"],
                block=block,
                prov=prov,
                page_no=page_no,
                line_index=int(segment["index"]),
                text=str(segment.get("text") or ""),
                locator=locator if locator is not None else issue.locator if issue else None,
                issue=issue,
                bbox=meta.get("bbox"),
            )
            record["font_size"] = meta.get("font_size")
            record["bold"] = bool(meta.get("bold"))
            record["centered"] = bool(meta.get("centered"))
            record["context_before"] = source.get("context_before", "")
            record["context_after"] = source.get("context_after", "")
            records.append(record)
            target = {
                "key": key,
                "item_index": source["item_index"],
                "line_index": int(segment["index"]),
                "page": page_no,
                "block": block,
                "prov": prov,
                "segment": segment,
                "segs": segments_for(source["item_index"], source["item"]),
                "meta": meta,
                "issue": issue,
                "issues": [issue] if issue is not None else [],
                "record": record,
                "matched_by": "",
                "proposed_level": None,
                "llm_id": "",
                "cache_key": "",
                "context_before": source.get("context_before", ""),
                "context_after": source.get("context_after", ""),
            }
            targets_by_key[key] = target
            targets.append(target)
            return target

        # 1) 检测问题目标（heading_as_body）
        for issue in ctx.issues.problems():
            if issue.category != _HEADING_CATEGORY:
                continue
            page_no = _issue_page(issue)
            target_text = _issue_target_text(issue)
            issue_bbox = _issue_bbox(issue)
            if (
                page_no is not None
                and page_no not in code_pages
                and not relevel_b_pages
            ):
                record = _base_record(
                    item_index=-1,
                    block=ParagraphBlock(type="paragraph", text=target_text),
                    prov={"source": "issue"},
                    page_no=page_no,
                    line_index=None,
                    text=target_text,
                    locator=issue.locator,
                    issue=issue,
                    bbox=issue_bbox,
                )
                records.append(record)
                skipped_b_pages.add(page_no)
                _skip_record(
                    record,
                    result,
                    status="b_page_skipped",
                    reason="B 类页标题由模型基线产出，v3 跳过",
                    page_no=page_no,
                    category=issue.category,
                    location=issue.location,
                )
                continue
            if page_no is None:
                record = _base_record(
                    item_index=-1,
                    block=ParagraphBlock(type="paragraph", text=target_text),
                    prov={"source": "issue"},
                    page_no=None,
                    line_index=None,
                    text=target_text,
                    locator=issue.locator,
                    issue=issue,
                )
                records.append(record)
                _skip_record(
                    record,
                    result,
                    status="not_found",
                    reason="检测记录缺少页面定位，无法匹配 PDF 文本候选",
                    page_no=None,
                    category=issue.category,
                    location=issue.location,
                    unresolved=True,
                )
                continue

            page_candidates = eligible_sources_for_page(page_no)
            best: Optional[Dict[str, Any]] = None
            best_score = 0.0
            if target_text:
                from ..docx.heading_structure import (
                    _match_score_normalized,
                    normalize_match_text,
                )

                target_norm = normalize_match_text(target_text)
                for entry in page_candidates:
                    segment_text = str(entry["segment"].get("text") or "")
                    score = _match_score_normalized(
                        target_norm,
                        normalize_match_text(segment_text),
                        best_score - 1e-6,
                    )
                    if score > best_score:
                        best_score = score
                        best = entry
                if best is not None and best_score < 0.75:
                    best = None
            elif issue_bbox is not None:
                for entry in page_candidates:
                    seg_bbox = entry["segment"].get("bbox")
                    if seg_bbox and _center_in(issue_bbox, seg_bbox, margin=3.0):
                        best = entry
                        best_score = 1.0
                        break
            if best is None:
                record = _base_record(
                    item_index=-1,
                    block=ParagraphBlock(type="paragraph", text=target_text),
                    prov={"source": "issue"},
                    page_no=page_no,
                    line_index=None,
                    text=target_text,
                    locator=issue.locator,
                    issue=issue,
                    bbox=issue_bbox,
                )
                records.append(record)
                in_table = False
                if target_text:
                    from ..docx.heading_structure import (
                        _match_score_normalized,
                        normalize_match_text,
                    )

                    target_norm = normalize_match_text(target_text)
                    for line in lines_by_page.get(page_no, []):
                        line_text = str(line.get("text") or "").strip()
                        if not line_text:
                            continue
                        if _match_score_normalized(
                            target_norm,
                            normalize_match_text(line_text),
                            0.75 - 1e-6,
                        ) >= 0.75:
                            line_bbox = line.get("_bbox")
                            if _line_in_table(
                                page_facts.get(page_no, {}), line_bbox
                            ):
                                in_table = True
                                break
                if in_table:
                    _skip_record(
                        record,
                        result,
                        status="in_table",
                        reason="PDF 表格内文本不作为标题处理",
                        page_no=page_no,
                        category=issue.category,
                        location=issue.location,
                    )
                else:
                    _skip_record(
                        record,
                        result,
                        status="not_found",
                        reason=(
                            "未找到检测记录对应的 PDF 文本候选"
                            if target_text
                            else "检测记录缺少可定位文本"
                        ),
                        page_no=page_no,
                        category=issue.category,
                        location=issue.location,
                        unresolved=True,
                    )
                continue
            if best.get("already_processed"):
                record = _base_record(
                    item_index=best["item_index"],
                    block=best["block"],
                    prov=best["prov"],
                    page_no=page_no,
                    line_index=int(best["segment"]["index"]),
                    text=str(best["segment"].get("text") or ""),
                    locator=issue.locator,
                    issue=issue,
                    bbox=best["meta"].get("bbox"),
                )
                record["disposition"] = "already_processed"
                record["status"] = "already_processed"
                record["reason"] = "该标题候选已由 v3 处理"
                records.append(record)
                continue
            make_target(best, issue=issue)

        # 2) G5 强制标题趟页：基于标题线索补充候选
        for page_no in sorted(force_pages):
            if page_no not in code_pages or page_no in toc_pages:
                continue
            body_size = _page_body_size(lines_by_page.get(page_no, []))
            page_candidates = eligible_sources_for_page(page_no)
            for entry in page_candidates:
                if entry.get("already_processed"):
                    continue
                block = entry["block"]
                segment = entry["segment"]
                meta = entry["meta"]
                try:
                    size = float(meta.get("font_size") or 0.0)
                except (TypeError, ValueError):
                    size = 0.0
                cues = heading_text_cue(
                    str(segment.get("text") or ""),
                    bold=bool(meta.get("bold")),
                    size=size if size > 0 else None,
                    body_size=body_size if body_size > 0 else None,
                    centered=bool(meta.get("centered")),
                )
                if not cues and not isinstance(block, HeadingBlock):
                    continue
                target = make_target(entry)
                target["force_reasons"] = cues
                target["record"]["force_reasons"] = list(cues)

        # 2b) 开启 B 页重定级时，B 页全部既有标题都作为重定级候选
        if relevel_b_pages:
            for entry in eligible_target_sources():
                if entry["page"] in code_pages or entry.get("already_processed"):
                    continue
                make_target(entry)

        # 3) 目录校准（可选）与 LLM 判定
        used_toc_indices: set = set()
        pending: List[Dict[str, Any]] = []
        not_in_toc_count = 0
        ambiguous_toc_count = 0
        for target in targets:
            record = target["record"]
            if strict_toc:
                matched, ambiguous = _match_toc_entry(
                    str(record.get("text") or ""),
                    toc_entries,
                    used_toc_indices,
                    match_threshold,
                    excluded=set(invalid_toc_entries),
                )
                if matched is not None:
                    toc_index, toc_entry, score = matched
                    used_toc_indices.add(toc_index)
                    level = max(1, min(_MAX_LEVEL, int(toc_entry.level)))
                    record["toc_level"] = level
                    record["toc_title"] = toc_entry.title
                    record["toc_match_score"] = round(score, 3)
                    record["matched_by"] = "toc"
                    target["matched_by"] = "toc"
                    target["proposed_level"] = level
                    continue
                if ambiguous:
                    ambiguous_toc_count += 1
                    self._skip_pdf_target(
                        target,
                        result,
                        status="toc_entry_unresolved",
                        reason="目录条目匹配歧义，无法按目录定级",
                        unresolved=True,
                        matched_by="",
                    )
                    continue
                not_in_toc_count += 1
                if (
                    relevel_b_pages
                    and target["page"] not in code_pages
                    and isinstance(target["block"], HeadingBlock)
                ):
                    target["demote_heading"] = True
                    record["matched_by"] = "demote"
                    target["matched_by"] = "demote"
                    continue
                self._skip_pdf_target(
                    target,
                    result,
                    status="not_in_toc",
                    reason=(
                        "目录外候选不提升为标题，保留正文"
                        "（有目录严格按目录）"
                    ),
                    matched_by="",
                )
                continue
            pending.append(target)

        self._run_llm(
            ctx,
            pending,
            result,
            profile_text=profile_text,
            profile_sig=profile_sig,
            toc_entries=toc_entries,
        )

        # 4) H6：按文档顺序抑制标题层级跳级（TOC 层级作为权威值不调整）
        targets_by_item: Dict[int, List[Dict[str, Any]]] = {}
        for target in targets:
            if target.get("demote_heading"):
                target["final_level"] = None
                targets_by_item.setdefault(target["item_index"], []).append(target)
                continue
            if target.get("proposed_level") is None:
                continue
            targets_by_item.setdefault(target["item_index"], []).append(target)
        prev_level = 0
        for item_index, item in enumerate(items):
            block = item.get("block")
            if isinstance(block, PageBreakBlock):
                continue
            item_targets = sorted(
                targets_by_item.get(item_index, []),
                key=lambda entry: entry["line_index"],
            )
            if not item_targets:
                if isinstance(block, HeadingBlock):
                    try:
                        existing_level = int(block.level)
                    except (TypeError, ValueError):
                        existing_level = 0
                    if 1 <= existing_level <= _MAX_LEVEL:
                        prev_level = existing_level
                continue
            for target in item_targets:
                if target.get("demote_heading"):
                    continue
                requested = max(
                    1, min(_MAX_LEVEL, int(target["proposed_level"]))
                )
                level = requested
                if target.get("matched_by") != "toc" and prev_level:
                    if requested > prev_level + 1:
                        level = prev_level + 1
                        target["requested_level"] = requested
                        target["level_adjusted"] = True
                target["final_level"] = level
                prev_level = level

        # 5) 应用：重建 IR、provenance、mutations、issues_consumed
        new_items: List[Dict[str, Any]] = []
        changed = False
        consumed_seen = set()

        def consume_issues(target: Dict[str, Any]) -> None:
            for issue in target.get("issues") or []:
                key = (
                    issue.category,
                    issue.location,
                    issue.detail,
                    id(issue),
                )
                if key in consumed_seen:
                    continue
                consumed_seen.add(key)
                result.issues_consumed.append(copy.deepcopy(issue.to_dict()))

        def record_demote(target: Dict[str, Any], heading_text: str) -> None:
            nonlocal changed
            record = target["record"]
            page_no = target["page"]
            record.update(
                {
                    "disposition": "demoted",
                    "status": "not_in_toc_demoted",
                    "reason": "目录外 B 页标题已降级为正文",
                    "level": None,
                    "matched_by": "demote",
                    "style_after": "Normal",
                }
            )
            result.mutations.append(
                Mutation(
                    element_id=str(record.get("block_id") or ""),
                    action="demote_heading_to_paragraph",
                    location=(
                        target["issue"].location
                        if target.get("issue") is not None
                        else f"第 {page_no} 页"
                    ),
                    category=_HEADING_CATEGORY,
                    before={
                        "page": page_no,
                        "block_id": record.get("block_id"),
                        "line_index": target["line_index"],
                        "block_type": "heading",
                        "level": record.get("level_before"),
                        "text": heading_text[:80],
                    },
                    after={
                        "page": page_no,
                        "block_id": record.get("block_id"),
                        "line_index": target["line_index"],
                        "block_type": "paragraph",
                        "level": None,
                        "text": heading_text[:80],
                    },
                    provenance={
                        "source": "heading_pass",
                        "version": "v3",
                        "matched_by": "demote",
                        "text": heading_text[:80],
                    },
                )
            )
            consume_issues(target)
            changed = True

        def record_processed(
            target: Dict[str, Any],
            level: int,
            heading_text: str,
            *,
            action: str = "set_heading_style",
            before_level: Optional[int] = None,
            block_type_before: str = "paragraph",
        ) -> bool:
            record = target["record"]
            block = target["block"]
            prov = target["prov"]
            page_no = target["page"]
            matched_by = str(target.get("matched_by") or "llm")
            record.update(
                {
                    "disposition": "processed",
                    "status": "ok",
                    "reason": "",
                    "level": level,
                    "matched_by": matched_by,
                    "style_after": f"Heading {level}",
                }
            )
            if target.get("level_adjusted"):
                record["requested_level"] = target.get("requested_level")
                record["level_adjusted"] = True

            consume_issues(target)

            existing_heading = isinstance(block, HeadingBlock)
            if existing_heading:
                before = int(block.level)
                applied_changed = before != level
                if applied_changed:
                    result.mutations.append(
                        Mutation(
                            element_id=str(record.get("block_id") or ""),
                            action="set_heading_level",
                            location=(
                                target["issue"].location
                                if target.get("issue") is not None
                                else f"第 {page_no} 页"
                            ),
                            category=_HEADING_CATEGORY,
                            before={
                                "page": page_no,
                                "block_id": record.get("block_id"),
                                "line_index": target["line_index"],
                                "level": before,
                                "text": heading_text[:80],
                            },
                            after={
                                "page": page_no,
                                "block_id": record.get("block_id"),
                                "line_index": target["line_index"],
                                "level": level,
                                "text": heading_text[:80],
                            },
                            provenance={
                                "source": "heading_pass",
                                "version": "v3",
                                "matched_by": matched_by,
                                "text": heading_text[:80],
                            },
                        )
                    )
                return applied_changed

            result.mutations.append(
                Mutation(
                    element_id=str(record.get("block_id") or ""),
                    action=action,
                    location=(
                        target["issue"].location
                        if target.get("issue") is not None
                        else f"第 {page_no} 页"
                    ),
                    category=_HEADING_CATEGORY,
                    before={
                        "page": page_no,
                        "block_id": record.get("block_id"),
                        "line_index": target["line_index"],
                        "block_type": block_type_before,
                        "level": before_level,
                        "text": heading_text[:80],
                    },
                    after={
                        "page": page_no,
                        "block_id": record.get("block_id"),
                        "line_index": target["line_index"],
                        "block_type": "heading",
                        "level": level,
                        "text": heading_text[:80],
                    },
                    provenance={
                        "source": "heading_pass",
                        "version": "v3",
                        "matched_by": matched_by,
                        "text": heading_text[:80],
                    },
                )
            )
            return True

        def heading_provenance(
            original_prov: Dict[str, Any],
            block: Any,
            target: Dict[str, Any],
            level: int,
            heading_text: str,
        ) -> Dict[str, Any]:
            prov = copy.deepcopy(original_prov)
            if not isinstance(prov, dict):
                prov = {}
            prov["baseline_source"] = str(
                original_prov.get("source") or "code"
            )
            prov.setdefault("baseline_kind", getattr(block, "type", ""))
            prov["source"] = "code"
            prov["kind"] = "heading"
            prov["heading_pass"] = "v3"
            prov["heading_level"] = level
            prov["heading_text"] = heading_text[:80]
            prov["matched_by"] = str(target.get("matched_by") or "llm")
            if target.get("meta", {}).get("bbox"):
                prov["bbox"] = list(target["meta"]["bbox"])
            return prov

        for item_index, item in enumerate(items):
            block = item.get("block")
            prov = item.get("prov") or {}
            item_targets = targets_by_item.get(item_index, [])
            if not item_targets:
                new_items.append(item)
                continue
            item_targets = sorted(
                item_targets, key=lambda entry: entry["line_index"]
            )
            page_no = _item_page(item)
            segments = segments_for(item_index, item)
            flat_text = _block_flat_text(block)
            original_source = getattr(block, "source", None)
            original_bbox = _block_bbox(block)
            original_block_ids = (
                list(getattr(original_source, "block_ids", None) or [])
                if original_source is not None
                else []
            )
            original_id = str(getattr(block, "id", "") or "")

            if len(segments) <= 1:
                target = item_targets[0]
                segment = target.get("segment") or (
                    segments[0] if segments else {}
                )
                if target.get("demote_heading") and isinstance(
                    block, HeadingBlock
                ):
                    body_text = str(
                        block.text or segment.get("text") or flat_text
                    ).strip()
                    runs = [
                        run.model_copy() for run in (block.runs or [])
                    ]
                    if not runs and body_text:
                        runs = [Run(text=body_text)]
                    source = block.source or SourceRef(
                        page=page_no,
                        block_ids=original_block_ids,
                        bbox=list(original_bbox) if original_bbox else None,
                    )
                    new_block = ParagraphBlock(
                        type="paragraph",
                        id=original_id or str(getattr(block, "id", "") or ""),
                        text=body_text,
                        runs=runs,
                        style=_copy_style(block),
                        source=source,
                    )
                    record_demote(target, body_text)
                    new_prov = copy.deepcopy(prov)
                    new_prov["kind"] = "paragraph"
                    new_prov["heading_pass"] = "v3"
                    new_prov.pop("heading_level", None)
                    new_prov["demote_reason"] = "not_in_toc"
                    new_prov["matched_by"] = "demote"
                    new_items.append({"block": new_block, "prov": new_prov})
                    continue
                level = int(target["final_level"])
                meta = target.get("meta") or {}
                if isinstance(block, HeadingBlock):
                    heading_text = _clean_heading_text(
                        block.text or flat_text
                    )
                    applied_changed = record_processed(
                        target,
                        level,
                        heading_text,
                        action="set_heading_level",
                        before_level=int(block.level),
                        block_type_before="heading",
                    )
                    if applied_changed:
                        update = {"level": level}
                        if bool(
                            getattr(config, "clear_direct_formatting", True)
                        ) and bool(block.runs):
                            update["runs"] = _heading_runs(
                                block.runs, clear_direct_formatting=True
                            )
                        new_block = block.model_copy(update=update)
                    else:
                        new_block = block
                    new_prov = copy.deepcopy(prov)
                    new_prov.update(
                        {
                            "kind": "heading",
                            "heading_pass": "v3",
                            "heading_level": level,
                            "heading_text": heading_text[:80],
                            "matched_by": str(
                                target.get("matched_by") or "llm"
                            ),
                        }
                    )
                    if applied_changed:
                        new_items.append(
                            {"block": new_block, "prov": new_prov}
                        )
                        changed = True
                    else:
                        new_items.append({"block": block, "prov": new_prov})
                    continue
                if isinstance(block, ListBlock):
                    heading_text = _clean_heading_text(
                        segment.get("text")
                        or (block.items[0] if block.items else "")
                    )
                    runs = [Run(text=heading_text)] if heading_text else []
                    style = _centered_style(block, meta)
                    bbox = meta.get("bbox") or original_bbox
                    source = SourceRef(
                        page=page_no,
                        block_ids=original_block_ids,
                        bbox=list(bbox) if bbox else None,
                    )
                    new_block = HeadingBlock(
                        type="heading",
                        id=original_id,
                        level=level,
                        text=heading_text,
                        runs=runs,
                        style=style,
                        source=source,
                    )
                else:
                    heading_text = _clean_heading_text(
                        getattr(block, "text", "") or flat_text
                    )
                    if bool(
                        getattr(config, "clear_direct_formatting", True)
                    ):
                        runs = (
                            [Run(text=heading_text)] if heading_text else []
                        )
                    else:
                        runs = _heading_runs(
                            getattr(block, "runs", None) or [],
                            clear_direct_formatting=False,
                        )
                        if not runs and heading_text:
                            runs = [Run(text=heading_text)]
                    style = _centered_style(block, meta)
                    bbox = meta.get("bbox") or original_bbox
                    source = SourceRef(
                        page=page_no,
                        block_ids=original_block_ids,
                        bbox=list(bbox) if bbox else None,
                    )
                    new_block = HeadingBlock(
                        type="heading",
                        id=original_id,
                        level=level,
                        text=heading_text,
                        runs=runs,
                        style=style,
                        source=source,
                    )
                applied_changed = record_processed(
                    target,
                    level,
                    heading_text,
                    action="set_heading_style",
                    before_level=None,
                    block_type_before=str(getattr(block, "type", "paragraph")),
                )
                new_prov = heading_provenance(
                    prov, block, target, level, heading_text
                )
                new_items.append({"block": new_block, "prov": new_prov})
                if applied_changed:
                    changed = True
                continue

            # 多行块：逐行处理，命中的行拆为标题行，其余行合并为正文块
            target_by_line = {
                target["line_index"]: target for target in item_targets
            }
            pending: List[Dict[str, Any]] = []
            piece_index = 0

            def emit_body() -> None:
                nonlocal piece_index
                if not pending:
                    return
                first_seg = pending[0]
                last_seg = pending[-1]
                start = int(first_seg["start"])
                end = int(last_seg["end"])
                bbox = _bbox_union([seg.get("bbox") for seg in pending])
                piece_id = original_id if piece_index == 0 else ""
                if isinstance(block, ListBlock):
                    body_text = "\n".join(
                        str(seg.get("text") or "") for seg in pending
                    )
                    new_block = ListBlock(
                        type="list",
                        id=piece_id,
                        ordered=block.ordered,
                        items=[
                            str(seg.get("text") or "") for seg in pending
                        ],
                        style=_copy_style(block),
                        source=SourceRef(
                            page=page_no,
                            block_ids=original_block_ids,
                            bbox=bbox or original_bbox,
                        ),
                    )
                    new_prov = copy.deepcopy(prov)
                    new_prov["kind"] = "list"
                else:
                    body_text = flat_text[start:end].strip()
                    runs = (
                        _slice_runs(block.runs, start, end)
                        if getattr(block, "runs", None)
                        else []
                    )
                    if not runs and body_text:
                        runs = [Run(text=body_text)]
                    new_block = ParagraphBlock(
                        type="paragraph",
                        id=piece_id,
                        text=body_text,
                        runs=runs,
                        style=_copy_style(block),
                        source=SourceRef(
                            page=page_no,
                            block_ids=original_block_ids,
                            bbox=bbox or original_bbox,
                        ),
                    )
                    new_prov = copy.deepcopy(prov)
                    new_prov["kind"] = "paragraph"
                new_items.append({"block": new_block, "prov": new_prov})
                piece_index += 1
                pending.clear()

            for segment in segments:
                line_index = int(segment["index"])
                target = target_by_line.get(line_index)
                if target is None:
                    pending.append(segment)
                    continue
                if target.get("demote_heading"):
                    record_demote(
                        target,
                        _clean_heading_text(segment.get("text")),
                    )
                    pending.append(segment)
                    continue
                emit_body()
                level = int(target["final_level"])
                meta = target.get("meta") or {}
                heading_text = _clean_heading_text(segment.get("text"))
                start = int(segment["start"])
                end = int(segment["end"])
                if isinstance(block, ListBlock):
                    runs = [Run(text=heading_text)] if heading_text else []
                else:
                    runs = (
                        _slice_runs(block.runs, start, end)
                        if getattr(block, "runs", None)
                        else []
                    )
                    if bool(
                        getattr(config, "clear_direct_formatting", True)
                    ):
                        runs = (
                            [Run(text=heading_text)] if heading_text else []
                        )
                    else:
                        runs = _heading_runs(
                            runs, clear_direct_formatting=False
                        )
                        if not runs and heading_text:
                            runs = [Run(text=heading_text)]
                style = _centered_style(block, meta)
                bbox = meta.get("bbox") or segment.get("bbox") or original_bbox
                piece_id = original_id if piece_index == 0 else ""
                new_block = HeadingBlock(
                    type="heading",
                    id=piece_id,
                    level=level,
                    text=heading_text,
                    runs=runs,
                    style=style,
                    source=SourceRef(
                        page=page_no,
                        block_ids=original_block_ids,
                        bbox=list(bbox) if bbox else None,
                    ),
                )
                new_prov = heading_provenance(
                    prov, block, target, level, heading_text
                )
                applied_changed = record_processed(
                    target,
                    level,
                    heading_text,
                    action="set_heading_style",
                    before_level=None,
                    block_type_before=str(getattr(block, "type", "paragraph")),
                )
                new_items.append({"block": new_block, "prov": new_prov})
                piece_index += 1
                if applied_changed:
                    changed = True
            emit_body()

        # 6) 汇总结果
        processed_count = sum(
            1 for item in records if item.get("disposition") == "processed"
        )
        already_count = sum(
            1 for item in records
            if item.get("disposition") == "already_processed"
        )
        unprocessed_count = sum(
            1 for item in records
            if item.get("disposition") == "unprocessed"
        )
        budget_exhausted = sum(
            1 for item in records
            if item.get("status") == "budget_exhausted"
        )
        toc_graded = sum(
            1 for item in records
            if item.get("disposition") == "processed"
            and item.get("matched_by") == "toc"
        )
        demoted_count = sum(
            1 for item in records if item.get("disposition") == "demoted"
        )
        result.extra["headings"] = records
        result.extra["toc_mode"] = "strict" if strict_toc else ""
        result.extra["heading_pass"] = {
            "targets": len(targets),
            "processed": processed_count,
            "demoted": demoted_count,
            "relevel_b_pages": relevel_b_pages,
            "already_processed": already_count,
            "unprocessed": unprocessed_count,
            "cache_hits": int(result.model_calls.cache_hits),
            "budget_exhausted": budget_exhausted,
            "toc_graded": toc_graded,
            "toc_mode": "strict" if strict_toc else "",
            "toc_entry_count": len(toc_entries),
            "toc_invalid": len(invalid_toc_entries),
            "toc_ambiguous": ambiguous_toc_count,
            "not_in_toc": not_in_toc_count,
            "force_pages": sorted(force_pages),
            "skipped_b_pages": sorted(skipped_b_pages),
            "warnings": [],
            "prompt_version": PDF_HEADING_PROMPT_VERSION,
            "headings": records,
        }
        if processed_count or already_count:
            result.notes.append(
                f"v3 标题趟处理 {processed_count} 处，已处理 "
                f"{already_count} 处，未处理 {unprocessed_count} 处"
            )
        elif records:
            result.notes.append(
                f"v3 标题趟没有可应用的标题候选（未处理 {unprocessed_count} 处）"
            )
        else:
            result.notes.append("v3 标题趟无需要处理的标题候选，保留原版")
        result.model_calls.duration_seconds = round(
            time.perf_counter() - started, 4
        )
        if not changed:
            return result
        document.blocks = [item["block"] for item in new_items]
        for index, item in enumerate(new_items):
            item["prov"]["index"] = index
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
            [item["prov"] for item in new_items],
        )
        result.changed = True
        return result

    def _run_llm(
        self,
        ctx: PassContext,
        targets: List[Dict[str, Any]],
        result: PassResult,
        *,
        profile_text: str,
        profile_sig: str,
        toc_entries: Sequence[TocEntry],
    ) -> None:
        if not targets:
            return
        config = ctx.config
        cache_path = ctx.layout.assets_dir / "heading_cache.json"
        cache = _load_cache(cache_path)
        cache_dirty = False
        pending: List[Dict[str, Any]] = []
        for target in targets:
            record = target["record"]
            key = _cache_key(
                str(record.get("text") or ""),
                target.get("meta") or {},
                profile_sig,
            )
            cached = _normalize_cached_pdf(cache.get(key))
            if cached is not None:
                result.model_calls.cache_hits += 1
                record["cache_hit"] = True
                target["cache_key"] = key
                self._apply_llm_result(target, cached, result)
                continue
            target["cache_key"] = key
            pending.append(target)

        if not pending:
            return
        client = ctx.model_client
        if client is None:
            for target in pending:
                self._skip_pdf_target(
                    target,
                    result,
                    status="no_model_client",
                    reason="未配置模型客户端，无法进行标题判定",
                )
            return
        try:
            max_calls = int(getattr(config, "heading_max_calls", 50))
        except (TypeError, ValueError):
            max_calls = 50
        if max_calls < 0:
            max_calls = 0
        toc_hint = _toc_hint_text(toc_entries)
        used_calls = 0
        for offset, target in enumerate(pending):
            target["llm_id"] = str(offset)
        for start in range(0, len(pending), _BATCH_SIZE):
            batch = pending[start : start + _BATCH_SIZE]
            if used_calls >= max_calls:
                for target in batch:
                    self._skip_pdf_target(
                        target,
                        result,
                        status="budget_exhausted",
                        reason="标题判定模型调用预算已用尽",
                    )
                continue
            payload = []
            for target in batch:
                record = target["record"]
                item = {
                    "id": target["llm_id"],
                    "text": record.get("text", ""),
                    "page": target["page"],
                    "kind": getattr(target["block"], "type", "paragraph"),
                    "font_size": record.get("font_size"),
                    "bold": record.get("bold"),
                    "centered": record.get("centered"),
                    "context_before": target.get("context_before", ""),
                    "context_after": target.get("context_after", ""),
                }
                if target.get("force_reasons"):
                    item["force_reasons"] = list(target["force_reasons"])
                if target.get("record", {}).get("toc_level"):
                    item["toc_level"] = record["toc_level"]
                payload.append(item)
            prompt = _PDF_HEADING_PROMPT.format(
                profile=profile_text,
                toc_hint=toc_hint,
                candidates=json.dumps(
                    payload, ensure_ascii=False, separators=(",", ":")
                ),
            )
            result.model_calls.calls += 1
            used_calls += 1
            try:
                raw = client.complete_text(prompt)
            except Exception as exc:  # noqa: BLE001
                result.model_calls.failures += 1
                reason = f"标题判定模型调用失败: {exc}"
                result.notes.append(reason)
                for target in batch:
                    self._skip_pdf_target(
                        target,
                        result,
                        status="model_failed",
                        reason=reason,
                    )
                continue
            try:
                parsed = _parse_llm_response(raw)
            except Exception as exc:  # noqa: BLE001
                result.model_calls.failures += 1
                reason = f"模型标题判定返回无效: {exc}"
                result.notes.append(reason)
                for target in batch:
                    self._skip_pdf_target(
                        target,
                        result,
                        status="model_response_invalid",
                        reason=reason,
                    )
                continue
            for target in batch:
                record = target["record"]
                item = parsed.get(str(target["llm_id"]))
                if item is None:
                    self._skip_pdf_target(
                        target,
                        result,
                        status="model_response_invalid",
                        reason="模型未返回该候选行的判定",
                    )
                    continue
                is_heading = item.get("is_heading")
                if is_heading is None:
                    self._skip_pdf_target(
                        target,
                        result,
                        status="model_response_invalid",
                        reason="模型返回的 is_heading 非法",
                    )
                    continue
                if not is_heading:
                    normalized = {"is_heading": False, "level": None}
                    cache[target["cache_key"]] = normalized
                    cache_dirty = True
                    self._apply_llm_result(target, normalized, result)
                    continue
                level = item.get("level")
                if (
                    not isinstance(level, int)
                    or isinstance(level, bool)
                    or not 1 <= level <= _MAX_LEVEL
                ):
                    self._skip_pdf_target(
                        target,
                        result,
                        status="invalid_level",
                        reason=f"模型返回标题层级非法: {level!r}",
                    )
                    continue
                normalized = {"is_heading": True, "level": level}
                cache[target["cache_key"]] = normalized
                cache_dirty = True
                self._apply_llm_result(target, normalized, result)
        if cache_dirty:
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            write_json_atomic(cache_path, cache)

    def _apply_llm_result(
        self,
        target: Dict[str, Any],
        normalized: Dict[str, Any],
        result: PassResult,
    ) -> None:
        record = target["record"]
        record["matched_by"] = "llm"
        target["matched_by"] = "llm"
        if not normalized.get("is_heading"):
            self._skip_pdf_target(
                target,
                result,
                status="not_heading",
                reason="模型判定为非标题",
            )
            return
        level = int(normalized["level"])
        record["llm_level"] = level
        target["proposed_level"] = level
        target["matched_by"] = "llm"

    def _skip_pdf_target(
        self,
        target: Dict[str, Any],
        result: PassResult,
        *,
        status: str,
        reason: str,
        unresolved: bool = False,
        matched_by: Optional[str] = None,
    ) -> None:
        record = target["record"]
        if matched_by is not None:
            record["matched_by"] = matched_by
        else:
            record["matched_by"] = str(target.get("matched_by") or "llm")
        issue = target.get("issue")
        _skip_record(
            record,
            result,
            status=status,
            reason=reason,
            page_no=target.get("page"),
            category=(
                issue.category if issue is not None else _HEADING_CATEGORY
            ),
            location=(
                issue.location
                if issue is not None
                else f"第 {target.get('page')} 页"
                if target.get("page")
                else ""
            ),
            unresolved=unresolved,
        )

    def _toc_target_issues(self, report: Any, targets: Sequence[str]) -> int:
        from ..docx.toc import normalize_match_text

        normalized = [
            normalize_match_text(item) for item in targets if str(item).strip()
        ]
        if not normalized:
            return 0
        count = 0
        for issue in report.issues:
            if not issue.is_problem() or issue.category != _HEADING_CATEGORY:
                continue
            locator = issue.locator if isinstance(issue.locator, dict) else {}
            haystack = normalize_match_text(
                " ".join(
                    (
                        str(locator.get("text") or ""),
                        str(issue.detail or ""),
                    )
                )
            )
            if any(text and text in haystack for text in normalized):
                count += 1
        return count

    def quality_gate(
        self,
        before: Any,
        after: Any,
        result: PassResult,
        config: Any,
        baseline: Any = None,
    ) -> QualityGateResult:
        reasons: List[str] = []
        before_counts = problem_stats(before)["occurrences"]
        after_counts = problem_stats(after)["occurrences"]
        toc_mode = (
            str((result.extra or {}).get("toc_mode") or "") == "strict"
        )
        if toc_mode:
            matched_texts = [
                str(item.get("text") or "")
                for item in (result.extra or {}).get("headings") or []
                if isinstance(item, dict)
                and item.get("matched_by") == "toc"
                and item.get("disposition") != "demoted"
            ]
            before_heading = self._toc_target_issues(before, matched_texts)
            after_heading = self._toc_target_issues(after, matched_texts)
            baseline_heading = (
                self._toc_target_issues(baseline, matched_texts)
                if baseline is not None else before_heading
            )
        else:
            before_heading = int(before_counts.get(_HEADING_CATEGORY, 0))
            after_heading = int(after_counts.get(_HEADING_CATEGORY, 0))
            baseline_heading = (
                int(problem_stats(baseline)["occurrences"].get(
                    _HEADING_CATEGORY, 0))
                if baseline is not None else before_heading
            )
        inherited = max(0, before_heading - baseline_heading)
        label = "目录目标 heading_as_body" if toc_mode else "heading_as_body"
        if before_heading == 0:
            if after_heading > 0:
                reasons.append(
                    "复查新增 heading_as_body 问题"
                    f"（0 -> {after_heading}）"
                )
        elif after_heading >= before_heading:
            if inherited > 0:
                if after_heading > before_heading:
                    reasons.append(
                        "复查新增 heading_as_body 问题"
                        f"（{before_heading} -> {after_heading}）"
                    )
            else:
                reasons.append(
                    f"{label} 数量未减少"
                    f"（{before_heading} -> {after_heading}）"
                )
        for category in sorted(set(before_counts) | set(after_counts)):
            if category == _HEADING_CATEGORY:
                continue
            if int(after_counts.get(category, 0)) > int(
                before_counts.get(category, 0)
            ):
                reasons.append(f"复查新增问题类别 {category}")
        return QualityGateResult(accepted=not reasons, reasons=reasons)
