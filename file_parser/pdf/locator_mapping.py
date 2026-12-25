from __future__ import annotations

import json
import logging
from bisect import bisect_left, bisect_right
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from zipfile import ZipFile

from lxml import etree

from ..docx._common import hash_text
from ..docx.heading_structure import (
    _match_score_normalized,
    normalize_match_text,
)
from ..docx.toc import scan_heading_structure
from ..xmlutil import w

LOGGER = logging.getLogger(__name__)
_MIN_MATCH_SCORE = 0.8


def _locator_page(locator: Dict[str, Any]) -> Optional[int]:
    for key in ("page", "pdf_page", "page_no"):
        value = locator.get(key)
        if isinstance(value, bool) or value in (None, ""):
            continue
        try:
            page = int(value)
        except (TypeError, ValueError):
            continue
        if page > 0:
            return page
    return None


def _load_page_texts(work_dir: Path) -> List[Tuple[int, str]]:
    document_path = Path(work_dir) / "document.json"
    if not document_path.is_file():
        return []
    try:
        document = json.loads(document_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
    blocks = document.get("blocks") if isinstance(document, dict) else None
    if not isinstance(blocks, list):
        return []

    provenance: List[Any] = []
    prov_path = Path(work_dir) / "provenance.json"
    if prov_path.is_file():
        try:
            raw_prov = json.loads(prov_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            raw_prov = []
        if isinstance(raw_prov, list) and len(raw_prov) == len(blocks):
            provenance = raw_prov

    items: List[Tuple[int, str]] = []
    for index, block in enumerate(blocks):
        if not isinstance(block, dict):
            continue
        text = str(block.get("text") or "").strip()
        if not text:
            continue
        page: Any = None
        prov: Any = provenance[index] if provenance else None
        if isinstance(prov, dict):
            page = prov.get("page")
        if page is None:
            source = block.get("source")
            if isinstance(source, dict):
                page = source.get("page")
        if isinstance(page, bool) or page is None:
            continue
        try:
            page_no = int(page)
        except (TypeError, ValueError):
            continue
        if page_no > 0:
            emit_pages: List[int] = [page_no]
            if provenance and isinstance(prov, dict):
                merged_pages = prov.get("merged_pages")
                if isinstance(merged_pages, list) and merged_pages:
                    extra: List[int] = []
                    for value in merged_pages:
                        if isinstance(value, bool) or value is None:
                            continue
                        try:
                            page_value = int(value)
                        except (TypeError, ValueError):
                            continue
                        if page_value > 0 and page_value not in extra:
                            extra.append(page_value)
                    if extra:
                        emit_pages = sorted(extra)
            for emit_page in emit_pages:
                items.append((emit_page, text))
    return items


def _load_body_paragraphs(docx_path: Path) -> List[Any]:
    with ZipFile(str(docx_path)) as archive:
        xml = archive.read("word/document.xml")
    root = etree.fromstring(xml)
    body = root.find(w("body"))
    if body is None:
        return []
    return list(scan_heading_structure(body, None).paragraphs)


def _resolve_paragraph(
    paragraphs: List[Any],
    locator: Dict[str, Any],
    by_hash: Optional[Dict[str, List[Any]]] = None,
) -> Optional[Any]:
    raw_index = locator.get("index")
    paragraph = None
    if isinstance(raw_index, int) and not isinstance(raw_index, bool):
        if 0 <= raw_index < len(paragraphs) and paragraphs[raw_index].index == raw_index:
            paragraph = paragraphs[raw_index]
    expected_hash = str(locator.get("text_hash") or "")
    if paragraph is not None and expected_hash:
        if hash_text(paragraph.raw_text) == expected_hash:
            return paragraph
        paragraph = None
    if paragraph is not None:
        return paragraph
    if expected_hash:
        if by_hash is not None:
            matches = by_hash.get(expected_hash) or []
        else:
            matches = [
                item for item in paragraphs
                if hash_text(item.raw_text) == expected_hash
            ]
        if len(matches) == 1:
            return matches[0]
    return None


def _page_norm_groups(
    page_texts: Sequence[Tuple[int, str]]
) -> List[Tuple[str, Tuple[int, ...]]]:
    """按归一化文本聚合页码，重复块（页眉页脚/模板句）只比对一次。"""
    grouped: Dict[str, List[int]] = {}
    for page_no, text in page_texts:
        norm = normalize_match_text(text)
        if not norm:
            continue
        grouped.setdefault(norm, []).append(page_no)
    return [(norm, tuple(pages)) for norm, pages in grouped.items()]


def _top_pages(
    text_norm: str, page_groups: Sequence[Tuple[str, Tuple[int, ...]]]
) -> Tuple[float, set]:
    best_score = 0.0
    best_pages: set = set()
    if not text_norm:
        return best_score, best_pages
    for block_norm, pages in page_groups:
        score = _match_score_normalized(
            text_norm, block_norm, best_score - 1e-6
        )
        if score > best_score + 1e-6:
            best_score = score
            best_pages = set(pages)
        elif abs(score - best_score) <= 1e-6 and score > 0:
            best_pages.update(pages)
    return best_score, best_pages


def map_word_locators_to_pdf_pages(
    report: Any,
    docx_path: Any,
    work_dir: Any,
) -> int:
    issues = list(getattr(report, "issues", None) or [])
    pending = [
        issue for issue in issues
        if isinstance(issue.locator, dict)
        and issue.locator.get("kind") == "paragraph"
        and _locator_page(issue.locator) is None
    ]
    if not pending:
        return 0
    page_texts = _load_page_texts(Path(work_dir))
    if not page_texts:
        return 0
    try:
        paragraphs = _load_body_paragraphs(Path(docx_path))
    except Exception as exc:
        LOGGER.debug("读取版本段落定位映射失败: %s", exc)
        return 0
    if not paragraphs:
        return 0

    page_groups = _page_norm_groups(page_texts)
    by_hash: Optional[Dict[str, List[Any]]] = None
    if any(
        str((issue.locator or {}).get("text_hash") or "")
        for issue in pending
    ):
        by_hash = {}
        for item in paragraphs:
            by_hash.setdefault(hash_text(item.raw_text), []).append(item)

    resolved_pages: Dict[int, int] = {}
    tied: List[Tuple[Any, Any, int, set]] = []
    mapped = 0
    page_cache: Dict[int, Tuple[float, set]] = {}

    def apply(issue: Any, paragraph: Any, page_no: int) -> None:
        nonlocal mapped
        locator = dict(issue.locator or {})
        locator["page"] = int(page_no)
        if not str(locator.get("text") or "").strip():
            locator["text"] = str(paragraph.visible_text or "")
        locator["pdf_page_source"] = "word_paragraph_map"
        issue.locator = locator
        resolved_pages[int(paragraph.index)] = int(page_no)
        mapped += 1

    for issue in pending:
        paragraph = _resolve_paragraph(paragraphs, issue.locator, by_hash)
        if paragraph is None or not str(paragraph.visible_text or "").strip():
            continue
        cache_key = int(paragraph.index)
        cached = page_cache.get(cache_key)
        if cached is None:
            cached = _top_pages(
                normalize_match_text(str(paragraph.visible_text)), page_groups
            )
            page_cache[cache_key] = cached
        best_score, best_pages = cached
        if best_score < _MIN_MATCH_SCORE or not best_pages:
            continue
        if len(best_pages) == 1:
            apply(issue, paragraph, next(iter(best_pages)))
        else:
            tied.append((issue, paragraph, paragraph.index, best_pages))

    ordered = sorted(
        (p.index, resolved_pages[p.index])
        for p in paragraphs
        if p.index in resolved_pages
    )
    ordered_indexes = [item[0] for item in ordered]
    for issue, paragraph, index, best_pages in tied:
        prev_pos = bisect_left(ordered_indexes, index)
        next_pos = bisect_right(ordered_indexes, index)
        prev_page = ordered[prev_pos - 1][1] if prev_pos > 0 else None
        next_page = (
            ordered[next_pos][1] if next_pos < len(ordered) else None
        )
        candidates = set(best_pages)
        if prev_page is not None:
            candidates = {p for p in candidates if p >= prev_page}
        if next_page is not None:
            candidates = {p for p in candidates if p <= next_page}
        if len(candidates) == 1:
            apply(issue, paragraph, next(iter(candidates)))

    if mapped:
        LOGGER.debug("Word 段号定位映射回 PDF 页码: %d 条", mapped)
    return mapped
