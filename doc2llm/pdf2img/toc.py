from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import PageLayout, SpanInfo

log = get_logger()

_LEADER_CHARS = ".…·・‧∙-—_"
_INDENT_GAP_PT = 4.0
_MIN_ENTRY_CHARS = 2
_MAX_ENTRY_CHARS = 100
_TOC_TITLE_RE = re.compile(
    r"^\s*(?:目\s*录|contents|table\s+of\s+contents)\s*$", re.IGNORECASE
)
_FIGURE_TOC_TITLE_RE = re.compile(r"^\s*(?:图|表|图表|插图|附图|附表)\s*目\s*录\s*$")
_ENTRY_RE = re.compile(
    r"^(?P<title>.+?)"
    r"(?P<sep>[\s\u00a0]+|[\s\u00a0]*["
    + re.escape(_LEADER_CHARS)
    + r"]{2,}[\s\u00a0]*)"
    r"(?P<page>\d{1,4}|[ivxlcdm]{1,8}|[IVXLCDM]{1,8})\s*$"
)
_PAGE_WORD_RE = re.compile(r"第\s*\d+\s*页|共\s*\d+\s*页")
_FIGURE_ENTRY_RE = re.compile(r"^\s*(?:图|表|附图|附表)\s*\d")
_DOTTED_NUMBER_RE = re.compile(
    r"^\s*(\d{1,2}(?:\s*[.．]\s*\d{1,2}){0,5})"
    r"(?=\s|[、.．,:：\-—)）]|[\u3400-\u9fff]|$)"
)
_CHAPTER_NUMBER_RE = re.compile(
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*(章|节|篇|部)"
)


@dataclass(frozen=True)
class TocEntry:
    title: str
    level: int
    page_hint: Optional[int]
    page_no: int


@dataclass(frozen=True)
class _Line:
    text: str
    x0: float


def _page_lines(layout: PageLayout) -> List[_Line]:
    lines: List[_Line] = []
    for candidate in layout.text_candidates:
        groups: Dict[int, List[SpanInfo]] = {}
        for span in candidate.spans:
            groups.setdefault(span.line_no, []).append(span)
        if not groups:
            for raw in candidate.text.splitlines():
                text = raw.strip()
                if text:
                    lines.append(_Line(text, float(candidate.bbox[0])))
            continue
        for key in sorted(groups):
            spans = groups[key]
            text = "".join(span.text for span in spans).strip()
            if text:
                lines.append(_Line(text, min(span.bbox[0] for span in spans)))
    return lines


def _parse_entry(text: str) -> Optional[Tuple[str, str]]:
    match = _ENTRY_RE.match(text)
    if not match:
        return None
    title = match.group("title").strip(" \u00a0" + _LEADER_CHARS)
    compact = "".join(title.split())
    if not (_MIN_ENTRY_CHARS <= len(compact) <= _MAX_ENTRY_CHARS):
        return None
    if compact.isdigit():
        return None
    if _PAGE_WORD_RE.search(title) or _FIGURE_ENTRY_RE.match(title):
        return None
    page = match.group("page")
    if page.isupper() and not any(
        char in _LEADER_CHARS for char in match.group("sep")
    ):
        # 没有引导点的大写罗马数字多半是 "Part II" 这类标题行，不是页码。
        return None
    return title, page


def _numbering_depth(text: str) -> Optional[int]:
    match = _DOTTED_NUMBER_RE.match(text)
    if match:
        return len(re.findall(r"\d+", match.group(1)))
    match = _CHAPTER_NUMBER_RE.match(text)
    if match:
        return 2 if match.group(1) == "节" else 1
    return None


def _assign_levels(indents: List[float], titles: List[str]) -> List[int]:
    """Level by indent cluster; flat indents fall back to numbering depth."""
    clusters: List[float] = []
    previous: Optional[float] = None
    for value in sorted({round(indent, 1) for indent in indents}):
        if previous is None or value - previous > _INDENT_GAP_PT:
            clusters.append(value)
        previous = value
    if len(clusters) >= 2:
        levels = []
        for indent in indents:
            rounded = round(indent, 1)
            rank = 0
            for index, start in enumerate(clusters):
                if rounded >= start - 0.5:
                    rank = index
            levels.append(min(rank + 1, 6))
        return levels
    return [
        min(max(_numbering_depth(title) or 1, 1), 6) for title in titles
    ]


def _page_hint(token: str) -> Optional[int]:
    return int(token) if token.isdigit() else None


def detect_toc_pages(layouts: Dict[int, PageLayout]) -> List[int]:
    """Return the first contiguous run of pages that looks like a table of contents."""
    detected: List[int] = []
    started = False
    for page_no in sorted(layouts):
        layout = layouts[page_no]
        if not layout.has_text_layer:
            if started:
                break
            continue
        lines = _page_lines(layout)
        if not lines:
            if started:
                break
            continue
        if any(_FIGURE_TOC_TITLE_RE.match(line.text) for line in lines):
            if started:
                break
            continue
        entries = [line for line in lines if _parse_entry(line.text)]
        count = len(entries)
        ratio = count / len(lines)
        if not started:
            has_title = any(_TOC_TITLE_RE.match(line.text) for line in lines)
            if (has_title and count >= 3) or (count >= 5 and ratio >= 0.6):
                started = True
                detected.append(page_no)
            continue
        if count >= 3 and ratio >= 0.4:
            detected.append(page_no)
        else:
            break
    return detected


def parse_toc(
    layouts: Dict[int, PageLayout],
) -> Tuple[List[int], List[TocEntry]]:
    """Detect TOC pages and parse their entries; empty when there is no TOC."""
    pages = detect_toc_pages(layouts)
    if not pages:
        return [], []
    raw: List[Tuple[str, str, float, int]] = []
    for page_no in pages:
        for line in _page_lines(layouts[page_no]):
            parsed = _parse_entry(line.text)
            if parsed is None:
                continue
            title, token = parsed
            raw.append((title, token, line.x0, page_no))
    if not raw:
        return pages, []
    levels = _assign_levels([item[2] for item in raw], [item[0] for item in raw])
    entries = [
        TocEntry(
            title=title,
            level=level,
            page_hint=_page_hint(token),
            page_no=page_no,
        )
        for (title, token, _indent, page_no), level in zip(raw, levels)
    ]
    log.debug(
        "目录解析：页 {}，条目 {}，层级分布 {}",
        pages,
        len(entries),
        sorted({entry.level for entry in entries}),
    )
    return pages, entries
