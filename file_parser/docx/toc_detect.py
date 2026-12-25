from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from lxml import etree

from ..xmlutil import w
from ._common import (
    int_or_none as _int_or_none,
    paragraph_style_id as _paragraph_style_id,
)
from .heading_structure import (
    HeadingParagraph,
    _match_score_normalized,
    normalize_match_text,
)
from .toc_styles import StyleCatalog

_TOC_STYLE_RE = re.compile(
    r"^\s*(?:toc|目录|目錄)\s*([1-9])\s*$", re.IGNORECASE
)
_TOC_TITLE_RE = re.compile(
    r"^\s*(?:目\s*录|目\s*錄|contents|table\s+of\s+contents)\s*[:：]?\s*$",
    re.IGNORECASE,
)
_FIELD_INSTR_TOC_RE = re.compile(r"^\s*TOC(?:\s|\\|$)", re.IGNORECASE)
_HYPERLINK_ANCHOR_RE = re.compile(
    r'HYPERLINK\s+\\l\s+(?:"([^"]+)"|(\S+))', re.IGNORECASE
)
_PAGE_TOKEN_RE = re.compile(
    r"^(?:\d{1,4}|[ivxlcdm]{1,8}|[IVXLCDM]{1,8})$"
)
_LEADER_CHARS = ".…·•・‧∙-—_\u2026"
_TRAILING_PAGE_RE = re.compile(
    r"^(?P<title>.*?)(?:(?:\s*[.…·•・‧∙\-—_\u2026]{2,}\s*)|\s+)"
    r"(?P<page>\d{1,4}|[ivxlcdm]{1,8}|[IVXLCDM]{1,8})\s*$"
)
_CHAPTER_PREFIX_RE = re.compile(
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*(章|篇|部|编)"
)
_SECTION_PREFIX_RE = re.compile(
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*节"
)
_NUMBERING_PREFIX_RE = re.compile(
    r"^\s*(\d+(?:\s*[.．]\s*\d+)*)"
    r"(?=\s|[、.．,:：\-—)）]|[\u3400-\u9fff]|$)"
)


def detect_toc(
    paragraphs: Sequence[HeadingParagraph],
    elements: Sequence[etree._Element],
    catalog: StyleCatalog,
) -> Tuple[str, List[Dict[str, Any]], List[int]]:
    count = len(elements)
    auto_region: Set[int] = set(_field_toc_indices(elements))
    for index, element in enumerate(elements):
        style_id = _paragraph_style_id(element)
        if (
            style_id and _toc_level_from_style(style_id, catalog) is not None
        ) or _inside_toc_sdt(element):
            auto_region.add(index)

    title_flags = [_is_toc_title(p.visible_text) for p in paragraphs]
    parsed_lines = [_parse_toc_line(p.raw_text) for p in paragraphs]
    if auto_region:
        first_auto = min(auto_region)
        if first_auto > 0 and title_flags[first_auto - 1]:
            auto_region.add(first_auto - 1)

    manual_region: Set[int] = set()
    index = 0
    while index < count:
        if not title_flags[index]:
            index += 1
            continue
        cursor = index + 1
        found: List[int] = []
        while cursor < count:
            if title_flags[cursor]:
                break
            parsed = parsed_lines[cursor]
            if parsed is None or parsed[1] is None:
                if not paragraphs[cursor].visible_text and cursor + 1 < count:
                    next_parsed = parsed_lines[cursor + 1]
                    if next_parsed is not None and next_parsed[1] is not None:
                        cursor += 1
                        continue
                break
            found.append(cursor)
            cursor += 1
        if found:
            manual_region.add(index)
            manual_region.update(found)
        index = cursor if found else index + 1

    if auto_region:
        toc_kind = "auto"
        region = auto_region
    elif manual_region:
        toc_kind = "manual"
        region = manual_region
    else:
        return "none", [], []

    bookmarks, paragraph_bookmarks = _bookmark_map(elements)
    raw_entries: List[Dict[str, Any]] = []
    for idx in sorted(region):
        paragraph = paragraphs[idx]
        if title_flags[idx]:
            continue
        parsed = parsed_lines[idx]
        if parsed is None:
            continue
        title, _page = parsed
        anchor: Optional[str] = None
        for link in elements[idx].iter(w("hyperlink")):
            value = link.get(w("anchor"))
            if value and value.strip():
                anchor = value.strip()
                break
        if anchor is None:
            anchor = _anchor_from_fields(elements[idx])
        level = _toc_level_from_style(paragraph.style_id, catalog)
        raw_entries.append(
            {
                "title": title, "anchor": anchor, "level": level,
                "level_source": "style" if level is not None else None,
                "element": elements[idx], "index": idx,
                "indent": _left_indent(elements[idx]),
            }
        )

    for entry in raw_entries:
        if entry["level"] is None:
            numbering_level = _level_from_numbering(entry["title"])
            if numbering_level is not None:
                entry["level"] = numbering_level
                entry["level_source"] = "numbering"
    missing = [entry for entry in raw_entries if entry["level"] is None]
    if missing:
        indents = sorted({entry["indent"] for entry in missing})
        rank = {value: position + 1 for position, value in enumerate(indents)}
        for entry in missing:
            entry["level"] = min(9, rank[entry["indent"]])
            entry["level_source"] = "indent"

    norm_visible = [normalize_match_text(p.visible_text) for p in paragraphs]
    exact_targets: Dict[str, List[int]] = {}
    for paragraph in paragraphs:
        if paragraph.index not in region and paragraph.visible_text:
            exact_targets.setdefault(
                norm_visible[paragraph.index], []
            ).append(paragraph.index)

    entries: List[Dict[str, Any]] = []
    for entry in raw_entries:
        title = entry["title"]
        level = max(1, min(9, int(entry["level"] or 1)))
        anchor = entry["anchor"]
        title_norm = normalize_match_text(title)
        target_idx: Optional[int] = None
        bookmark_name: Optional[str] = None
        if anchor and anchor in bookmarks:
            candidates = [
                item for item in bookmarks[anchor] if item not in region
            ]
            if len(candidates) == 1:
                target_idx = candidates[0]
                bookmark_name = anchor
            elif len(candidates) > 1:
                exact = [
                    item for item in candidates
                    if title_norm and title_norm == norm_visible[item]
                ]
                if len(exact) == 1:
                    target_idx = exact[0]
                    bookmark_name = anchor
        if target_idx is None and not anchor and title_norm:
            matches = exact_targets.get(title_norm, [])
            if len(matches) == 1:
                target_idx = matches[0]
        if target_idx is not None:
            score = _match_score_normalized(title_norm, norm_visible[target_idx])
            if score < 0.8:
                target_idx = None
                bookmark_name = anchor if anchor in bookmarks else None
        if target_idx is not None and bookmark_name is None:
            names = paragraph_bookmarks.get(target_idx) or []
            bookmark_name = names[0] if names else None
        manual_indent = entry["indent"] if toc_kind == "manual" else None
        entries.append(
            {
                "text": title, "level": level,
                "level_source": entry.get("level_source") or "indent",
                "anchor": anchor, "bookmark": bookmark_name,
                "target_paragraph": target_idx,
                "manual_indent": manual_indent,
            }
        )
    return toc_kind, entries, sorted(region)


def _inside_toc_sdt(paragraph: etree._Element) -> bool:
    parent = paragraph.getparent()
    while parent is not None:
        if parent.tag == w("sdt"):
            sdt_pr = parent.find(w("sdtPr"))
            if sdt_pr is not None:
                gallery = sdt_pr.find(".//" + w("docPartGallery"))
                if gallery is not None:
                    value = (gallery.get(w("val")) or "").lower()
                    if any(key in value for key in ("table of contents", "目录", "目錄")):
                        return True
        parent = parent.getparent()
    return False


def _toc_level_from_style(
    style_id: str, catalog: StyleCatalog
) -> Optional[int]:
    candidates = [style_id or ""]
    info = catalog.get(style_id)
    if info is not None:
        candidates.append(info.name)
    for candidate in candidates:
        match = _TOC_STYLE_RE.match(candidate or "")
        if match:
            return int(match.group(1))
    return None


def _field_toc_indices(paragraphs: Sequence[etree._Element]) -> Set[int]:
    marked: Set[int] = set()
    stack: List[Dict[str, Any]] = []
    for index, paragraph in enumerate(paragraphs):
        for node in paragraph.iter():
            tag = node.tag
            if tag == w("fldChar"):
                kind = node.get(w("fldCharType"))
                if kind == "begin":
                    stack.append({"begin": index, "instr": "", "toc": False})
                elif kind == "end" and stack:
                    entry = stack.pop()
                    if entry["toc"] or _FIELD_INSTR_TOC_RE.match(
                        entry["instr"].strip()
                    ):
                        marked.update(range(entry["begin"], index + 1))
            elif tag == w("instrText") and stack:
                stack[-1]["instr"] += node.text or ""
                if _FIELD_INSTR_TOC_RE.match(stack[-1]["instr"].strip()):
                    stack[-1]["toc"] = True
            elif tag == w("fldSimple"):
                instr = (node.get(w("instr")) or "").strip()
                if _FIELD_INSTR_TOC_RE.match(instr):
                    marked.add(index)
    for entry in stack:
        if entry["toc"]:
            marked.add(entry["begin"])
    return marked


def _parse_toc_line(raw: str) -> Optional[Tuple[str, Optional[str]]]:
    text = (raw or "").replace("\u00a0", " ").replace("\u3000", " ").strip()
    if not text:
        return None
    lines = [" ".join(line.split()) for line in text.split("\n") if line.strip()]
    if not lines:
        return None
    text = " ".join(lines)
    parts = text.split("\t")
    page: Optional[str] = None
    if len(parts) >= 2 and _PAGE_TOKEN_RE.match(parts[-1].strip()):
        page = parts[-1].strip()
        title = " ".join(parts[:-1]).strip()
    else:
        title = " ".join(parts).strip()
    trailing = _TRAILING_PAGE_RE.match(title)
    if trailing and trailing.group("title").strip():
        title = trailing.group("title").strip()
        page = page or trailing.group("page")
    title = " ".join(title.replace("\t", " ").split()).strip(" " + _LEADER_CHARS)
    if not title or _TOC_TITLE_RE.match(title):
        return None
    return title, page


def _is_toc_title(text: str) -> bool:
    return bool(_TOC_TITLE_RE.match(text or ""))


def _level_from_numbering(title: str) -> Optional[int]:
    if _CHAPTER_PREFIX_RE.match(title):
        return 1
    if _SECTION_PREFIX_RE.match(title):
        return 2
    match = _NUMBERING_PREFIX_RE.match(title)
    if match:
        parts = [
            part.strip() for part in re.split(r"[.．]", match.group(1))
            if part.strip()
        ]
        if parts:
            return max(1, min(9, len(parts)))
    return None


def _left_indent(paragraph: etree._Element) -> int:
    ppr = paragraph.find(w("pPr"))
    if ppr is None:
        return 0
    ind = ppr.find(w("ind"))
    if ind is None:
        return 0
    for attr in ("left", "start"):
        value = _int_or_none(ind.get(w(attr)))
        if value is not None:
            return max(0, value)
    return 0


def _anchor_from_fields(paragraph: etree._Element) -> Optional[str]:
    instructions = "".join(
        node.text or "" for node in paragraph.iter(w("instrText"))
    )
    if not instructions:
        for node in paragraph.iter(w("fldSimple")):
            instructions += node.get(w("instr")) or ""
    match = _HYPERLINK_ANCHOR_RE.search(instructions) if instructions else None
    if not match:
        return None
    return (match.group(1) or match.group(2) or "").strip() or None


def _bookmark_map(
    paragraphs: Sequence[etree._Element],
) -> Tuple[Dict[str, List[int]], Dict[int, List[str]]]:
    mapping: Dict[str, List[int]] = {}
    paragraph_names: Dict[int, List[str]] = {}
    for index, paragraph in enumerate(paragraphs):
        for bookmark in paragraph.iter(w("bookmarkStart")):
            name = bookmark.get(w("name"))
            if name:
                mapping.setdefault(name, []).append(index)
                paragraph_names.setdefault(index, []).append(name)
    return mapping, paragraph_names
