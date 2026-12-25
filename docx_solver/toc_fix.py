from __future__ import annotations

import re
import shutil
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from lxml import etree

from .models import (
    AlreadyOkHeading,
    DocxSolverError,
    DocxTocFixConfig,
    HeadingFixReport,
    HeadingMutation,
    HeadingStyleSpec,
    InvalidDocxError,
    TocFixResult,
    TocNotFoundError,
    UnmatchedTocEntry,
)
from .ooxml import (
    CT_NS,
    REL_NS,
    R_NS,
    W_NS,
    inspect_package,
    parse_xml,
    rewrite_package,
    serialize_xml,
    w,
    w_el,
)

_HEADING_NAME_RE = re.compile(
    r"^\s*(?:heading|标题|標題|titre|titel)\s*([1-9])\s*$", re.IGNORECASE
)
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
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*(章|篇|部)"
)
_SECTION_PREFIX_RE = re.compile(
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*节"
)
_NUMBERING_PREFIX_RE = re.compile(
    r"^\s*(\d+(?:\s*[.．]\s*\d+)*)"
    r"(?=\s|[、.．,:：\-—)）]|[\u3400-\u9fff]|$)"
)
_RUN_FORMAT_TAGS = {
    w("rFonts"),
    w("b"),
    w("bCs"),
    w("i"),
    w("iCs"),
    w("color"),
    w("sz"),
    w("szCs"),
    w("highlight"),
    w("shd"),
}
_PPR_TAIL_TAGS = {w("rPr"), w("sectPr"), w("pPrChange")}

_STYLES_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "wordprocessingml.styles+xml"
)
_STYLES_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
)


@dataclass
class _StyleInfo:
    style_id: str
    name: str
    level: Optional[int]
    element: etree._Element


@dataclass
class _TocEntry:
    title: str
    level: int
    anchor: Optional[str]
    page: Optional[str]


class _StylesDocument:
    def __init__(self, root: etree._Element, created_new: bool = False):
        self.root = root
        self.dirty = created_new
        self._infos: Dict[str, _StyleInfo] = {}
        self._refresh()

    def _refresh(self) -> None:
        infos: Dict[str, _StyleInfo] = {}
        for element in self.root.findall(w("style")):
            style_id = element.get(w("styleId"))
            if not style_id:
                continue
            infos[style_id] = _StyleInfo(
                style_id=style_id,
                name=_style_name(element),
                level=_heading_level_from_style_element(element),
                element=element,
            )
        self._infos = infos

    def get(self, style_id: Optional[str]) -> Optional[_StyleInfo]:
        if not style_id:
            return None
        return self._infos.get(style_id)

    def find_exact(
        self, style_id: Optional[str], name: Optional[str]
    ) -> Optional[_StyleInfo]:
        if style_id:
            info = self._infos.get(style_id)
            if info is not None:
                return info
        if name:
            wanted = _norm_style_name(name)
            for info in self._infos.values():
                if _norm_style_name(info.name) == wanted:
                    return info
                if _norm_style_name(info.style_id) == wanted:
                    return info
        return None

    def find_any_level(self, level: int) -> Optional[_StyleInfo]:
        for info in self._infos.values():
            if info.level == level:
                return info
        return None

    def normal_style_id(self) -> Optional[str]:
        for element in self.root.findall(w("style")):
            style_type = (element.get(w("type")) or "paragraph").lower()
            if style_type != "paragraph":
                continue
            default = (element.get(w("default")) or "").lower()
            if default in ("1", "true", "on"):
                return element.get(w("styleId"))
        if "Normal" in self._infos:
            return "Normal"
        return None

    def ensure_outline_level(self, info: _StyleInfo, level: int) -> bool:
        style_el = info.element
        changed = False
        ppr = style_el.find(w("pPr"))
        if ppr is None:
            ppr = etree.Element(w("pPr"))
            rpr = style_el.find(w("rPr"))
            if rpr is not None:
                style_el.insert(style_el.index(rpr), ppr)
            else:
                style_el.append(ppr)
            changed = True
        outline = ppr.find(w("outlineLvl"))
        if outline is None:
            outline = etree.Element(w("outlineLvl"))
            _insert_ppr_child(ppr, outline)
            changed = True
        expected = str(level - 1)
        if outline.get(w("val")) != expected:
            outline.set(w("val"), expected)
            changed = True
        if changed:
            self.dirty = True
            self._refresh()
        return changed

    def create_style(self, spec: HeadingStyleSpec, level: int) -> _StyleInfo:
        base_id = spec.style_id or f"Heading{level}"
        style_id = base_id
        suffix = 2
        while style_id in self._infos:
            style_id = f"{base_id}_{suffix}"
            suffix += 1
        name = spec.name or f"heading {level}"
        size = spec.size_half_points or {
            1: 32,
            2: 26,
            3: 24,
            4: 22,
        }.get(level, 22)
        normal_id = self.normal_style_id()
        style_el = etree.SubElement(self.root, w("style"))
        style_el.set(w("type"), "paragraph")
        style_el.set(w("styleId"), style_id)
        name_el = etree.SubElement(style_el, w("name"))
        name_el.set(w("val"), name)
        if normal_id and normal_id != style_id:
            based = etree.SubElement(style_el, w("basedOn"))
            based.set(w("val"), normal_id)
            nxt = etree.SubElement(style_el, w("next"))
            nxt.set(w("val"), normal_id)
        etree.SubElement(style_el, w("qFormat"))
        ppr = etree.SubElement(style_el, w("pPr"))
        etree.SubElement(ppr, w("keepNext"))
        etree.SubElement(ppr, w("keepLines"))
        outline = etree.SubElement(ppr, w("outlineLvl"))
        outline.set(w("val"), str(level - 1))
        rpr = etree.SubElement(style_el, w("rPr"))
        if spec.bold:
            etree.SubElement(rpr, w("b"))
            etree.SubElement(rpr, w("bCs"))
        sz = etree.SubElement(rpr, w("sz"))
        sz.set(w("val"), str(size))
        sz_cs = etree.SubElement(rpr, w("szCs"))
        sz_cs.set(w("val"), str(size))
        self.dirty = True
        self._refresh()
        return self._infos[style_id]


def _norm_style_name(value: Optional[str]) -> str:
    return " ".join((value or "").split()).lower()


def _style_name(style_el: etree._Element) -> str:
    name_el = style_el.find(w("name"))
    if name_el is None:
        return ""
    return (name_el.get(w("val")) or "").strip()


def _heading_name_level(value: Optional[str]) -> Optional[int]:
    match = _HEADING_NAME_RE.match(value or "")
    if match:
        return int(match.group(1))
    return None


def _heading_level_from_style_element(style_el: etree._Element) -> Optional[int]:
    for candidate in (_style_name(style_el), style_el.get(w("styleId"))):
        level = _heading_name_level(candidate)
        if level is not None:
            return level
    ppr = style_el.find(w("pPr"))
    if ppr is not None:
        outline = ppr.find(w("outlineLvl"))
        if outline is not None:
            value = _int_or_none(outline.get(w("val")))
            if value is not None and 0 <= value <= 8:
                return value + 1
    return None


def _int_or_none(value: Optional[str]) -> Optional[int]:
    if value is None:
        return None
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _insert_ppr_child(ppr: etree._Element, child: etree._Element) -> None:
    for index, existing in enumerate(ppr):
        if existing.tag in _PPR_TAIL_TAGS:
            ppr.insert(index, child)
            return
    ppr.append(child)


def _iter_body_paragraphs(body: etree._Element) -> List[etree._Element]:
    excluded_tags = {
        w("tbl"),
        w("txbxContent"),
        w("footnote"),
        w("endnote"),
        w("comment"),
    }
    paragraphs: List[etree._Element] = []
    for paragraph in body.iter(w("p")):
        parent = paragraph.getparent()
        excluded = False
        while parent is not None and parent is not body:
            if parent.tag in excluded_tags:
                excluded = True
                break
            parent = parent.getparent()
        if not excluded:
            paragraphs.append(paragraph)
    return paragraphs


def _raw_text(paragraph: etree._Element, *, tabs: bool = True) -> str:
    parts: List[str] = []

    def walk(node: etree._Element) -> None:
        for child in node:
            if child.tag in (w("p"), w("txbxContent")):
                continue
            if child.tag == w("t"):
                parts.append(child.text or "")
            elif child.tag == w("tab"):
                parts.append("\t" if tabs else " ")
            elif child.tag in (w("br"), w("cr")):
                parts.append("\n" if tabs else " ")
            else:
                walk(child)

    walk(paragraph)
    return "".join(parts)


def _visible_text(paragraph: etree._Element) -> str:
    return " ".join(_raw_text(paragraph, tabs=False).split())


def _normalize(text: str) -> str:
    return re.sub(r"[\s\W_]+", "", text or "", flags=re.UNICODE).lower()


def _match_score(left: str, right: str) -> float:
    if not left or not right:
        return 0.0
    if left == right:
        return 1.0
    if left in right or right in left:
        return max(
            0.85, 2.0 * min(len(left), len(right)) / (len(left) + len(right))
        )
    return SequenceMatcher(None, left, right).ratio()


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
    title = title.replace("\t", " ")
    title = " ".join(title.split()).strip(" " + _LEADER_CHARS)
    if not title:
        return None
    if _TOC_TITLE_RE.match(title):
        return None
    return title, page


def _is_toc_title_paragraph(paragraph: etree._Element) -> bool:
    return bool(_TOC_TITLE_RE.match(_visible_text(paragraph)))


def _paragraph_style_id(paragraph: etree._Element) -> Optional[str]:
    ppr = paragraph.find(w("pPr"))
    if ppr is None:
        return None
    pstyle = ppr.find(w("pStyle"))
    if pstyle is None:
        return None
    value = pstyle.get(w("val"))
    if value is None:
        return None
    value = value.strip()
    return value or None


def _toc_level_from_style(
    style_id: Optional[str], styles: _StylesDocument
) -> Optional[int]:
    candidates = [style_id or ""]
    info = styles.get(style_id)
    if info is not None:
        candidates.append(info.name)
    for candidate in candidates:
        match = _TOC_STYLE_RE.match(candidate or "")
        if match:
            return int(match.group(1))
    return None


def _inside_toc_sdt(paragraph: etree._Element) -> bool:
    parent = paragraph.getparent()
    while parent is not None:
        if parent.tag == w("sdt"):
            sdt_pr = parent.find(w("sdtPr"))
            if sdt_pr is not None:
                gallery = sdt_pr.find(".//" + w("docPartGallery"))
                if gallery is not None:
                    value = (gallery.get(w("val")) or "").lower()
                    if (
                        "table of contents" in value
                        or "目录" in value
                        or "目錄" in value
                    ):
                        return True
        parent = parent.getparent()
    return False


def _field_toc_paragraphs(paragraphs: Sequence[etree._Element]) -> Set[int]:
    marked: Set[int] = set()
    stack: List[Dict[str, Any]] = []
    for index, paragraph in enumerate(paragraphs):
        for node in paragraph.iter():
            tag = node.tag
            if tag == w("fldChar"):
                kind = node.get(w("fldCharType"))
                if kind == "begin":
                    stack.append({"begin": index, "instr": "", "toc": False})
                elif kind == "end":
                    if stack:
                        entry = stack.pop()
                        instr = entry["instr"].strip()
                        if entry["toc"] or _FIELD_INSTR_TOC_RE.match(instr):
                            marked.update(range(entry["begin"], index + 1))
            elif tag == w("instrText"):
                if stack:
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


def _detect_toc_paragraph_indices(
    paragraphs: Sequence[etree._Element], styles: _StylesDocument
) -> Set[int]:
    count = len(paragraphs)
    marked = set(_field_toc_paragraphs(paragraphs))
    for index, paragraph in enumerate(paragraphs):
        style_id = _paragraph_style_id(paragraph)
        if style_id and _toc_level_from_style(style_id, styles) is not None:
            marked.add(index)
        if _inside_toc_sdt(paragraph):
            marked.add(index)
    index = 0
    while index < count:
        if not _is_toc_title_paragraph(paragraphs[index]):
            index += 1
            continue
        marked.add(index)
        cursor = index + 1
        entries = 0
        while cursor < count:
            if _is_toc_title_paragraph(paragraphs[cursor]):
                break
            raw = _raw_text(paragraphs[cursor])
            parsed = _parse_toc_line(raw)
            if parsed is None or parsed[1] is None:
                if not _visible_text(paragraphs[cursor]) and cursor + 1 < count:
                    next_parsed = _parse_toc_line(
                        _raw_text(paragraphs[cursor + 1])
                    )
                    if next_parsed is not None and next_parsed[1] is not None:
                        cursor += 1
                        continue
                break
            marked.add(cursor)
            entries += 1
            cursor += 1
        index = cursor if entries else index + 1
    return marked


def _level_from_numbering(title: str) -> Optional[int]:
    if _CHAPTER_PREFIX_RE.match(title):
        return 1
    if _SECTION_PREFIX_RE.match(title):
        return 2
    match = _NUMBERING_PREFIX_RE.match(title)
    if match:
        parts = re.split(r"[.．]", match.group(1))
        parts = [part.strip() for part in parts if part.strip()]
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
        return None
    match = _HYPERLINK_ANCHOR_RE.search(instructions)
    if not match:
        return None
    value = (match.group(1) or match.group(2) or "").strip()
    return value or None


def _extract_toc_entries(
    paragraphs: Sequence[etree._Element],
    toc_indices: Set[int],
    styles: _StylesDocument,
) -> List[_TocEntry]:
    raw_entries: List[Dict[str, Any]] = []
    for index in sorted(toc_indices):
        paragraph = paragraphs[index]
        if _is_toc_title_paragraph(paragraph):
            continue
        parsed = _parse_toc_line(_raw_text(paragraph))
        if parsed is None:
            continue
        title, page = parsed
        anchor: Optional[str] = None
        for link in paragraph.iter(w("hyperlink")):
            value = link.get(w("anchor"))
            if value:
                anchor = value.strip()
                if anchor:
                    break
        if anchor is None:
            anchor = _anchor_from_fields(paragraph)
        style_id = _paragraph_style_id(paragraph)
        level = _toc_level_from_style(style_id, styles)
        raw_entries.append(
            {
                "title": title,
                "page": page,
                "anchor": anchor,
                "level": level,
                "paragraph": paragraph,
            }
        )
    for entry in raw_entries:
        if entry["level"] is None:
            entry["level"] = _level_from_numbering(entry["title"])
    missing = [entry for entry in raw_entries if entry["level"] is None]
    if missing:
        indents = sorted(
            {_left_indent(entry["paragraph"]) for entry in missing}
        )
        rank = {value: position + 1 for position, value in enumerate(indents)}
        for entry in missing:
            entry["level"] = min(9, rank[_left_indent(entry["paragraph"])])
    entries: List[_TocEntry] = []
    for entry in raw_entries:
        level = max(1, min(9, int(entry["level"] or 1)))
        entries.append(
            _TocEntry(
                title=entry["title"],
                level=level,
                anchor=entry["anchor"],
                page=entry["page"],
            )
        )
    return entries


def _paragraph_heading_info(
    paragraph: etree._Element, styles: _StylesDocument
) -> Tuple[Optional[int], Optional[str]]:
    style_id = _paragraph_style_id(paragraph)
    if style_id:
        info = styles.get(style_id)
        if info is not None and info.level is not None:
            return info.level, style_id
        level = _heading_name_level(style_id)
        if level is not None:
            return level, style_id
    ppr = paragraph.find(w("pPr"))
    if ppr is not None:
        outline = ppr.find(w("outlineLvl"))
        if outline is not None:
            value = _int_or_none(outline.get(w("val")))
            if value is not None and 0 <= value <= 8:
                return value + 1, style_id
    return None, style_id


def _collect_level_style_counts(
    candidates: Sequence[Dict[str, Any]], styles: _StylesDocument
) -> Dict[int, Dict[str, int]]:
    counts: Dict[int, Dict[str, int]] = {}
    for candidate in candidates:
        level, style_id = _paragraph_heading_info(
            candidate["element"], styles
        )
        if level is None or not style_id:
            continue
        info = styles.get(style_id)
        if info is None or info.level != level:
            continue
        level_counts = counts.setdefault(level, {})
        level_counts[style_id] = level_counts.get(style_id, 0) + 1
    return counts


def _most_common_style(level_counts: Dict[str, int]) -> str:
    return max(level_counts.items(), key=lambda item: item[1])[0]


def _resolve_target_style(
    level: int,
    styles: _StylesDocument,
    config: DocxTocFixConfig,
    level_style_counts: Dict[int, Dict[str, int]],
    report: HeadingFixReport,
) -> str:
    spec = config.style_spec(level)
    if config.is_explicit_style(level):
        info = styles.find_exact(spec.style_id, spec.name)
        if info is not None:
            if styles.ensure_outline_level(info, level):
                report.modified_existing_styles.append(info.style_id)
            return info.style_id
        created = styles.create_style(spec, level)
        report.created_styles.append(created.style_id)
        return created.style_id
    counts = level_style_counts.get(level)
    if counts:
        info = styles.get(_most_common_style(counts))
        if info is not None:
            if styles.ensure_outline_level(info, level):
                report.modified_existing_styles.append(info.style_id)
            return info.style_id
    info = styles.find_any_level(level)
    if info is not None:
        if styles.ensure_outline_level(info, level):
            report.modified_existing_styles.append(info.style_id)
        return info.style_id
    created = styles.create_style(spec, level)
    report.created_styles.append(created.style_id)
    return created.style_id


def _match_entry_target(
    entry: _TocEntry,
    candidates: Sequence[Dict[str, Any]],
    candidates_by_index: Dict[int, Dict[str, Any]],
    bookmark_map: Dict[str, List[int]],
    used_indices: Set[int],
    pointer: int,
    threshold: float,
) -> Optional[Tuple[Dict[str, Any], str]]:
    if entry.anchor:
        anchored = [
            index
            for index in bookmark_map.get(entry.anchor, [])
            if index not in used_indices and index in candidates_by_index
        ]
        if anchored:
            entry_norm = _normalize(entry.title)
            exact = [
                index
                for index in anchored
                if entry_norm and candidates_by_index[index]["norm"] == entry_norm
            ]
            chosen_index = (exact or anchored)[0]
            return candidates_by_index[chosen_index], "anchor"
    target_norm = _normalize(entry.title)
    if not target_norm:
        return None
    available = [
        candidate
        for candidate in candidates
        if candidate["index"] not in used_indices and candidate["norm"]
    ]
    if not available:
        return None
    exact = [
        candidate
        for candidate in available
        if candidate["norm"] == target_norm
    ]
    if exact:
        after = [candidate for candidate in exact if candidate["index"] >= pointer]
        return (after or exact)[0], "text"
    best_score = 0.0
    best: List[Dict[str, Any]] = []
    for candidate in available:
        score = _match_score(target_norm, candidate["norm"])
        if score > best_score + 1e-9:
            best_score = score
            best = [candidate]
        elif abs(score - best_score) <= 1e-9 and score > 0:
            best.append(candidate)
    if best_score < threshold or not best:
        return None
    after = [candidate for candidate in best if candidate["index"] >= pointer]
    return (after or best)[0], "text"


def _strip_run_properties(rpr: etree._Element) -> None:
    for child in list(rpr):
        if child.tag in _RUN_FORMAT_TAGS:
            rpr.remove(child)


def _set_paragraph_heading(
    paragraph: etree._Element,
    style_id: str,
    level: int,
    *,
    clear_direct_formatting: bool,
) -> None:
    ppr = paragraph.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        paragraph.insert(0, ppr)
    pstyle = ppr.find(w("pStyle"))
    if pstyle is None:
        pstyle = etree.Element(w("pStyle"))
        ppr.insert(0, pstyle)
    pstyle.set(w("val"), style_id)
    if clear_direct_formatting:
        for tag in ("ind", "spacing", "jc"):
            node = ppr.find(w(tag))
            if node is not None:
                ppr.remove(node)
        paragraph_mark_rpr = ppr.find(w("rPr"))
        if paragraph_mark_rpr is not None:
            _strip_run_properties(paragraph_mark_rpr)
    outline = ppr.find(w("outlineLvl"))
    if outline is None:
        outline = etree.Element(w("outlineLvl"))
        _insert_ppr_child(ppr, outline)
    outline.set(w("val"), str(level - 1))
    if clear_direct_formatting:
        for run in paragraph.iter(w("r")):
            rpr = run.find(w("rPr"))
            if rpr is None:
                continue
            _strip_run_properties(rpr)
            if len(rpr) == 0 and not rpr.attrib:
                run.remove(rpr)


def _styles_package_updates(
    names: Sequence[str], parts: Dict[str, bytes]
) -> Dict[str, bytes]:
    updates: Dict[str, bytes] = {}
    rels_name = "word/_rels/document.xml.rels"
    if rels_name in parts:
        rels_root = parse_xml(parts[rels_name], rels_name)
    else:
        rels_root = etree.Element(f"{{{REL_NS}}}Relationships")
    has_styles_rel = any(
        (rel.get("Type") or "").rstrip("/").endswith("/styles")
        for rel in rels_root
        if rel.tag == f"{{{REL_NS}}}Relationship"
    )
    if not has_styles_rel:
        existing_ids = {
            rel.get("Id")
            for rel in rels_root
            if rel.tag == f"{{{REL_NS}}}Relationship"
        }
        counter = 1
        while f"rId{counter}" in existing_ids:
            counter += 1
        rel = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
        rel.set("Id", f"rId{counter}")
        rel.set("Type", _STYLES_REL_TYPE)
        rel.set("Target", "styles.xml")
        updates[rels_name] = serialize_xml(rels_root)

    ct_name = "[Content_Types].xml"
    if ct_name in parts:
        ct_root = parse_xml(parts[ct_name], ct_name)
    else:
        ct_root = etree.Element(
            f"{{{CT_NS}}}Types",
            nsmap={None: CT_NS},
        )
    has_styles_override = False
    for override in ct_root.findall(f"{{{CT_NS}}}Override"):
        if (override.get("PartName") or "").lower() == "/word/styles.xml":
            has_styles_override = True
            override.set("ContentType", _STYLES_CONTENT_TYPE)
            break
    if not has_styles_override:
        override = etree.SubElement(ct_root, f"{{{CT_NS}}}Override")
        override.set("PartName", "/word/styles.xml")
        override.set("ContentType", _STYLES_CONTENT_TYPE)
    updates[ct_name] = serialize_xml(ct_root)
    return updates


def fix_headings_by_toc(
    source: Path,
    output: Optional[Path] = None,
    config: Optional[DocxTocFixConfig] = None,
) -> TocFixResult:
    config = config or DocxTocFixConfig()
    source = Path(source).expanduser().resolve()
    names, parts = inspect_package(
        source, allow_signed=config.allow_signed_docx
    )
    doc_root = parse_xml(parts["word/document.xml"], "word/document.xml")
    body = doc_root.find(w("body"))
    if body is None:
        raise InvalidDocxError("word/document.xml 缺少 body 节点")

    styles_part_missing = "word/styles.xml" not in parts
    if styles_part_missing:
        styles_root = etree.Element(
            w("styles"), nsmap={"w": W_NS}
        )
        normal = etree.SubElement(styles_root, w("style"))
        normal.set(w("type"), "paragraph")
        normal.set(w("default"), "1")
        normal.set(w("styleId"), "Normal")
        normal_name = etree.SubElement(normal, w("name"))
        normal_name.set(w("val"), "Normal")
        styles = _StylesDocument(styles_root, created_new=True)
    else:
        styles_root = parse_xml(parts["word/styles.xml"], "word/styles.xml")
        styles = _StylesDocument(styles_root)

    paragraphs = _iter_body_paragraphs(body)
    toc_indices = _detect_toc_paragraph_indices(paragraphs, styles)
    toc_entries = _extract_toc_entries(paragraphs, toc_indices, styles)
    if not toc_entries:
        raise TocNotFoundError("未在文档中识别到可用目录条目")

    candidates: List[Dict[str, Any]] = []
    candidates_by_index: Dict[int, Dict[str, Any]] = {}
    bookmark_map: Dict[str, List[int]] = {}
    for index, paragraph in enumerate(paragraphs):
        if index in toc_indices:
            continue
        text = _visible_text(paragraph)
        candidate = {
            "index": index,
            "element": paragraph,
            "text": text,
            "norm": _normalize(text),
        }
        candidates.append(candidate)
        candidates_by_index[index] = candidate
        for bookmark in paragraph.iter(w("bookmarkStart")):
            name = bookmark.get(w("name"))
            if name:
                bookmark_map.setdefault(name, []).append(index)

    level_style_counts = _collect_level_style_counts(candidates, styles)
    report = HeadingFixReport(
        toc_entries=len(toc_entries),
        toc_paragraph_count=len(toc_indices),
    )
    used_indices: Set[int] = set()
    pointer = 0
    for entry in toc_entries:
        match = _match_entry_target(
            entry,
            candidates,
            candidates_by_index,
            bookmark_map,
            used_indices,
            pointer,
            config.match_threshold,
        )
        if match is None:
            report.unmatched.append(
                UnmatchedTocEntry(
                    title=entry.title,
                    level=entry.level,
                    reason="未在正文中找到匹配段落",
                )
            )
            continue
        candidate, matched_by = match
        used_indices.add(candidate["index"])
        pointer = max(pointer, candidate["index"] + 1)
        paragraph = candidate["element"]
        current_level, current_style = _paragraph_heading_info(
            paragraph, styles
        )
        if current_level == entry.level:
            report.already_ok.append(
                AlreadyOkHeading(
                    paragraph_index=candidate["index"],
                    title=entry.title,
                    style=current_style,
                    level=entry.level,
                    matched_by=matched_by,
                )
            )
            continue
        style_id = _resolve_target_style(
            entry.level,
            styles,
            config,
            level_style_counts,
            report,
        )
        _set_paragraph_heading(
            paragraph,
            style_id,
            entry.level,
            clear_direct_formatting=config.clear_direct_formatting,
        )
        report.fixed.append(
            HeadingMutation(
                paragraph_index=candidate["index"],
                title=entry.title,
                old_style=current_style,
                old_level=current_level,
                new_style=style_id,
                new_level=entry.level,
                matched_by=matched_by,
            )
        )

    if output is None:
        output = source.with_name(source.stem + "_heading_fixed.docx")
    output = Path(output).expanduser().resolve()
    document_changed = bool(report.fixed)
    replacements: Dict[str, bytes] = {}
    additions: Dict[str, bytes] = {}
    if document_changed:
        replacements["word/document.xml"] = serialize_xml(doc_root)
    if styles.dirty:
        styles_bytes = serialize_xml(styles.root)
        if styles_part_missing:
            additions["word/styles.xml"] = styles_bytes
            replacements.update(_styles_package_updates(names, parts))
        else:
            replacements["word/styles.xml"] = styles_bytes
    if not replacements and not additions:
        if output != source:
            output.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(source, output)
    else:
        rewrite_package(source, output, replacements, additions)
    return TocFixResult(source=source, output=output, report=report)
