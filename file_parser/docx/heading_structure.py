from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from functools import cached_property, lru_cache
from typing import Any, Dict, Iterator, List, Optional, Tuple

from lxml import etree

from ..xmlutil import W14_NS, w
from ._common import (
    hash_text,
    int_or_none as _int_or_none,
    normalize_text as _visible_text,
    paragraph_style_id as _paragraph_style_id,
)
from .toc_styles import (
    StyleCatalog,
    _HEADING_NAME_RE,
    _HEADING_STYLE_RE,
    _heading_name_level,
    _norm_style_name,
    _outline_from_ppr,
)

_BODY_STYLE_KEYS = {
    "normal", "bodytext", "正文", "正文文本", "默认", "default",
    "plaintext", "普通", "normalindent",
}
_TITLE_STYLE_KEYS = {"title", "subtitle", "标题", "副标题"}
_SUMMARY_PREFIX = "_DxsImgSum_"
_TABLE_HTML_PREFIX = "_DxsTblHtml"


@dataclass
class HeadingParagraph:
    index: int
    element: etree._Element
    raw_text: str
    visible_text: str
    style_id: str
    style_name: str
    outline_level: Optional[int]
    heading_level: Optional[int]
    style_kind: str
    bold: bool = False
    size: Optional[float] = None
    centered: bool = False
    numbering: bool = False
    generated: bool = False

    @cached_property
    def text_hash(self) -> str:
        return hash_text(self.raw_text)


@dataclass
class HeadingStructure:
    paragraphs: List[HeadingParagraph]
    toc_kind: str = "none"
    toc_entries: List[Dict[str, Any]] = field(default_factory=list)
    toc_region: List[int] = field(default_factory=list)
    catalog: Optional[StyleCatalog] = None
    body_size: float = 10.5

    def paragraph(self, index: Any) -> Optional[HeadingParagraph]:
        if isinstance(index, bool):
            return None
        try:
            parsed = int(index)
        except (TypeError, ValueError):
            return None
        if 0 <= parsed < len(self.paragraphs):
            item = self.paragraphs[parsed]
            return item if item.index == parsed else None
        return None

    def _paragraph_indexes(
        self,
    ) -> Tuple[Dict[str, List[HeadingParagraph]], Dict[str, List[HeadingParagraph]]]:
        indexes = getattr(self, "_indexes", None)
        if indexes is None:
            by_para_id: Dict[str, List[HeadingParagraph]] = {}
            by_hash: Dict[str, List[HeadingParagraph]] = {}
            for item in self.paragraphs:
                para_id = item.element.get(f"{{{W14_NS}}}paraId")
                if para_id:
                    by_para_id.setdefault(para_id, []).append(item)
                by_hash.setdefault(item.text_hash, []).append(item)
            indexes = self._indexes = (by_para_id, by_hash)
        return indexes

    def by_para_id(self, para_id: str) -> List[HeadingParagraph]:
        return self._paragraph_indexes()[0].get(para_id, [])

    def by_text_hash(self, text_hash: str) -> List[HeadingParagraph]:
        return self._paragraph_indexes()[1].get(text_hash, [])


@lru_cache(maxsize=8192)
def normalize_match_text(text: str) -> str:
    return re.sub(r"[\s\W_]+", "", text or "", flags=re.UNICODE).lower()


@lru_cache(maxsize=8192)
def _char_counts(text: str) -> Dict[str, int]:
    return dict(Counter(text))


def _multiset_upper(left_norm: str, right_norm: str) -> float:
    """SequenceMatcher.ratio() 的上界：字符多重集交集。"""
    left_counts = _char_counts(left_norm)
    right_counts = _char_counts(right_norm)
    if len(left_counts) > len(right_counts):
        left_counts, right_counts = right_counts, left_counts
    common = 0
    for char, count in left_counts.items():
        other = right_counts.get(char)
        if other:
            common += count if count < other else other
    return 2.0 * common / (len(left_norm) + len(right_norm))


def _match_score_normalized(
    left_norm: str, right_norm: str, best: float = 0.0
) -> float:
    if not left_norm or not right_norm:
        return 0.0
    if left_norm == right_norm:
        return 1.0
    if left_norm in right_norm or right_norm in left_norm:
        return max(
            0.85,
            2.0 * min(len(left_norm), len(right_norm))
            / (len(left_norm) + len(right_norm)),
        )
    if best > 0.0:
        # 剪枝：先长度上界，再字符多重集上界，都不可能达到 best 时跳过 ratio
        upper = (
            2.0 * min(len(left_norm), len(right_norm))
            / (len(left_norm) + len(right_norm))
        )
        if upper < best:
            return upper
        upper = _multiset_upper(left_norm, right_norm)
        if upper < best:
            return upper
    return SequenceMatcher(None, left_norm, right_norm).ratio()


def match_score(left: str, right: str) -> float:
    return _match_score_normalized(
        normalize_match_text(left), normalize_match_text(right)
    )


def build_heading_paragraphs(
    body: etree._Element, catalog: StyleCatalog
) -> Tuple[List[HeadingParagraph], float]:
    elements = _iter_body_paragraphs(body)
    paragraphs: List[HeadingParagraph] = []
    counter: Counter = Counter()
    style_outlines: Dict[str, Optional[int]] = {}
    style_levels: Dict[str, Optional[int]] = {}
    style_kinds: Dict[str, str] = {}
    for index, element in enumerate(elements):
        style_id = _paragraph_style_id(element) or catalog.normal_style_id() or ""
        info = catalog.get(style_id)
        style_name = info.name if info is not None else ""
        outline_level = _outline_from_ppr(element)
        if outline_level is None:
            if style_id not in style_outlines:
                resolved: Optional[int] = None
                for style_info in catalog.chain(style_id):
                    raw = _outline_from_ppr(style_info.element)
                    if raw is not None:
                        resolved = raw
                        break
                style_outlines[style_id] = resolved
            outline_level = style_outlines[style_id]
        if outline_level is not None and 0 <= outline_level <= 8:
            heading_level: Optional[int] = outline_level + 1
            style_kind = "heading"
        else:
            if style_id not in style_levels:
                parsed: Optional[int] = None
                for candidate in (style_name, style_id):
                    parsed = _heading_name_level(candidate)
                    if parsed is not None:
                        break
                style_levels[style_id] = parsed
            heading_level = style_levels[style_id]
            if style_id not in style_kinds:
                style_kinds[style_id] = _style_kind_for(
                    catalog, style_id, style_name, outline_level
                )
            style_kind = style_kinds[style_id]
        raw_text = _raw_text(element)
        visible_text = _visible_text(raw_text)
        run_entries: List[Tuple[etree._Element, str, Optional[float]]] = []
        sizes: List[float] = []
        bold = False
        for run in _iter_visible_runs(element):
            text = _run_texts(run).strip()
            if not text:
                continue
            size = _run_size(catalog, run, style_id)
            run_entries.append((run, text, size))
            if size is not None:
                sizes.append(size)
            if not bold:
                bold = _run_bold(catalog, run, style_id)
        if style_kind == "body" and visible_text:
            for _run, text, size in run_entries:
                if size:
                    counter[round(size * 2) / 2] += len(text)
        paragraphs.append(
            HeadingParagraph(
                index=index,
                element=element,
                raw_text=raw_text,
                visible_text=visible_text,
                style_id=style_id,
                style_name=style_name,
                outline_level=outline_level,
                heading_level=heading_level,
                style_kind=style_kind,
                bold=bold,
                size=max(sizes) if sizes else None,
                centered=_paragraph_alignment_centered(element, catalog, style_id),
                numbering=_paragraph_has_numbering(element, catalog, style_id),
                generated=_generated_paragraph(element),
            )
        )
    body_size = float(counter.most_common(1)[0][0]) if counter else 10.5
    return paragraphs, body_size


_W_P = w("p")
_W_R = w("r")
_W_T = w("t")
_W_TAB = w("tab")
_W_BR = w("br")
_W_CR = w("cr")
_W_VAL = w("val")
_W_PPR = w("pPr")
_W_JC = w("jc")
_W_NUMPR = w("numPr")
_W_NUMID = w("numId")
_W_RPR = w("rPr")
_W_RSTYLE = w("rStyle")
_W_B = w("b")
_W_SZ = w("sz")
_W_BOOKMARK_START = w("bookmarkStart")
_W_NAME = w("name")
_PARA_WRAPPER_TAGS = frozenset({w("sdt"), w("sdtContent"), w("customXml")})


def _iter_body_paragraphs(body: etree._Element) -> List[etree._Element]:
    paragraphs: List[etree._Element] = []
    stack = list(reversed(list(body)))
    while stack:
        child = stack.pop()
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == _W_P:
            paragraphs.append(child)
        elif tag in _PARA_WRAPPER_TAGS:
            stack.extend(reversed(list(child)))
    return paragraphs


_SKIP_TEXT_TAGS = frozenset({
    _W_P, w("txbxContent"), w("drawing"), w("pict"), w("object"),
})


def _iter_nodes(
    node: etree._Element,
    skip_tags: frozenset,
    stop_tag: Optional[str] = None,
) -> Iterator[etree._Element]:
    stack = list(reversed(list(node)))
    while stack:
        child = stack.pop()
        tag = child.tag
        if not isinstance(tag, str) or tag in skip_tags:
            continue
        yield child
        if tag != stop_tag:
            stack.extend(reversed(list(child)))


def _raw_text(paragraph: etree._Element) -> str:
    parts: List[str] = []
    for child in _iter_nodes(paragraph, _SKIP_TEXT_TAGS):
        tag = child.tag
        if tag == _W_T:
            parts.append(child.text or "")
        elif tag == _W_TAB:
            parts.append("\t")
        elif tag == _W_BR or tag == _W_CR:
            parts.append("\n")
    return "".join(parts)


def _bool_element(node: Optional[etree._Element]) -> Optional[bool]:
    if node is None:
        return None
    value = node.get(_W_VAL)
    if value is None:
        return True
    return str(value).strip().lower() not in ("0", "false", "off")


def _size_element(node: Optional[etree._Element]) -> Optional[float]:
    if node is None:
        return None
    value = _int_or_none(node.get(_W_VAL))
    if value is None or value <= 0:
        return None
    return value / 2.0


def _iter_visible_runs(paragraph: etree._Element) -> Iterator[etree._Element]:
    for node in _iter_nodes(paragraph, _SKIP_TEXT_TAGS, stop_tag=_W_R):
        if node.tag == _W_R:
            yield node


def _run_texts(run: etree._Element) -> str:
    return "".join(node.text or "" for node in run.iter(_W_T))


def _run_property(
    catalog: StyleCatalog,
    run: etree._Element,
    style_id: str,
    tag: str,
    convert: Any,
) -> Any:
    clark_tag = _W_B if tag == "b" else (_W_SZ if tag == "sz" else w(tag))
    rpr = run.find(_W_RPR)
    if rpr is not None:
        direct = convert(rpr.find(clark_tag))
        if direct is not None:
            return direct
        rstyle = rpr.find(_W_RSTYLE)
        if rstyle is not None:
            inherited = convert(
                catalog.style_child(rstyle.get(_W_VAL), "rPr", tag)
            )
            if inherited is not None:
                return inherited
    return convert(catalog.style_child(style_id, "rPr", tag))


def _run_bold(catalog: StyleCatalog, run: etree._Element, style_id: str) -> bool:
    return bool(_run_property(catalog, run, style_id, "b", _bool_element))


def _run_size(
    catalog: StyleCatalog, run: etree._Element, style_id: str
) -> Optional[float]:
    return _run_property(catalog, run, style_id, "sz", _size_element)


def _paragraph_alignment_centered(
    paragraph: etree._Element, catalog: StyleCatalog, style_id: str
) -> bool:
    ppr = paragraph.find(_W_PPR)
    jc = ppr.find(_W_JC) if ppr is not None else None
    if jc is None:
        jc = catalog.style_child(style_id, "pPr", "jc")
    return jc is not None and (jc.get(_W_VAL) or "").strip().lower() == "center"


def _paragraph_has_numbering(
    paragraph: etree._Element, catalog: StyleCatalog, style_id: str
) -> bool:
    ppr = paragraph.find(_W_PPR)
    if ppr is not None:
        num_pr = ppr.find(_W_NUMPR)
        if num_pr is not None:
            num_id = num_pr.find(_W_NUMID)
            if num_id is not None and (num_id.get(_W_VAL) or "").strip() not in (
                "0",
                "",
            ):
                return True
    return catalog.style_child(style_id, "pPr", "numPr") is not None


def _style_kind_for(
    catalog: StyleCatalog,
    style_id: str,
    style_name: str,
    outline_level: Optional[int],
) -> str:
    if outline_level is not None and 0 <= outline_level <= 8:
        return "heading"
    if _HEADING_STYLE_RE.search(style_name or "") or _HEADING_NAME_RE.match(
        style_name or ""
    ):
        return "heading"
    if _heading_name_level(style_id) is not None:
        return "heading"
    key = _norm_style_name(style_name)
    if key in _TITLE_STYLE_KEYS:
        return "title"
    if key in _BODY_STYLE_KEYS or key.startswith("正文"):
        return "body"
    return "body" if not style_id else "other"


def _generated_paragraph(paragraph: etree._Element) -> bool:
    return any(
        (node.get(_W_NAME) or "").startswith((_SUMMARY_PREFIX, _TABLE_HTML_PREFIX))
        for node in paragraph.iter(_W_BOOKMARK_START)
    )
