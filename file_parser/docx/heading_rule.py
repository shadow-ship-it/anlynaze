from __future__ import annotations

import re
from dataclasses import dataclass, field
from statistics import median
from typing import Any, Dict, List, Optional, Sequence, Tuple

from lxml import etree

from ..xmlutil import w
from .heading_structure import (
    HeadingParagraph,
    HeadingStructure,
    _bool_element,
    _iter_visible_runs,
    _run_bold,
    _run_size,
    _run_texts,
)
from .toc_styles import StyleCatalog

DEFAULT_MAX_HEADING_CHARS = 60
HIGH_CONFIDENCE_SCORE = 0.60
GRAY_ZONE_SCORE = 0.40

STRONG_FAMILIES = {"PART", "CH", "SEC", "ITEM", "APPENDIX", "CN1", "CN2"}
WEAK_FAMILIES = {"NDOT", "PAREN", "CIRC"}

_CN_DIGITS = {
    "零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9,
    "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9,
}
_CN_UNITS = {"十": 10, "拾": 10, "百": 100, "佰": 100, "千": 1000, "仟": 1000}
_CN_PLAIN = "一二三四五六七八九十百千万零〇两"
_CN_CHARS = "0-9" + _CN_PLAIN + "壹贰叁肆伍陆柒捌玖拾佰仟"
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
_MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"

_TERMINAL_CHARS = "。！？；…!?;"
_CAPTION_RE = re.compile(r"^(图|表)\s*\d+|^注\s*[:：]|^资料来源", re.IGNORECASE)
_FIGCAP_EN_RE = re.compile(r"^(fig(ure)?|table)\b", re.IGNORECASE)
_PAGE_NUM_RE = re.compile(r"^\s*-?\s*\d+\s*-?\s*$")
_DATE_RE = re.compile(r"^\s*\d{4}\s*[年./-]\s*\d{1,2}(?:\s*[月./-]\s*\d{1,2}日?)?\s*$")
_DIGITS_LINE_RE = re.compile(r"^[\d\s./\-—年月日第页]+$")
_CLAUSE_PREDICATE_RE = re.compile(r"应当|不得|必须|由.{1,15}负责|是指")
_CROSS_REF_RE = re.compile(r"^(见第|如第|详见第|参见)")
_MANUAL_BULLET_RE = re.compile(r"^[•·●○▪▫◦]\s*")
_LIST_END_CHARS = "，,。.;；、"
_PLACEHOLDER_RE = re.compile(r"%([1-9])")


def cn_int(text: str) -> Optional[int]:
    raw = (text or "").strip()
    if not raw:
        return None
    if raw.isdigit():
        return int(raw)
    total = 0
    section = 0
    number = 0
    for ch in raw:
        if ch in _CN_DIGITS:
            number = _CN_DIGITS[ch]
        elif ch in _CN_UNITS:
            unit = _CN_UNITS[ch]
            section += (number or 1) * unit
            number = 0
        elif ch == "万":
            section = (section + number) * 10000
            total += section
            section = 0
            number = 0
        else:
            return None
    value = total + section + number
    return value if value > 0 else None


def _int_attr(node: Optional[etree._Element], attr_name: str) -> Optional[int]:
    if node is None:
        return None
    raw = node.get(w(attr_name))
    try:
        return int(raw) if raw is not None else None
    except (TypeError, ValueError):
        return None


def _val_child(node: Optional[etree._Element], tag: str) -> Optional[str]:
    if node is None:
        return None
    child = node.find(w(tag))
    if child is None:
        return None
    value = child.get(w("val"))
    return str(value) if value is not None else None


def _roman(value: int) -> str:
    pairs = (
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
        (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
        (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    )
    result = []
    rem = max(1, value)
    for num, sym in pairs:
        while rem >= num:
            result.append(sym)
            rem -= num
    return "".join(result)


def _format_counter(value: int, num_fmt: str) -> str:
    fmt = (num_fmt or "decimal").lower()
    if fmt == "none":
        return ""
    if fmt == "decimalzero":
        return f"{value:02d}"
    if fmt in ("chinesecounting", "chinesecountingthousand", "chineselegalsimplified"):
        return _int_to_cn(value)
    if fmt == "lowerletter":
        return chr(ord("a") + (value - 1) % 26)
    if fmt == "upperletter":
        return chr(ord("A") + (value - 1) % 26)
    if fmt == "lowerroman":
        return _roman(value).lower()
    if fmt == "upperroman":
        return _roman(value)
    return str(value)


def _int_to_cn(value: int) -> str:
    digits = "零一二三四五六七八九"
    if value <= 0:
        return str(value)
    if value < 10:
        return digits[value]
    if value < 100:
        tens, ones = divmod(value, 10)
        prefix = "" if tens == 1 else digits[tens]
        return prefix + "十" + (digits[ones] if ones else "")
    if value < 1000:
        hundreds, rem = divmod(value, 100)
        result = digits[hundreds] + "百"
        if rem == 0:
            return result
        if rem < 10:
            return result + "零" + digits[rem]
        return result + _int_to_cn(rem)
    return str(value)


def _in_skipped_ancestor(node: etree._Element, stop: etree._Element) -> bool:
    parent = node.getparent()
    while parent is not None and parent is not stop:
        if parent.tag in (_MC_FALLBACK, w("del")):
            return True
        parent = parent.getparent()
    return False


@dataclass
class NumberLabel:
    label: str
    num_id: str
    ilvl: int
    is_bullet: bool = False
    num_fmt: str = ""


class NumberingResolver:
    """解析 numbering.xml 并对全文所有 w:p 按序只推进一次计数器。"""

    def __init__(self, numbering_root: Optional[etree._Element]) -> None:
        self.abstracts: Dict[str, Dict[int, Dict[str, Any]]] = {}
        self.nums: Dict[str, Dict[str, Any]] = {}
        self._states: Dict[str, List[int]] = {}
        self._specs: Dict[str, Dict[int, Dict[str, Any]]] = {}
        if numbering_root is not None:
            self._parse(numbering_root)

    def _parse(self, root: etree._Element) -> None:
        for abs_el in root.findall(w("abstractNum")):
            abs_id = abs_el.get(w("abstractNumId"))
            if abs_id is None:
                continue
            levels: Dict[int, Dict[str, Any]] = {}
            for lvl in abs_el.findall(w("lvl")):
                ilvl = _int_attr(lvl, "ilvl") or 0
                start = _val_child(lvl, "start")
                fmt = _val_child(lvl, "numFmt") or "decimal"
                text = _val_child(lvl, "lvlText")
                if text is None:
                    text = f"%{ilvl + 1}."
                try:
                    start_int = int(start) if start is not None else 1
                except ValueError:
                    start_int = 1
                levels[ilvl] = {
                    "start": max(1, start_int),
                    "num_fmt": fmt,
                    "lvl_text": text,
                }
            self.abstracts[abs_id] = levels
        for num_el in root.findall(w("num")):
            num_id = num_el.get(w("numId"))
            if num_id is None:
                continue
            abs_id = _val_child(num_el, "abstractNumId") or ""
            overrides: Dict[int, Dict[str, Any]] = {}
            for ov in num_el.findall(w("lvlOverride")):
                ilvl = _int_attr(ov, "ilvl") or 0
                entry: Dict[str, Any] = {}
                lvl = ov.find(w("lvl"))
                if lvl is not None:
                    start = _val_child(lvl, "start")
                    if start is not None and start.lstrip("-").isdigit():
                        entry["start"] = max(1, int(start))
                    fmt = _val_child(lvl, "numFmt")
                    if fmt is not None:
                        entry["num_fmt"] = fmt
                    text = _val_child(lvl, "lvlText")
                    if text is not None:
                        entry["lvl_text"] = text
                so = _val_child(ov, "startOverride")
                if so is not None and so.lstrip("-").isdigit():
                    entry["start"] = max(1, int(so))
                overrides[ilvl] = entry
            self.nums[num_id] = {"abstract": abs_id, "overrides": overrides}

    def _level_spec(self, num_id: str, ilvl: int) -> Dict[str, Any]:
        specs = self._specs.get(num_id)
        if specs is None:
            info = self.nums.get(num_id) or {}
            base = self.abstracts.get(str(info.get("abstract") or ""), {})
            overrides = info.get("overrides") or {}
            specs = {}
            for lvl in range(9):
                merged = dict(base.get(lvl) or {
                    "start": 1, "num_fmt": "decimal", "lvl_text": f"%{lvl + 1}.",
                })
                ov = overrides.get(lvl) or {}
                merged.update(ov)
                specs[lvl] = merged
            self._specs[num_id] = specs
        return specs.get(ilvl) or {
            "start": 1, "num_fmt": "decimal", "lvl_text": f"%{ilvl + 1}.",
        }

    def label_for(self, num_id: str, ilvl: int) -> NumberLabel:
        ilvl = min(8, max(0, int(ilvl)))
        counters = self._states.get(num_id)
        if counters is None:
            counters = [self._level_spec(num_id, i)["start"] - 1 for i in range(9)]
            self._states[num_id] = counters
        spec = self._level_spec(num_id, ilvl)
        counters[ilvl] += 1
        for deeper in range(ilvl + 1, 9):
            counters[deeper] = self._level_spec(num_id, deeper)["start"] - 1
        lvl_text = str(spec.get("lvl_text") or "")
        fmt = str(spec.get("num_fmt") or "decimal")
        is_bullet = fmt.lower() == "bullet"
        if is_bullet:
            return NumberLabel(lvl_text, num_id, ilvl, True, fmt)

        def _sub(match: re.Match) -> str:
            idx = int(match.group(1)) - 1
            lvl_spec = self._level_spec(num_id, idx)
            return _format_counter(
                counters[idx], str(lvl_spec.get("num_fmt") or "decimal")
            )

        return NumberLabel(_PLACEHOLDER_RE.sub(_sub, lvl_text), num_id, ilvl, False, fmt)

    def build_labels(
        self, body: etree._Element, catalog: StyleCatalog
    ) -> Dict[etree._Element, NumberLabel]:
        result: Dict[etree._Element, NumberLabel] = {}
        for element in body.iter(w("p")):
            if _in_skipped_ancestor(element, body):
                continue
            num_id, ilvl = paragraph_numpr(element, catalog)
            if num_id is None:
                continue
            result[element] = self.label_for(num_id, ilvl)
        return result


def paragraph_numpr(
    element: etree._Element, catalog: Optional[StyleCatalog]
) -> Tuple[Optional[str], int]:
    ppr = element.find(w("pPr"))
    num_pr = ppr.find(w("numPr")) if ppr is not None else None
    num_id = _val_child(num_pr, "numId")
    direct_ilvl = _int_attr(
        num_pr.find(w("ilvl")) if num_pr is not None else None, "val"
    )
    ilvl = direct_ilvl if direct_ilvl is not None else 0
    if num_id is None and catalog is not None:
        style_id = None
        if ppr is not None:
            pstyle = ppr.find(w("pStyle"))
            if pstyle is not None:
                style_id = pstyle.get(w("val"))
        for info in catalog.chain(style_id or catalog.normal_style_id()):
            sppr = info.element.find(w("pPr"))
            snp = sppr.find(w("numPr")) if sppr is not None else None
            if snp is None:
                continue
            num_id = _val_child(snp, "numId")
            if direct_ilvl is None:
                ilvl = _int_attr(snp.find(w("ilvl")), "val") or 0
            break
    if num_id in (None, "", "0"):
        return None, 0
    return num_id, ilvl


def _has_num_label(text: str) -> Optional[str]:
    m = re.match(rf"^第\s*([{_CN_CHARS}]+)\s*条", text)
    return m.group(1) if m else None


def parse_number_token(
    text: str,
    *,
    dot_leading_counts: Optional[Dict[int, int]] = None,
    doc_has_dot: bool = False,
) -> Optional[Dict[str, Any]]:
    s = (text or "").strip()
    if not s:
        return None

    m = re.match(rf"^第\s*([{_CN_CHARS}]+)\s*(篇|卷|章|节|条)", s)
    if m:
        unit = m.group(2)
        family = {"篇": "PART", "卷": "PART", "章": "CH", "节": "SEC", "条": "ITEM"}[unit]
        base_rank = {"PART": 1, "CH": 2, "SEC": 3, "ITEM": 4}[family]
        c = cn_int(m.group(1))
        num_path = (c,) if family == "CH" and c is not None else None
        return _num_token(family, base_rank, num_path, True, s)

    if re.match(r"^附录\s*[A-Za-z0-9一二三四五六七八九十]", s) or re.match(
        r"^Appendix\s+[A-Z0-9]", s, re.IGNORECASE
    ):
        return _num_token("APPENDIX", 2, None, True, s)

    seg = rf"(?:\d+|[{_CN_PLAIN}]+)"
    m = re.match(rf"^({seg}(?:[.．]{seg})+)(?=$|[\s、．.]|[^\d])", s)
    if m:
        nums = [
            int(part) if part.isdigit() else cn_int(part)
            for part in re.split(r"[.．]", m.group(1))
        ]
        if all(item is not None for item in nums):
            parts = tuple(int(item) for item in nums)
            strong = len(parts) >= 3 or (
                dot_leading_counts is not None
                and dot_leading_counts.get(parts[0], 0) >= 2
            )
            return _num_token(
                "DOT", len(parts) + 1, parts, strong, s, parts=parts
            )

    m = re.match(rf"^([{_CN_PLAIN}]+)\s*[、．.]", s)
    if m and cn_int(m.group(1)) is not None:
        return _num_token("CN1", 5, None, True, s)

    m = re.match(rf"^[（(]\s*([{_CN_PLAIN}]+)\s*[）)]", s)
    if m and cn_int(m.group(1)) is not None:
        return _num_token("CN2", 6, None, True, s)

    m = re.match(r"^(\d+)\s*[.．](?!\d)", s)
    if m:
        return _num_token("NDOT", 7, None, False, s)

    if re.match(r"^[（(]\s*\d+\s*[）)]", s):
        return _num_token("PAREN", 8, None, False, s)

    if s[0] in _CIRCLED:
        return _num_token("CIRC", 9, None, False, s)

    m = re.match(r"^(\d{1,2})\s+(\S.*)$", s)
    if m:
        value = int(m.group(1))
        strong = bool(doc_has_dot)
        return _num_token("BARE", 2, (value,), strong, s, parts=(value,))
    return None


def _num_token(
    family: str,
    base_rank: int,
    num_path: Optional[Tuple[int, ...]],
    strong: bool,
    matched: str,
    parts: Optional[Tuple[int, ...]] = None,
) -> Dict[str, Any]:
    return {
        "family": family,
        "base_rank": base_rank,
        "num_path": num_path,
        "strong": strong,
        "matched": matched,
        "parts": parts,
    }


@dataclass
class RuleDecision:
    index: int
    text: str
    kind: str
    is_heading: bool = False
    anchor: bool = False
    gray_zone: bool = False
    score: float = 0.0
    raw: Optional[float] = None
    level: Optional[int] = None
    family: str = ""
    num_path: Optional[Tuple[int, ...]] = None
    num_label: str = ""
    level_source: str = ""
    level_gap_compressed: bool = False
    level_clamped: bool = False
    reasons: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "paragraph": self.index,
            "text": self.text,
            "kind": self.kind,
            "is_heading": self.is_heading,
            "anchor": self.anchor,
            "gray_zone": self.gray_zone,
            "score": round(self.score, 4),
            "raw": self.raw,
            "level": self.level,
            "family": self.family,
            "num_path": list(self.num_path) if self.num_path is not None else None,
            "num_label": self.num_label,
            "level_source": self.level_source,
            "level_gap_compressed": self.level_gap_compressed,
            "level_clamped": self.level_clamped,
            "reasons": list(self.reasons),
        }


@dataclass
class HeadingRuleAnalysis:
    baseline: Dict[str, Any]
    decisions: Dict[int, RuleDecision]

    def summary_dict(self) -> Dict[str, Any]:
        counts: Dict[str, int] = {}
        accepted: List[Dict[str, Any]] = []
        gray_skipped: List[Dict[str, Any]] = []
        for item in self.decisions.values():
            counts[item.kind] = counts.get(item.kind, 0) + 1
            if item.kind == "heading":
                accepted.append(item.to_dict())
            elif item.gray_zone:
                gray_skipped.append(item.to_dict())
        return {
            "baseline": dict(self.baseline),
            "counts": counts,
            "accepted": accepted,
            "gray_skipped": gray_skipped,
        }


@dataclass
class _Features:
    paragraph: HeadingParagraph
    text: str
    bold_ratio: float
    main_size: Optional[float]
    first_indent_chars: float
    left_twips: int
    right_twips: int
    space_before_pt: float
    page_break_before: bool
    num_info: Optional[NumberLabel]


@dataclass
class _StackNode:
    raw: float
    fam: str
    num_path: Optional[Tuple[int, ...]]
    sig: Optional[Tuple[Any, ...]]
    sig_mem: Dict[Tuple[Any, ...], float] = field(default_factory=dict)
    fam_mem: Dict[str, float] = field(default_factory=dict)


_W_PPR = w("pPr")
_W_IND = w("ind")
_W_SPACING = w("spacing")
_W_PBB = w("pageBreakBefore")
_W_FIRST_LINE_CHARS = w("firstLineChars")
_W_FIRST_LINE = w("firstLine")
_W_LEFT = w("left")
_W_RIGHT = w("right")
_W_BEFORE = w("before")


def _style_ppr_attr(
    catalog: StyleCatalog,
    style_id: str,
    child_tag: str,
    attr_name: str,
    cache: Dict[Tuple[str, str, str], Optional[str]],
) -> Optional[str]:
    key = (style_id, child_tag, attr_name)
    if key in cache:
        return cache[key]
    child_qname = w(child_tag)
    attr_qname = w(attr_name)
    value: Optional[str] = None
    for info in catalog.chain(style_id):
        sppr = info.element.find(_W_PPR)
        child = sppr.find(child_qname) if sppr is not None else None
        if child is not None:
            raw = child.get(attr_qname)
            if raw is not None:
                value = raw
                break
    cache[key] = value
    return value


def _extract_features(
    paragraph: HeadingParagraph,
    catalog: StyleCatalog,
    body_pt: float,
    num_info: Optional[NumberLabel],
    style_attr_cache: Optional[Dict[Tuple[str, str, str], Optional[str]]] = None,
) -> _Features:
    if style_attr_cache is None:
        style_attr_cache = {}
    style_id = paragraph.style_id
    element = paragraph.element
    bold_chars = 0
    total_chars = 0
    size_weights: Dict[float, int] = {}
    for run in _iter_visible_runs(element):
        text = _run_texts(run)
        n = sum(1 for ch in text if not ch.isspace())
        if not n:
            continue
        total_chars += n
        if _run_bold(catalog, run, style_id):
            bold_chars += n
        size = _run_size(catalog, run, style_id)
        if size is not None:
            bucket = round(size * 2) / 2
            size_weights[bucket] = size_weights.get(bucket, 0) + n
    bold_ratio = (
        bold_chars / total_chars if total_chars else (1.0 if paragraph.bold else 0.0)
    )
    main_size: Optional[float] = None
    if size_weights:
        main_size = max(size_weights.items(), key=lambda kv: (kv[1], kv[0]))[0]
    elif paragraph.size is not None:
        main_size = paragraph.size

    ppr = element.find(_W_PPR)
    ind = ppr.find(_W_IND) if ppr is not None else None
    spacing = ppr.find(_W_SPACING) if ppr is not None else None

    def _ind_attr(local_name: str, qname: str) -> Optional[str]:
        raw = ind.get(qname) if ind is not None else None
        if raw is not None:
            return raw
        return _style_ppr_attr(
            catalog, style_id, "ind", local_name, style_attr_cache
        )

    flc = _ind_attr("firstLineChars", _W_FIRST_LINE_CHARS)
    fl = _ind_attr("firstLine", _W_FIRST_LINE)
    left_raw = _ind_attr("left", _W_LEFT)
    right_raw = _ind_attr("right", _W_RIGHT)

    first_indent_chars = 0.0
    try:
        if flc is not None:
            first_indent_chars = float(flc) / 100.0
        elif fl is not None and body_pt > 0:
            first_indent_chars = float(fl) / (body_pt * 20.0)
    except ValueError:
        first_indent_chars = 0.0

    try:
        left_twips = int(left_raw) if left_raw is not None else 0
    except ValueError:
        left_twips = 0
    try:
        right_twips = int(right_raw) if right_raw is not None else 0
    except ValueError:
        right_twips = 0

    before = spacing.get(_W_BEFORE) if spacing is not None else None
    if before is None:
        before = _style_ppr_attr(
            catalog, style_id, "spacing", "before", style_attr_cache
        )
    try:
        space_before_pt = float(before) / 20.0 if before is not None else 0.0
    except ValueError:
        space_before_pt = 0.0

    pbb = ppr.find(_W_PBB) if ppr is not None else None
    if pbb is None:
        pbb = catalog.style_child(style_id, "pPr", "pageBreakBefore")
    return _Features(
        paragraph=paragraph,
        text=paragraph.visible_text,
        bold_ratio=bold_ratio,
        main_size=main_size,
        first_indent_chars=first_indent_chars,
        left_twips=left_twips,
        right_twips=right_twips,
        space_before_pt=space_before_pt,
        page_break_before=bool(_bool_element(pbb)),
        num_info=num_info,
    )


def _hard_exclusion(
    paragraph: HeadingParagraph,
    text: str,
    toc_region: set,
    max_heading_chars: int,
) -> str:
    if paragraph.index in toc_region:
        return "toc_region"
    if paragraph.generated:
        return "generated"
    if not text.strip():
        return "empty"
    style_key = f"{paragraph.style_id} {paragraph.style_name}".lower()
    if "caption" in style_key or "题注" in style_key:
        return "caption_style"
    if re.match(r"^toc\s*\d", paragraph.style_id or "", re.IGNORECASE):
        return "toc_style"
    if _CAPTION_RE.match(text) or _FIGCAP_EN_RE.match(text):
        return "caption_text"
    if text[-1] in _TERMINAL_CHARS:
        return "terminal_punct"
    if _PAGE_NUM_RE.match(text) or _DATE_RE.match(text) or (
        _DIGITS_LINE_RE.match(text) and any(ch.isdigit() for ch in text)
    ):
        return "page_or_digits"
    if len(text) > max_heading_chars:
        return "too_long"
    return ""


def _sig_of(feat: _Features, body_pt: float) -> Tuple[Any, ...]:
    size_pt = feat.main_size if feat.main_size is not None else body_pt
    size_half = int(round(size_pt * 2))
    left_bucket = int(round(feat.left_twips / 200.0))
    first_bucket = int(round(feat.first_indent_chars * 2))
    return (size_half, feat.bold_ratio >= 0.6, bool(feat.paragraph.centered), left_bucket, first_bucket)


def _sig_near(a: Tuple[Any, ...], b: Tuple[Any, ...]) -> bool:
    return abs(int(a[0]) - int(b[0])) <= 1 and a[2:] == b[2:]


def _lookup_sig(mem: Dict[Tuple[Any, ...], float], sig: Tuple[Any, ...]) -> Optional[float]:
    if sig in mem:
        return mem[sig]
    for key, value in mem.items():
        if _sig_near(key, sig):
            return value
    return None


def _lookup_fam(
    stack: Sequence[_StackNode], family: str
) -> Optional[float]:
    for idx in range(len(stack) - 1, -1, -1):
        node = stack[idx]
        if family not in node.fam_mem:
            continue
        cand = node.fam_mem[family]
        if cand > node.raw and all(item.raw >= cand for item in stack[idx + 1:]):
            return cand
    return None


def _compute_raw(
    family: str,
    base_rank: int,
    parts: Optional[Tuple[int, ...]],
    sig: Optional[Tuple[Any, ...]],
    stack: Sequence[_StackNode],
    root_fam_mem: Dict[str, float],
    root_sig_mem: Dict[Tuple[Any, ...], float],
) -> Tuple[float, bool]:
    gap_compressed = False
    if family == "DOT" and parts:
        length = len(parts)
        best: Optional[_StackNode] = None
        for node in stack:
            np = node.num_path
            if np is not None and len(np) < length and parts[:len(np)] == np:
                if best is None or len(np) > len(best.num_path or ()):
                    best = node
        if best is not None and best.num_path is not None:
            depth_diff = length - len(best.num_path)
            gap_compressed = depth_diff > 1
            return best.raw + max(1, depth_diff), gap_compressed

    if family == "SIG" and sig is not None:
        if not stack:
            cand = _lookup_sig(root_sig_mem, sig)
            return (cand if cand is not None else 1.0), False
        for idx in range(len(stack) - 1, -1, -1):
            node = stack[idx]
            cand = _lookup_sig(node.sig_mem, sig)
            if cand is not None and cand > node.raw and all(
                item.raw >= cand for item in stack[idx + 1:]
            ):
                return cand, False
        return stack[-1].raw + 1.0, False

    if stack:
        cand = _lookup_fam(stack, family)
        if cand is not None:
            return cand, False
    else:
        cand = root_fam_mem.get(family)
        if cand is not None:
            return cand, False
    return float(base_rank), gap_compressed


def _push_node(
    node_raw: float,
    family: str,
    num_path: Optional[Tuple[int, ...]],
    sig: Optional[Tuple[Any, ...]],
    stack: List[_StackNode],
    root_fam_mem: Dict[str, float],
    root_sig_mem: Dict[Tuple[Any, ...], float],
) -> int:
    while stack and stack[-1].raw >= node_raw:
        stack.pop()
    level = len(stack) + 1
    parent = stack[-1] if stack else None
    if family != "SIG":
        mem = parent.fam_mem if parent is not None else root_fam_mem
        mem[family] = node_raw
    elif sig is not None:
        smem = parent.sig_mem if parent is not None else root_sig_mem
        smem[sig] = node_raw
    stack.append(_StackNode(node_raw, family, num_path, sig))
    return level


def analyze_heading_rules(
    structure: HeadingStructure,
    *,
    numbering_root: Optional[etree._Element] = None,
    max_heading_chars: int = DEFAULT_MAX_HEADING_CHARS,
) -> HeadingRuleAnalysis:
    catalog = structure.catalog
    assert catalog is not None
    body = structure.paragraphs[0].element.getparent() if structure.paragraphs else None
    while body is not None and body.tag != w("body"):
        body = body.getparent()
    labels: Dict[etree._Element, NumberLabel] = {}
    if body is not None:
        labels = NumberingResolver(numbering_root).build_labels(body, catalog)

    body_pt = structure.body_size or 10.5
    toc_region = set(structure.toc_region)
    features: Dict[int, _Features] = {}
    style_attr_cache: Dict[Tuple[str, str, str], Optional[str]] = {}
    for paragraph in structure.paragraphs:
        features[paragraph.index] = _extract_features(
            paragraph,
            catalog,
            body_pt,
            labels.get(paragraph.element),
            style_attr_cache,
        )

    long_samples = [
        f for f in features.values()
        if f.paragraph.style_kind == "body"
        and f.paragraph.index not in toc_region
        and len(f.text) >= 40
    ]
    baseline_fallback = len(long_samples) < 10
    samples = long_samples
    if baseline_fallback:
        samples = [
            f for f in features.values()
            if f.paragraph.style_kind == "body"
            and f.paragraph.index not in toc_region
            and f.text.strip()
        ]
    body_len_med = float(median(len(f.text) for f in samples)) if samples else 20.0
    body_first_indent_chars = (
        float(median(f.first_indent_chars for f in samples)) if samples else 0.0
    )
    body_space_before = (
        float(median(f.space_before_pt for f in samples)) if samples else 0.0
    )
    baseline = {
        "body_pt": body_pt,
        "body_len_med": body_len_med,
        "body_first_indent_chars": body_first_indent_chars,
        "body_space_before": body_space_before,
        "baseline_fallback": baseline_fallback,
        "sample_count": len(samples),
    }

    raw_tokens: Dict[int, Dict[str, Any]] = {}
    dot_leading_counts: Dict[int, int] = {}
    for idx, feat in features.items():
        token_text = ""
        if feat.num_info is not None and not feat.num_info.is_bullet and feat.num_info.label.strip():
            token_text = feat.num_info.label
        elif feat.num_info is None:
            token_text = feat.text
        token = parse_number_token(token_text) if token_text else None
        if token is None and feat.num_info is not None and not feat.num_info.is_bullet:
            token = _num_token(
                f"AUTO{feat.num_info.ilvl}", feat.num_info.ilvl + 1, None, False,
                feat.num_info.label,
            )
        raw_tokens[idx] = token
        if token is not None and token["family"] == "DOT" and token["parts"]:
            lead = token["parts"][0]
            dot_leading_counts[lead] = dot_leading_counts.get(lead, 0) + 1

    doc_has_dot = any(count >= 2 for count in dot_leading_counts.values())
    list_like_indices = _detect_list_runs(features)

    decisions: Dict[int, RuleDecision] = {}
    prev_kind = "start"
    ordered = structure.paragraphs
    for pos, paragraph in enumerate(ordered):
        idx = paragraph.index
        feat = features[idx]
        text = feat.text
        num_info = feat.num_info
        num_label = num_info.label if num_info is not None else ""
        token = raw_tokens.get(idx)
        if token is not None and token["family"] in ("CN1", "BARE", "DOT"):
            token = parse_number_token(
                token["matched"],
                dot_leading_counts=dot_leading_counts,
                doc_has_dot=doc_has_dot,
            ) or token

        hard_reason = _hard_exclusion(paragraph, text, toc_region, max_heading_chars)
        is_anchor = (
            paragraph.style_kind == "heading"
            and paragraph.heading_level is not None
            and paragraph.index not in toc_region
        )
        if is_anchor:
            family, _base_rank, num_path, _strong = _token_fields(token)
            family = family or "SIG"
            decision = RuleDecision(
                index=idx, text=text, kind="anchor", anchor=True,
                level=paragraph.heading_level, family=family,
                num_path=num_path, num_label=num_label, level_source="anchor",
                reasons=["现有标题样式锚点，保持不改写"],
            )
            decisions[idx] = decision
            continue

        if hard_reason:
            decisions[idx] = RuleDecision(
                index=idx, text=text, kind="excluded", score=0.0,
                num_label=num_label, reasons=[f"硬排除:{hard_reason}"],
            )
            prev_kind = (
                "body" if hard_reason in ("terminal_punct", "too_long") else "excluded"
            )
            continue

        score, reasons = _score_candidate(
            feat, token, body_pt, body_len_med, body_first_indent_chars,
            body_space_before, doc_has_dot, list_like_indices, features, ordered, pos,
            prev_kind, num_label,
        )
        gray = GRAY_ZONE_SCORE <= score < HIGH_CONFIDENCE_SCORE
        accepted = score >= HIGH_CONFIDENCE_SCORE
        kind = "heading" if accepted else ("gray" if gray else "body")
        family, _br, num_path, _strong = _token_fields(token)
        if family == "" and accepted:
            family = "SIG"
        decisions[idx] = RuleDecision(
            index=idx, text=text, kind=kind, is_heading=accepted, gray_zone=gray,
            score=score, family=family, num_path=num_path, num_label=num_label,
            level_source="rule" if accepted else "",
            reasons=reasons + (["灰区保守不写入"] if gray else []),
        )
        prev_kind = "heading" if accepted else "body"

    stack: List[_StackNode] = []
    root_fam_mem: Dict[str, float] = {}
    root_sig_mem: Dict[Tuple[Any, ...], float] = {}
    for paragraph in structure.paragraphs:
        idx = paragraph.index
        decision = decisions[idx]
        if idx in toc_region or paragraph.generated or not paragraph.visible_text.strip():
            continue
        feat = features[idx]
        token = raw_tokens.get(idx)
        if decision.kind == "anchor":
            h = int(paragraph.heading_level or 1)
            while len(stack) > max(0, h - 1):
                stack.pop()
            if decision.family != "SIG":
                sig = None
                family, base_rank, num_path = _token_fields(token)[:3]
            else:
                family, base_rank, num_path = "SIG", 1, None
                sig = _sig_of(feat, body_pt)
            node_raw, _gap = _compute_raw(
                family, base_rank, num_path, sig, stack, root_fam_mem, root_sig_mem
            )
            if stack and stack[-1].raw >= node_raw and family == "SIG":
                node_raw = stack[-1].raw + 1.0
            _push_node(node_raw, family, num_path, sig, stack, root_fam_mem, root_sig_mem)
            decision.raw = node_raw
            continue
        if not decision.is_heading:
            continue
        if decision.family == "SIG":
            sig = _sig_of(feat, body_pt)
            node_raw, gap = _compute_raw(
                "SIG", 1, None, sig, stack, root_fam_mem, root_sig_mem
            )
            num_path = None
            family = "SIG"
        else:
            sig = None
            family, base_rank, num_path = _token_fields(token)[:3]
            node_raw, gap = _compute_raw(
                family, base_rank, num_path, None, stack, root_fam_mem, root_sig_mem
            )
        level = _push_node(
            node_raw, family, num_path, sig, stack, root_fam_mem, root_sig_mem
        )
        decision.raw = node_raw
        decision.level = min(9, level)
        decision.level_clamped = level > 9
        decision.level_gap_compressed = gap
        if level > 9:
            decision.reasons.append(f"层级{level}超深截断为9")

    return HeadingRuleAnalysis(baseline=baseline, decisions=decisions)


def _token_fields(token: Optional[Dict[str, Any]]) -> Tuple[str, int, Optional[Tuple[int, ...]], bool]:
    if token is None:
        return "", 0, None, False
    return (
        str(token["family"]), int(token["base_rank"]),
        token.get("num_path"), bool(token["strong"]),
    )


def _detect_list_runs(features: Dict[int, _Features]) -> set:
    result: set = set()
    group: List[_Features] = []

    def flush() -> None:
        if len(group) >= 3:
            endings = sum(1 for item in group if item.text.rstrip()[-1:] in _LIST_END_CHARS)
            if endings * 2 >= len(group):
                for item in group:
                    result.add(item.paragraph.index)
        group.clear()

    prev_key: Optional[Tuple[str, int]] = None
    prev_index: Optional[int] = None
    for idx in sorted(features):
        feat = features[idx]
        info = feat.num_info
        key = (info.num_id, info.ilvl) if info is not None else None
        contiguous = prev_index is not None and idx - prev_index <= 2
        if key is not None and key == prev_key and contiguous:
            group.append(feat)
        else:
            flush()
            group = [feat] if key is not None else []
        prev_key = key
        prev_index = idx
    flush()
    return result


def _next_nonempty_feature(
    features: Dict[int, _Features], ordered: Sequence[HeadingParagraph], pos: int
) -> Optional[_Features]:
    for nxt in ordered[pos + 1:]:
        if nxt.visible_text.strip():
            return features[nxt.index]
    return None


def _score_candidate(
    feat: _Features,
    token: Optional[Dict[str, Any]],
    body_pt: float,
    body_len_med: float,
    body_first_indent_chars: float,
    body_space_before: float,
    doc_has_dot: bool,
    list_like_indices: set,
    features: Dict[int, _Features],
    ordered: Sequence[HeadingParagraph],
    pos: int,
    prev_kind: str,
    num_label: str,
) -> Tuple[float, List[str]]:
    score = 0.20
    reasons = ["基准+0.20"]
    text = feat.text

    if feat.num_info is not None and feat.num_info.is_bullet:
        score -= 0.45
        reasons.append("项目符号列表-0.45")
    if _MANUAL_BULLET_RE.match(text):
        score -= 0.45
        reasons.append("手工列表符号-0.45")
    if feat.paragraph.index in list_like_indices:
        score -= 0.45
        reasons.append("连续列表条目-0.45")

    if token is not None:
        if token["strong"] or (token["family"] == "BARE" and doc_has_dot):
            score += 0.35
            reasons.append(f"强编号({token['family']})+0.35")
        else:
            score += 0.25
            reasons.append(f"弱编号({token['family']})+0.25")
    elif feat.num_info is not None and not feat.num_info.is_bullet:
        score += 0.25
        reasons.append("自动编号+0.25")

    main_pt = feat.main_size if feat.main_size is not None else body_pt
    if main_pt >= body_pt + 1.0:
        size_bonus = min(0.25, 0.18 + min(0.07, max(0.0, main_pt - body_pt - 1.0) * 0.02))
        score += size_bonus
        reasons.append(f"字号突出+{size_bonus:.2f}")

    if feat.bold_ratio >= 0.7:
        score += 0.15
        reasons.append("加粗占比≥0.7+0.15")

    if body_first_indent_chars >= 1.5 and feat.first_indent_chars < 0.2:
        score += 0.10
        reasons.append("正文缩进习惯下顶格+0.10")

    if feat.paragraph.centered and abs(feat.left_twips - feat.right_twips) < 120:
        score += 0.08
        reasons.append("居中对称+0.08")

    if feat.space_before_pt > body_space_before + 4.0 or feat.page_break_before:
        score += 0.08
        reasons.append("段前间距/分页符+0.08")

    limit = min(28.0, max(12.0, 0.6 * body_len_med))
    if len(text) <= limit and prev_kind in ("start", "body", "heading"):
        score += 0.08
        reasons.append("短而独立+0.08")

    clause_label = bool(_has_num_label(num_label)) if num_label else False
    is_clause_start = clause_label or bool(_has_num_label(text))
    if is_clause_start and len(text) > 28 and _CLAUSE_PREDICATE_RE.search(text):
        score -= 0.35
        reasons.append("条款正文谓语陷阱-0.35")

    if _CROSS_REF_RE.match(text) or ("详见" in text and len(text) > 20):
        score -= 0.50
        reasons.append("交叉引用-0.50")

    if text.rstrip().endswith(("：", ":")):
        nxt = _next_nonempty_feature(features, ordered, pos)
        if nxt is not None:
            nxt_bullet = (nxt.num_info is not None and nxt.num_info.is_bullet) or bool(
                _MANUAL_BULLET_RE.match(nxt.text)
            )
            if nxt_bullet:
                score -= 0.20
                reasons.append("冒号引导无编号列表-0.20")

    if "。" in text and len(text) > 30:
        score -= 0.25
        reasons.append("句中句号长句-0.25")

    return max(0.0, min(1.0, round(score, 4))), reasons
