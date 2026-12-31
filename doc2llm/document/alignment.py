from __future__ import annotations

import re
from dataclasses import dataclass
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Sequence, Set, Tuple

from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import (
    PageLayout,
    SpanInfo,
    TextCandidate,
    _center_in_regions,
)
from doc2llm.schema import (
    HeadingBlock,
    ListBlock,
    PageResult,
    ParagraphBlock,
    Run,
    Warning,
)

log = get_logger()

_CJK_RE = re.compile(r"[\u3400-\u9fff\u3000-\u303f\uff00-\uffef]")
_NO_SPACE_BEFORE = set("，。；：！？、）》」』”’,.;:!?%)]}")
_BULLET_MARKER_RE = re.compile(r"^\s*[•·●○◦▪▫‣∙*\-–—]+\s*")
NUMBER_MARKER_RE = re.compile(
    r"^\s*(?:"
    r"\d{1,2}[.、)）](?!\d)\s*|"
    r"\(\d{1,2}\)\s*|"
    r"[（(]\d{1,2}[）)]\s*|"
    r"\[\d{1,3}\]\s*|"
    r"[一二三四五六七八九十百]+[、.]\s*"
    r")"
)
_WHITESPACE_RE = re.compile(r"[ \t\r\n]+")
_NON_WORD_RE = re.compile(r"[\s\W_]+", re.UNICODE)

_MIN_FUZZY_SCORE = 0.72


@dataclass(frozen=True)
class _RunStyle:
    bold: Optional[bool]
    italic: Optional[bool]
    superscript: Optional[bool]
    font: Optional[str]
    size_pt: Optional[float]
    color: Optional[str]


_DEFAULT_STYLE = _RunStyle(None, None, None, None, None, None)


@dataclass
class _Piece:
    text: str
    style: _RunStyle


def _is_cjk(char: str) -> bool:
    return bool(char) and bool(_CJK_RE.match(char))


def _clean_text(text: str) -> str:
    return _WHITESPACE_RE.sub(" ", text)


def _color_hex(value: int) -> Optional[str]:
    red = (value >> 16) & 0xFF
    green = (value >> 8) & 0xFF
    blue = value & 0xFF
    if max(red, green, blue) <= 40:
        return None
    return f"#{red:02x}{green:02x}{blue:02x}"


def _style_of(span: SpanInfo) -> _RunStyle:
    return _RunStyle(
        bold=True if span.flags & 16 else None,
        italic=True if span.flags & 2 else None,
        superscript=True if span.flags & 1 else None,
        font=span.font or None,
        size_pt=round(span.size, 2) if span.size > 0 else None,
        color=_color_hex(span.color),
    )


def _append(pieces: List[_Piece], text: str, style: _RunStyle) -> None:
    if not text:
        return
    if pieces and pieces[-1].style == style:
        pieces[-1].text += text
    else:
        pieces.append(_Piece(text=text, style=style))


def _last_char(pieces: List[_Piece]) -> str:
    for piece in reversed(pieces):
        if piece.text:
            return piece.text[-1]
    return ""


def _separator(left: str, right: str) -> str:
    if not left or not right:
        return ""
    if left.isspace() or right.isspace():
        return ""
    if right in _NO_SPACE_BEFORE:
        return ""
    if _is_cjk(left) or _is_cjk(right):
        return ""
    return " "


def _append_separator(pieces: List[_Piece], separator: str) -> None:
    if separator and pieces:
        pieces[-1].text += separator


def _break_line(pieces: List[_Piece], next_text: str) -> None:
    left = _last_char(pieces)
    right = next_text[0] if next_text else ""
    if not left or not right:
        return
    if left == "-" and right.isalpha() and right.islower():
        for index in range(len(pieces) - 1, -1, -1):
            piece = pieces[index]
            if piece.text:
                piece.text = piece.text[:-1]
                if not piece.text:
                    pieces.pop(index)
                break
        return
    _append_separator(pieces, _separator(left, right))


def _pieces_from_candidates(candidates: Sequence[TextCandidate]) -> List[_Piece]:
    pieces: List[_Piece] = []
    for candidate_index, candidate in enumerate(candidates):
        spans = candidate.spans
        if not spans:
            text = _clean_text(candidate.text).strip()
            if text:
                if candidate_index > 0:
                    _append_separator(
                        pieces, _separator(_last_char(pieces), text[0])
                    )
                _append(pieces, text, _DEFAULT_STYLE)
            continue

        first_span = True
        previous_line: Optional[int] = None
        for span in spans:
            text = _clean_text(span.text)
            if not text:
                continue
            if candidate_index > 0 and first_span:
                _append_separator(
                    pieces, _separator(_last_char(pieces), text[0])
                )
            if previous_line is not None and span.line_no != previous_line:
                _break_line(pieces, text)
            _append(pieces, text, _style_of(span))
            first_span = False
            previous_line = span.line_no
    return pieces


def _finalize_runs(pieces: List[_Piece]) -> List[Run]:
    # Trim leading blanks in one slice instead of repeated ``pop(0)`` (O(n²)).
    start = 0
    while start < len(pieces) and not pieces[start].text.strip():
        start += 1
    if start:
        del pieces[:start]
    if pieces:
        pieces[0].text = pieces[0].text.lstrip()
    while pieces and not pieces[-1].text.strip():
        pieces.pop()
    if pieces:
        pieces[-1].text = pieces[-1].text.rstrip()

    runs: List[Run] = []
    for piece in pieces:
        if not piece.text:
            continue
        runs.append(
            Run(
                text=piece.text,
                bold=piece.style.bold,
                italic=piece.style.italic,
                superscript=piece.style.superscript,
                font=piece.style.font,
                size_pt=piece.style.size_pt,
                color=piece.style.color,
            )
        )
    return runs


def build_runs(candidates: Sequence[TextCandidate]) -> List[Run]:
    """Build styled runs from PDF text candidates without model text."""
    return _finalize_runs(_pieces_from_candidates(candidates))


def _normalize_for_match(text: str) -> str:
    return _NON_WORD_RE.sub("", text).lower()


class _CandidateIndex:
    """Pre-normalized candidates for repeated best-match lookups on one page."""

    def __init__(self, candidates: Sequence[TextCandidate]) -> None:
        self._entries: List[Tuple[TextCandidate, str]] = []
        for candidate in candidates:
            normalized = _normalize_for_match(candidate.text)
            if normalized:
                self._entries.append((candidate, normalized))

    def best_match(self, text: str) -> Optional[TextCandidate]:
        target = _normalize_for_match(text)
        if not target:
            return None
        target_len = len(target)
        best: Optional[TextCandidate] = None
        best_score = 0.0
        for candidate, normalized in self._entries:
            if target in normalized or normalized in target:
                return candidate
            upper = (
                2.0
                * min(target_len, len(normalized))
                / (target_len + len(normalized))
            )
            if upper <= best_score:
                continue
            matcher = SequenceMatcher(None, target, normalized)
            # ``ratio()`` is O(len²); the cheap upper bounds skip hopeless pairs.
            if matcher.quick_ratio() <= best_score:
                continue
            score = matcher.ratio()
            if score > best_score:
                best_score = score
                best = candidate
        return best if best_score >= _MIN_FUZZY_SCORE else None


def _select_candidates(
    block,
    candidate_map: Dict[str, TextCandidate],
    index: _CandidateIndex,
) -> List[TextCandidate]:
    source_ids = block.source.block_ids if block.source else []
    selected = [candidate_map[block_id] for block_id in source_ids if block_id in candidate_map]
    if selected:
        return selected

    if isinstance(block, ListBlock):
        text = "\n".join(block.items).strip()
    else:
        text = block.text.strip() if block.text else ""
        if not text and block.runs:
            text = "".join(run.text for run in block.runs).strip()
    if not text:
        return []
    matched = index.best_match(text)
    return [matched] if matched else []


def _candidate_lines(candidate: TextCandidate) -> List[List[SpanInfo]]:
    groups: Dict[int, List[SpanInfo]] = {}
    for span in candidate.spans:
        groups.setdefault(span.line_no, []).append(span)
    return [groups[key] for key in sorted(groups)]


def _candidate_subset(
    candidate: TextCandidate, lines: List[List[SpanInfo]]
) -> Optional[TextCandidate]:
    spans = [span for line in lines for span in line]
    if not spans:
        return None
    boxes = [span.bbox for span in spans]
    text = "\n".join("".join(span.text for span in line) for line in lines).strip()
    return TextCandidate(
        block_id=candidate.block_id,
        bbox=(
            min(box[0] for box in boxes),
            min(box[1] for box in boxes),
            max(box[2] for box in boxes),
            max(box[3] for box in boxes),
        ),
        text=text,
        font_size=candidate.font_size,
        bold=candidate.bold,
        font=candidate.font,
        spans=spans,
    )


def _candidate_refs(page: PageResult) -> Dict[str, List[str]]:
    """Map each candidate id to the block types that reference it."""
    refs: Dict[str, List[str]] = {}
    for block in page.blocks:
        if block.type not in ("heading", "paragraph", "list"):
            continue
        source_ids = set(block.source.block_ids) if block.source else set()
        for block_id in source_ids:
            refs.setdefault(block_id, []).append(block.type)
    return refs


def _split_plans(
    refs: Dict[str, List[str]],
    candidate_map: Dict[str, TextCandidate],
) -> Dict[str, Tuple[TextCandidate, TextCandidate]]:
    """Pre-split candidates shared by one heading and one or more paragraphs.

    模型常把“标题行 + 正文行”合在一个候选块里的版面拆成 heading 和
    paragraph 两个块引用同一候选，两块都会回填全文导致文字重复。
    这里按行拆分：heading 取首行，paragraph 取其余行。
    """
    plans: Dict[str, Tuple[TextCandidate, TextCandidate]] = {}
    for block_id, used_as in refs.items():
        if len(used_as) < 2:
            continue
        if used_as.count("heading") != 1 or used_as.count("paragraph") < 1:
            continue
        candidate = candidate_map.get(block_id)
        if candidate is None:
            continue
        lines = _candidate_lines(candidate)
        if len(lines) < 2:
            continue
        head_part = _candidate_subset(candidate, lines[:1])
        body_part = _candidate_subset(candidate, lines[1:])
        if head_part is None or body_part is None:
            continue
        plans[block_id] = (head_part, body_part)
    return plans


def _list_items(
    candidates: Sequence[TextCandidate], ordered: bool
) -> Tuple[List[str], bool]:
    """Rebuild list items; numeric markers stay verbatim as body text."""
    lines: List[str] = []
    for candidate in candidates:
        lines.extend(
            line.strip() for line in candidate.text.splitlines() if line.strip()
        )

    has_number = any(NUMBER_MARKER_RE.match(line) for line in lines)
    has_bullet = any(_BULLET_MARKER_RE.match(line) for line in lines)
    if has_number:
        ordered = True
    elif has_bullet:
        ordered = False

    items: List[str] = []
    for line in lines:
        if NUMBER_MARKER_RE.match(line):
            items.append(line)
        elif _BULLET_MARKER_RE.match(line):
            if ordered:
                items.append(line)
                continue
            text = _BULLET_MARKER_RE.sub("", line).strip()
            if text:
                items.append(text)
        elif items:
            items[-1] += _separator(items[-1][-1], line[0]) + line
        else:
            items.append(line)
    return items, ordered


_RED_HEADER_ZONE_RATIO = 0.20
_VISION_NUMBERED_HEADING_MAX_CHARS = 30


def _span_is_red(color: int) -> bool:
    red = (color >> 16) & 0xFF
    green = (color >> 8) & 0xFF
    blue = color & 0xFF
    return (
        red >= 140
        and green <= 120
        and blue <= 120
        and red - green >= 50
        and red - blue >= 50
    )


def _hex_color_is_red(color: Optional[str]) -> bool:
    value = (color or "").lstrip("#").strip()
    if len(value) != 6:
        return False
    try:
        red = int(value[0:2], 16)
        green = int(value[2:4], 16)
        blue = int(value[4:6], 16)
    except ValueError:
        return False
    return red >= 0x99 and green <= 0x66 and blue <= 0x66


def _runs_are_red(block) -> bool:
    """True when most visible run text carries a red colour (红头/红字标题)."""
    weighted = sum(len(run.text) for run in block.runs if run.text.strip())
    if weighted <= 0:
        return False
    red_weight = sum(
        len(run.text)
        for run in block.runs
        if run.text.strip() and _hex_color_is_red(run.color)
    )
    return red_weight / weighted >= 0.5


def _candidate_is_red(candidate: TextCandidate) -> bool:
    weighted = sum(len(span.text) for span in candidate.spans if span.text.strip())
    if weighted <= 0:
        return False
    red_weight = sum(
        len(span.text)
        for span in candidate.spans
        if span.text.strip() and _span_is_red(span.color)
    )
    return red_weight / weighted >= 0.5


def _candidate_line_count(candidate: TextCandidate) -> int:
    line_nos = {
        span.line_no for span in candidate.spans if span.text.strip()
    }
    if len(line_nos) > 1:
        return len(line_nos)
    return len(
        [line for line in candidate.text.splitlines() if line.strip()]
    )


def _heading_to_paragraph(block: HeadingBlock) -> ParagraphBlock:
    return ParagraphBlock(
        id=block.id,
        type="paragraph",
        text=block.text,
        runs=block.runs,
        style=block.style,
        source=block.source,
        continued_from_previous=False,
        continues_following_page=False,
    )


def demote_body_like_headings(
    page: PageResult,
    layout: PageLayout,
    warnings: List[Warning],
    table_regions: Optional[Sequence] = None,
) -> PageResult:
    """Turn letterhead, table rows and wrapped numbered lines into body text."""
    candidate_map = {
        candidate.block_id: candidate for candidate in layout.text_candidates
    }
    index = _CandidateIndex(layout.text_candidates)
    blocks: List = []
    for block in page.blocks:
        if not isinstance(block, HeadingBlock):
            blocks.append(block)
            continue

        text = block.text or "".join(run.text for run in block.runs)
        compact = " ".join(text.split())
        candidates = _select_candidates(block, candidate_map, index)
        top_red = any(
            _candidate_is_red(candidate)
            and (candidate.bbox[1] + candidate.bbox[3]) / 2
            <= layout.height_pt * _RED_HEADER_ZONE_RATIO
            for candidate in candidates
        ) or _runs_are_red(block)
        in_table = (
            bool(candidates)
            and bool(table_regions)
            and all(
                _center_in_regions(candidate.bbox, table_regions)
                for candidate in candidates
            )
        )
        numbered = bool(NUMBER_MARKER_RE.match(compact))
        multiline = any(
            _candidate_line_count(candidate) > 1 for candidate in candidates
        )
        vision_wrapped = (
            not candidates
            and numbered
            and (
                "\n" in text
                or len(compact) > _VISION_NUMBERED_HEADING_MAX_CHARS
                or any(char in compact for char in "。；;")
            )
        )

        if in_table:
            blocks.append(_heading_to_paragraph(block))
            warnings.append(
                Warning(
                    page=page.page,
                    code="HEADING_DEMOTED_TABLE_ROW",
                    message=f"表格区域内的“{compact[:30]}”已按正文输出",
                )
            )
            log.info("  块 {} 位于表格区域，降级为正文", block.id)
            continue
        if top_red:
            blocks.append(_heading_to_paragraph(block))
            warnings.append(
                Warning(
                    page=page.page,
                    code="HEADING_DEMOTED_RED_HEADER",
                    message=f"顶部红色文头“{compact[:30]}”已按正文输出",
                )
            )
            log.info("  块 {} 顶部红色文头降级为正文", block.id)
            continue
        if numbered and (multiline or vision_wrapped):
            blocks.append(_heading_to_paragraph(block))
            warnings.append(
                Warning(
                    page=page.page,
                    code="HEADING_DEMOTED_MULTILINE_NUMBER",
                    message=f"带序号且跨行的内容“{compact[:30]}”已按正文输出",
                )
            )
            log.info("  块 {} 带序号跨行标题降级为正文", block.id)
            continue
        blocks.append(block)
    page.blocks = blocks
    return page


def _resolve_block_candidates(
    block,
    candidate_map: Dict[str, TextCandidate],
    index: _CandidateIndex,
    plans: Dict[str, Tuple[TextCandidate, TextCandidate]],
    consumed: Set[str],
    part_used: Set[Tuple[str, str]],
) -> Optional[List[TextCandidate]]:
    """Pick candidates for one block, skipping text already used by others.

    Returns ``None`` when every referenced candidate was already emitted
    verbatim in an earlier block — the block is a duplicate and is dropped.
    An empty list means the block has no candidates at all and keeps its
    model text.
    """
    selected = _select_candidates(block, candidate_map, index)
    if not selected:
        return []

    resolved: List[TextCandidate] = []
    for candidate in selected:
        block_id = candidate.block_id
        if block_id in plans:
            # 共享候选按行拆分：每个 (候选, 块类型) 只取一次对应部分。
            key = (block_id, block.type)
            if key in part_used:
                continue
            part_used.add(key)
            part = plans[block_id][0 if block.type == "heading" else 1]
            resolved.append(part)
            continue
        if block_id in consumed:
            continue
        consumed.add(block_id)
        resolved.append(candidate)
    if not resolved:
        return None
    return resolved


def align_page(page: PageResult, layout: PageLayout) -> PageResult:
    """Fill hybrid-page blocks with verbatim text and run styles from PDF spans."""
    if page.mode == "vision":
        return page

    candidate_map = {candidate.block_id: candidate for candidate in layout.text_candidates}
    index = _CandidateIndex(layout.text_candidates)
    refs = _candidate_refs(page)
    plans = _split_plans(refs, candidate_map)

    consumed: Set[str] = set()
    part_used: Set[Tuple[str, str]] = set()
    kept: List = []
    for block in page.blocks:
        if block.type in ("heading", "paragraph"):
            selected = _resolve_block_candidates(
                block, candidate_map, index, plans, consumed, part_used
            )
            if selected is None:
                log.warning(
                    "块 {}（{}）引用的候选块文字已在前面的块中输出，重复块已丢弃",
                    block.id or "?",
                    block.type,
                )
                continue
            if not selected:
                if block.source and block.source.block_ids:
                    log.warning(
                        "块 {} 引用的候选块不存在，保留模型文本", block.id
                    )
                kept.append(block)
                continue
            runs = _finalize_runs(_pieces_from_candidates(selected))
            if runs:
                block.runs = runs
                block.text = "".join(run.text for run in runs)
            kept.append(block)
        elif block.type == "list":
            selected = _select_candidates(block, candidate_map, index)
            fresh = [
                candidate
                for candidate in selected
                if candidate.block_id not in consumed
                and candidate.block_id not in plans
            ]
            if selected and not fresh:
                log.warning(
                    "列表块 {} 引用的候选块文字已在前面的块中输出，重复块已丢弃",
                    block.id or "?",
                )
                continue
            if fresh:
                items, ordered = _list_items(fresh, block.ordered)
                if items:
                    block.items = items
                    block.ordered = ordered
                    for candidate in fresh:
                        consumed.add(candidate.block_id)
            kept.append(block)
        else:
            kept.append(block)
    page.blocks = kept
    return page