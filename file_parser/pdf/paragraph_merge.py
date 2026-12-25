from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from doc2llm.schema import PageBreakBlock, ParagraphBlock, Run, SourceRef

_HSPACE_RE = re.compile(r"[^\S\n]+")
_NO_SPACE_BEFORE = frozenset("，。、；：？！％）》】”’,.;:!?)]}")
_NO_SPACE_AFTER = frozenset("（《“‘([{")
_CJK_RE_CLASS = r"㐀-鿿豈-﫿"
_CJK_SPACE_RE = re.compile(f"(?<=[{_CJK_RE_CLASS}]) +(?=[{_CJK_RE_CLASS}])")
_TERMINAL_END_CHARS = frozenset("。！？!?")
_CLOSING_QUOTES = frozenset("”’\"')）】》」』")
_SKIP_M_BLOCK_TYPES = {"code", "index"}


def _is_cjk(char: str) -> bool:
    if not char:
        return False
    code = ord(char)
    return (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0xF900 <= code <= 0xFAFF
    )


def _boundary_mode(left: str, right: str) -> Tuple[bool, str]:
    if not left or not right:
        return False, ""
    if left.endswith("-"):
        if (
            len(left) >= 2
            and left[-2].isascii()
            and left[-2].isalpha()
            and right[0].isascii()
            and right[0].islower()
        ):
            return True, ""
        return False, ""
    if right[0] in _NO_SPACE_BEFORE or left[-1] in _NO_SPACE_AFTER:
        return False, ""
    if _is_cjk(left[-1]) or _is_cjk(right[0]):
        return False, ""
    return False, " "


def join_two_texts(left: Any, right: Any) -> str:
    l_text = _HSPACE_RE.sub(" ", str(left or "")).strip()
    r_text = _HSPACE_RE.sub(" ", str(right or "")).strip()
    if not l_text:
        return r_text
    if not r_text:
        return l_text
    drop_hyphen, sep = _boundary_mode(l_text, r_text)
    if drop_hyphen:
        l_text = l_text[:-1]
    return f"{l_text}{sep}{r_text}"


def join_wrapped_lines(text: Any) -> str:
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = [
        cleaned
        for cleaned in (
            _HSPACE_RE.sub(" ", part).strip() for part in raw.split("\n")
        )
        if cleaned
    ]
    result = ""
    for line in lines:
        result = join_two_texts(result, line)
    return _CJK_SPACE_RE.sub("", result)


def _ends_sentence(text: Any) -> bool:
    value = str(text or "").rstrip()
    while value and value[-1] in _CLOSING_QUOTES:
        value = value[:-1].rstrip()
    if not value:
        return False
    return value[-1] in _TERMINAL_END_CHARS or value[-1] == "."


def _bbox_of(block: Any) -> Optional[Tuple[float, float, float, float]]:
    source = getattr(block, "source", None)
    raw = getattr(source, "bbox", None) if source is not None else None
    if not isinstance(raw, (list, tuple)) or len(raw) != 4:
        return None
    try:
        x0, y0, x1, y1 = (float(item) for item in raw)
    except (TypeError, ValueError):
        return None
    if x1 <= x0 or y1 <= y0:
        return None
    return x0, y0, x1, y1


def _page_of(block: Any, prov: Dict[str, Any]) -> Optional[int]:
    source = getattr(block, "source", None)
    value = getattr(source, "page", None) if source is not None else None
    if value is None:
        value = prov.get("page")
    if isinstance(value, bool) or value is None:
        return None
    try:
        page = int(value)
    except (TypeError, ValueError):
        return None
    return page if page > 0 else None


def _page_width(
    page: Optional[int], page_widths: Optional[Dict[int, float]]
) -> Optional[float]:
    if page is None or not page_widths:
        return None
    value = page_widths.get(page)
    return float(value) if value and value > 0 else None


def _is_centered_short(block: ParagraphBlock, page_width: Optional[float]) -> bool:
    if block.style is not None and block.style.align == "center":
        return True
    bbox = _bbox_of(block)
    if bbox is None or not page_width or page_width <= 0:
        return False
    width = bbox[2] - bbox[0]
    if width >= page_width * 0.6:
        return False
    center = (bbox[0] + bbox[2]) / 2.0
    return abs(center - page_width / 2.0) <= page_width * 0.08


def _is_mergeable(block: Any, prov: Dict[str, Any]) -> bool:
    if not isinstance(block, ParagraphBlock):
        return False
    if prov.get("placeholder"):
        return False
    m_type = str(prov.get("m_block_type") or "").strip().lower()
    if m_type in _SKIP_M_BLOCK_TYPES or prov.get("formula"):
        return False
    if prov.get("mineru_table_fallback") or prov.get("kind") == "formula":
        return False
    return bool((block.text or "").strip())


def _height_ratio_ok(
    ba: Tuple[float, float, float, float],
    bb: Tuple[float, float, float, float],
) -> bool:
    ha = ba[3] - ba[1]
    hb = bb[3] - bb[1]
    if ha <= 0 or hb <= 0:
        return False
    ratio = hb / ha
    # 允许候选块跨 1~2 行产生的 bbox 高度差，字号级差异仍会被排除
    return 0.65 <= ratio <= 1.55


def _match_same_page(
    a: ParagraphBlock,
    prov_a: Dict[str, Any],
    b: ParagraphBlock,
    prov_b: Dict[str, Any],
    page_widths: Optional[Dict[int, float]],
    tail_bbox: Optional[Tuple[float, float, float, float]] = None,
    page_a_override: Optional[int] = None,
) -> Optional[str]:
    if not _is_mergeable(a, prov_a) or not _is_mergeable(b, prov_b):
        return None
    page_a = page_a_override if page_a_override is not None else _page_of(a, prov_a)
    page_b = _page_of(b, prov_b)
    if page_a is None or page_a != page_b:
        return None
    ba = tail_bbox or _bbox_of(a)
    bb = _bbox_of(b)
    if ba is None or bb is None or not _height_ratio_ok(ba, bb):
        return None
    gap = bb[1] - ba[3]
    line_h = ba[3] - ba[1]
    if gap < -3.0 or gap > max(6.0, 0.6 * line_h):
        return None
    # 允许前行带首行缩进（a 比 b 靠右），但后行不应再带新起段落的右缩进
    if bb[0] - ba[0] > 12.0 or ba[0] - bb[0] > max(12.0, 2.5 * line_h):
        return None
    if _ends_sentence(a.text):
        return None
    page_width = _page_width(page_a, page_widths)
    if _is_centered_short(a, page_width) or _is_centered_short(b, page_width):
        return None
    return "same_page_wrap"


def _match_cross_page(
    a: ParagraphBlock,
    prov_a: Dict[str, Any],
    b: ParagraphBlock,
    prov_b: Dict[str, Any],
    last_a_page: Optional[int],
    page_b: Optional[int],
    page_widths: Optional[Dict[int, float]],
) -> Optional[str]:
    if last_a_page is None or page_b is None or page_b != last_a_page + 1:
        return None
    if not _is_mergeable(a, prov_a) or not _is_mergeable(b, prov_b):
        return None
    bb = _bbox_of(b)
    page_b_width = _page_width(page_b, page_widths)
    if _is_centered_short(b, page_b_width):
        return None

    if prov_b.get("continues_prev") is True:
        prev_original = prov_b.get("prev_page_original")
        prev_ok = True
        if prev_original is not None and not isinstance(prev_original, bool):
            try:
                prev_ok = int(prev_original) == last_a_page
            except (TypeError, ValueError):
                prev_ok = False
        if prev_ok:
            return "mineru_continues_prev"

    if (
        a.continues_following_page or b.continued_from_previous
    ) and not _ends_sentence(a.text):
        return "vlm_flags"

    ba = _bbox_of(a)
    if ba is None or bb is None or not _height_ratio_ok(ba, bb):
        return None
    if _ends_sentence(a.text) or abs(bb[0] - ba[0]) > 18.0:
        return None
    page_a_width = _page_width(last_a_page, page_widths)
    if page_a_width and (ba[2] - ba[0]) < 0.35 * page_a_width:
        return None
    return "cross_page_layout"


def _merge_runs(runs_a: Sequence[Run], runs_b: Sequence[Run]) -> List[Run]:
    ra = [run.model_copy() for run in runs_a if run.text]
    rb = [run.model_copy() for run in runs_b if run.text]
    while ra and not ra[-1].text.strip():
        ra.pop()
    while rb and not rb[0].text.strip():
        rb.pop(0)
    if not ra or not rb:
        return []
    ra[-1].text = ra[-1].text.rstrip()
    rb[0].text = rb[0].text.lstrip()
    l_text = "".join(run.text for run in ra)
    r_text = "".join(run.text for run in rb)
    drop_hyphen, sep = _boundary_mode(l_text, r_text)
    if drop_hyphen and ra[-1].text.endswith("-"):
        ra[-1].text = ra[-1].text[:-1]
    merged = list(ra)
    if sep:
        merged.append(ra[-1].model_copy(update={"text": sep}))
    merged.extend(rb)
    return [run for run in merged if run.text]


def _merge_pair(
    a: ParagraphBlock,
    prov_a: Dict[str, Any],
    b: ParagraphBlock,
    prov_b: Dict[str, Any],
    reason: str,
) -> Tuple[ParagraphBlock, Dict[str, Any]]:
    if a.runs and b.runs:
        runs = _merge_runs(a.runs, b.runs)
        text = "".join(run.text for run in runs) if runs else join_two_texts(a.text, b.text)
    else:
        runs = []
        text = join_two_texts(a.text, b.text)

    block_ids: List[str] = []
    for value in list(a.source.block_ids if a.source else []) + list(
        b.source.block_ids if b.source else []
    ):
        item = str(value or "")
        if item and item not in block_ids:
            block_ids.append(item)

    if a.source is not None:
        source = a.source.model_copy(update={"block_ids": block_ids})
    else:
        source = SourceRef(page=_page_of(a, prov_a), block_ids=block_ids)

    pages: List[int] = []
    raw_pages = prov_a.get("merged_pages")
    candidates: List[Any] = (
        list(raw_pages) if isinstance(raw_pages, list) else [_page_of(a, prov_a)]
    )
    candidates.append(_page_of(b, prov_b))
    if isinstance(prov_b.get("merged_pages"), list):
        candidates.extend(prov_b["merged_pages"])
    for value in candidates:
        if value is None or isinstance(value, bool):
            continue
        try:
            page_no = int(value)
        except (TypeError, ValueError):
            continue
        if page_no > 0 and page_no not in pages:
            pages.append(page_no)
    pages.sort()

    prov = dict(prov_a)
    reasons = [
        str(item) for item in (prov_a.get("merge_reasons") or []) if str(item)
    ]
    if reason not in reasons:
        reasons.append(reason)
    prov.update(
        {
            "merged": True,
            "merged_pages": pages,
            "merged_block_ids": block_ids,
            "merge_reasons": reasons,
        }
    )
    merged = a.model_copy(
        update={
            "text": text,
            "runs": runs,
            "source": source,
            "continued_from_previous": False,
            "continues_following_page": False,
        }
    )
    return merged, prov


def merge_paragraphs(
    blocks: Sequence[Any],
    provenances: Sequence[Dict[str, Any]],
    page_widths: Optional[Dict[int, float]] = None,
) -> Tuple[List[Any], List[Dict[str, Any]]]:
    out_blocks: List[Any] = []
    out_provs: List[Dict[str, Any]] = []
    tail_boxes: List[Optional[Tuple[float, float, float, float]]] = []
    for index, block in enumerate(blocks):
        raw_prov = provenances[index] if index < len(provenances) else {}
        prov = dict(raw_prov) if isinstance(raw_prov, dict) else {}

        cursor = len(out_blocks) - 1
        while cursor >= 0 and isinstance(out_blocks[cursor], PageBreakBlock):
            cursor -= 1
        has_tail_pagebreak = cursor >= 0 and cursor != len(out_blocks) - 1

        if has_tail_pagebreak and isinstance(out_blocks[cursor], ParagraphBlock):
            target = out_blocks[cursor]
            target_prov = out_provs[cursor]
            merged_pages = target_prov.get("merged_pages")
            if isinstance(merged_pages, list) and merged_pages:
                last_page = max(int(item) for item in merged_pages)
            else:
                last_page = _page_of(target, target_prov)
            reason = _match_cross_page(
                target,
                target_prov,
                block,
                prov,
                last_page,
                _page_of(block, prov),
                page_widths,
            )
            if reason:
                merged_block, merged_prov = _merge_pair(
                    target, target_prov, block, prov, reason
                )
                out_blocks[cursor] = merged_block
                out_provs[cursor] = merged_prov
                tail_boxes[cursor] = _bbox_of(block)
                continue

        if cursor >= 0 and isinstance(out_blocks[cursor], ParagraphBlock):
            target = out_blocks[cursor]
            target_prov = out_provs[cursor]
            merged_pages = target_prov.get("merged_pages")
            if isinstance(merged_pages, list) and merged_pages:
                target_page = max(int(item) for item in merged_pages)
            else:
                target_page = _page_of(target, target_prov)
            block_page = _page_of(block, prov)
            if not has_tail_pagebreak or (
                target_page is not None and target_page == block_page
            ):
                reason = _match_same_page(
                    target,
                    target_prov,
                    block,
                    prov,
                    page_widths,
                    tail_bbox=tail_boxes[cursor],
                    page_a_override=target_page if has_tail_pagebreak else None,
                )
                if reason:
                    merged_block, merged_prov = _merge_pair(
                        target, target_prov, block, prov, reason
                    )
                    out_blocks[cursor] = merged_block
                    out_provs[cursor] = merged_prov
                    tail_boxes[cursor] = _bbox_of(block)
                    continue

        out_blocks.append(block)
        out_provs.append(prov)
        tail_boxes.append(_bbox_of(block))

    for index, prov in enumerate(out_provs):
        prov["index"] = index
    return out_blocks, out_provs
