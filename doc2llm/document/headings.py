from __future__ import annotations

import re
from difflib import SequenceMatcher
from statistics import median
from typing import Dict, List, Optional, Sequence, Tuple

from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import PageLayout, TextCandidate
from doc2llm.pdf2img.toc import TocEntry
from doc2llm.schema import Block, HeadingBlock, ParagraphBlock, Warning

log = get_logger()

_MAX_HEADING_LEVEL = 3

_SIZE_TOLERANCE_PT = 0.75
_TOC_MATCH_THRESHOLD = 0.8
_TOC_MATCH_WINDOW = 80
_TITLE_CENTER_TOLERANCE = 0.08
_TITLE_MAX_WIDTH_RATIO = 0.8

_DOTTED_NUMBER_RE = re.compile(
    r"^\s*(\d{1,2}(?:\s*[.．]\s*\d{1,2}){0,5})"
    r"(?=\s|[、.．,:：\-—)）]|[\u3400-\u9fff]|$)"
)
_CHAPTER_NUMBER_RE = re.compile(
    r"^\s*第\s*[一二三四五六七八九十百千零〇两\d]+\s*(章|节|篇|部)"
)


def _heading_size(block: HeadingBlock) -> Optional[float]:
    sizes = [run.size_pt for run in block.runs if run.size_pt and run.size_pt > 0]
    return round(float(median(sizes)), 1) if sizes else None


def _heading_text(block: HeadingBlock) -> str:
    text = (block.text or "").strip()
    if text:
        return " ".join(text.split())
    return " ".join("".join(run.text for run in block.runs).split())


def _numbering_level(text: str) -> Optional[int]:
    """Infer a heading level from a leading numbering prefix."""
    match = _DOTTED_NUMBER_RE.match(text)
    if match:
        depth = len(re.findall(r"\d+", match.group(1)))
        end = match.end()
        if (
            depth < 6
            and end + 1 < len(text)
            and text[end] in ".．"
            and text[end + 1].isdigit()
        ):
            return None
        return min(max(depth, 1), 6)
    match = _CHAPTER_NUMBER_RE.match(text)
    if match:
        return 2 if match.group(1) == "节" else 1
    return None


def _size_ranks(sizes: Sequence[float]) -> Dict[float, int]:
    """Cluster heading font sizes into descending ranks (largest = rank 0)."""
    clusters: List[List[float]] = []
    for size in sorted({round(value, 1) for value in sizes}, reverse=True):
        if not clusters or clusters[-1][-1] - size > _SIZE_TOLERANCE_PT:
            clusters.append([size])
        else:
            clusters[-1].append(size)
    return {
        size: rank
        for rank, cluster in enumerate(clusters)
        for size in cluster
    }


def _fuse_hybrid(blocks: List[Block]) -> List[Block]:
    headings = [block for block in blocks if isinstance(block, HeadingBlock)]
    if not headings:
        return blocks

    numbering = {
        id(block): _numbering_level(_heading_text(block)) for block in headings
    }
    numbered_indexes = [
        index
        for index, block in enumerate(headings)
        if numbering[id(block)] is not None
    ]
    rank_start = numbered_indexes[0] if len(numbered_indexes) >= 2 else 0

    rank_levels: Dict[int, int] = {}
    sized = [
        (block, _heading_size(block)) for block in headings[rank_start:]
    ]
    known_sizes = [size for _, size in sized if size is not None]
    ranks = _size_ranks(known_sizes) if len(set(known_sizes)) >= 2 else {}
    if ranks:
        for block, size in sized:
            if size is not None and size in ranks:
                rank_levels[id(block)] = min(ranks[size] + 1, 6)

    for block in headings:
        number_level = numbering[id(block)]
        if number_level is not None:
            level = number_level
        elif id(block) in rank_levels:
            level = rank_levels[id(block)]
        else:
            level = block.level
        block.level = max(1, min(6, level))

    previous_level = 0
    for block in headings:
        if numbering[id(block)] is None:
            if previous_level and block.level > previous_level + 1:
                block.level = previous_level + 1
        previous_level = block.level

    log.debug(
        "hybrid 标题定级：标题 {} 个，字号簇 {} 个，编号标题 {} 个",
        len(headings),
        len(set(known_sizes)),
        len(numbered_indexes),
    )
    return blocks


def demote_deep_headings(
    blocks: List[Block],
    warnings: List[Warning],
    max_level: int = _MAX_HEADING_LEVEL,
) -> List[Block]:
    """Only levels 1~3 are kept as headings; deeper ones become body text.

    Position is preserved: the heading is replaced in place by a paragraph.
    """
    demoted = 0
    for index, block in enumerate(blocks):
        if not isinstance(block, HeadingBlock) or block.level <= max_level:
            continue
        blocks[index] = ParagraphBlock(
            id=block.id,
            type="paragraph",
            text=block.text,
            runs=block.runs,
            style=block.style,
            source=block.source,
            continued_from_previous=False,
            continues_following_page=False,
        )
        demoted += 1
        warnings.append(
            Warning(
                page=block.source.page if block.source else None,
                code="HEADING_LEVEL_CAPPED",
                message=(
                    f"标题层级超过 {max_level} 级，“"
                    f"{(block.text or '').strip()[:30]}”已按正文输出"
                ),
            )
        )
    if demoted:
        log.info("超过 {} 级的标题 {} 个已降级为正文", max_level, demoted)
    return blocks


def fuse_heading_levels(
    blocks: List[Block], strategy: str = "model"
) -> List[Block]:
    """Reconcile heading levels with font sizes and optional numbering.

    ``model`` keeps model levels, caps them by font-size rank and prevents
    jumps. ``hybrid`` assigns levels from numbering and full-document size
    ranks after the model has decided which blocks are headings.
    """
    if strategy == "hybrid":
        return _fuse_hybrid(blocks)

    # heading_sizes: List[Tuple[HeadingBlock, Optional[float]]] = [
    #     (block, _heading_size(block))
    #     for block in blocks
    #     if isinstance(block, HeadingBlock)
    # ]
    # known_sizes = [size for _, size in heading_sizes if size is not None]
    # ranks = _size_ranks(known_sizes) if len(set(known_sizes)) >= 2 else {}
    #
    # if ranks:
    #     for block, size in heading_sizes:
    #         if size is None:
    #             continue
    #         cap = min(ranks.get(size, 5) + 1, 6)
    #         if block.level > cap:
    #             log.debug(
    #                 "标题 {} 由 H{} 收敛到 H{}（字号 {}pt）",
    #                 block.id,
    #                 block.level,
    #                 cap,
    #                 size,
    #             )
    #             block.level = cap

    # previous_level = 0
    # for block in blocks:
    #     if not isinstance(block, HeadingBlock):
    #         continue
    #     block.level = max(1, min(6, block.level))
    #     if previous_level and block.level > previous_level + 1:
    #         log.debug(
    #             "标题 {} 层级跳级 H{} -> H{}，已收敛到 H{}",
    #             block.id,
    #             previous_level,
    #             block.level,
    #             previous_level + 1,
    #         )
    #         block.level = previous_level + 1
    #     previous_level = block.level

    # 0 级只由 promote_document_title 产生；模型偶尔给出的 0 在此收回 1 级。
    for block in blocks:
        if isinstance(block, HeadingBlock):
            block.level = max(1, min(6, block.level))

    return blocks


def _toc_normalize(text: str) -> str:
    return re.sub(r"[\s\W_]+", "", text or "", flags=re.UNICODE).lower()


def _toc_score(left: str, right: str) -> float:
    if not left or not right:
        return 0.0
    if left == right:
        return 1.0
    if left in right or right in left:
        return max(
            0.85, 2.0 * min(len(left), len(right)) / (len(left) + len(right))
        )
    return SequenceMatcher(None, left, right).ratio()


def _demote_heading(block: HeadingBlock) -> ParagraphBlock:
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


def apply_toc_levels(
    blocks: List[Block],
    entries: Sequence[TocEntry],
    toc_pages: Sequence[int],
    warnings: List[Warning],
) -> int:
    """Level headings from TOC entries, matched in document order.

    Only headings matched to a TOC entry stay headings; headings printed on
    the TOC pages and body headings missing from the TOC both become body text.
    """
    toc_page_set = set(toc_pages)
    for index, block in enumerate(blocks):
        if not isinstance(block, HeadingBlock):
            continue
        page = block.source.page if block.source else None
        if page not in toc_page_set:
            continue
        blocks[index] = _demote_heading(block)
        warnings.append(
            Warning(
                page=page,
                code="HEADING_DEMOTED_TOC_PAGE",
                message=f"目录页上的“{_heading_text(block)[:30]}”已按正文输出",
            )
        )

    headings = [block for block in blocks if isinstance(block, HeadingBlock)]
    if not headings or not entries:
        return 0

    pointer = 0
    matched = 0
    matched_ids = set()
    for entry in entries:
        target = _toc_normalize(entry.title)
        best_index = -1
        best_score = 0.0
        limit = min(len(headings), pointer + _TOC_MATCH_WINDOW)
        for offset in range(pointer, limit):
            score = _toc_score(
                target, _toc_normalize(_heading_text(headings[offset]))
            )
            if score > best_score:
                best_score = score
                best_index = offset
        if best_index < 0 or best_score < _TOC_MATCH_THRESHOLD:
            continue
        heading = headings[best_index]
        heading.level = max(1, min(6, entry.level))
        matched_ids.add(id(heading))
        pointer = best_index + 1
        matched += 1

    demoted = 0
    for index, block in enumerate(blocks):
        if not isinstance(block, HeadingBlock) or id(block) in matched_ids:
            continue
        page = block.source.page if block.source else None
        blocks[index] = _demote_heading(block)
        demoted += 1
        warnings.append(
            Warning(
                page=page,
                code="HEADING_DEMOTED_NOT_IN_TOC",
                message=(
                    f"目录中未出现的“{_heading_text(block)[:30]}”已按正文输出"
                ),
            )
        )

    if matched:
        warnings.append(
            Warning(
                code="HEADING_LEVELS_FROM_TOC",
                message=(
                    f"已按目录确定 {matched} 个标题层级"
                    f"（目录条目 {len(entries)} 个）"
                ),
            )
        )
    if matched < len(entries):
        warnings.append(
            Warning(
                code="TOC_ENTRY_UNMATCHED",
                message=(
                    f"目录有 {len(entries) - matched} 个条目未在正文找到对应标题"
                ),
            )
        )
    log.info(
        "目录定级：条目 {}，命中 {}，未命中 {}，目录外标题降级 {}",
        len(entries),
        matched,
        len(entries) - matched,
        demoted,
    )
    return matched


def _title_candidates(
    block: HeadingBlock, layout: Optional[PageLayout]
) -> List[TextCandidate]:
    if layout is None or not block.source or not block.source.block_ids:
        return []
    wanted = set(block.source.block_ids)
    return [
        candidate
        for candidate in layout.text_candidates
        if candidate.block_id in wanted
    ]


def _title_is_centered(
    block: HeadingBlock,
    layout: Optional[PageLayout],
    candidates: List[TextCandidate],
) -> bool:
    if block.style.align == "center":
        return True
    if layout is None or layout.width_pt <= 0:
        return False
    boxes = [candidate.bbox for candidate in candidates]
    if not boxes and block.source and block.source.bbox:
        boxes = [tuple(block.source.bbox)]
    if not boxes:
        return False
    left = min(box[0] for box in boxes)
    right = max(box[2] for box in boxes)
    if (right - left) >= layout.width_pt * _TITLE_MAX_WIDTH_RATIO:
        return False
    center = (left + right) / 2
    return (
        abs(center - layout.width_pt / 2)
        <= layout.width_pt * _TITLE_CENTER_TOLERANCE
    )


def _title_is_bold(
    block: HeadingBlock, candidates: List[TextCandidate]
) -> bool:
    if candidates:
        return all(candidate.bold for candidate in candidates)
    runs = [run for run in block.runs if (run.text or "").strip()]
    return bool(runs) and all(run.bold is True for run in runs)


def promote_document_title(
    blocks: List[Block],
    layouts: Dict[int, PageLayout],
    toc_pages: Sequence[int],
    warnings: List[Warning],
) -> bool:
    """Make the first centred bold heading on the first non-TOC page level 0.

    Word has no "Heading 0"; the writer maps level 0 to the ``Title`` style.
    """
    toc_page_set = set(toc_pages)
    page = next(
        (
            block.source.page
            for block in blocks
            if block.source
            and block.source.page
            and block.source.page not in toc_page_set
        ),
        None,
    )
    if page is None:
        return False

    layout = layouts.get(page)
    for block in blocks:
        if not isinstance(block, HeadingBlock):
            continue
        if not block.source or block.source.page != page:
            continue
        candidates = _title_candidates(block, layout)
        if not _title_is_centered(block, layout, candidates):
            continue
        if not _title_is_bold(block, candidates):
            continue
        block.level = 0
        warnings.append(
            Warning(
                page=page,
                code="HEADING_PROMOTED_TO_TITLE",
                message=(
                    f"第 {page} 页居中加粗标题“{_heading_text(block)[:30]}”"
                    "已设为 0 级（标题样式）"
                ),
            )
        )
        log.info("第 {} 页标题“{}”已设为 0 级", page, _heading_text(block)[:30])
        return True
    return False