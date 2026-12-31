from __future__ import annotations

import math
from dataclasses import dataclass
from typing import List, Sequence, Tuple

import pymupdf

from doc2llm.pdf2img.layout import PageLayout

# Qwen-VL style models merge 2x2 patches of 14pt, so one input token covers
# roughly 28x28 pixels. Overestimating is safer than overflowing the context.
_VISION_PATCH_PX = 28
_VISION_IMAGE_OVERHEAD = 128
_PROMPT_OVERHEAD_TOKENS = 2600
_MAX_PAGES_PER_BATCH = 8
_HEADER_FOOTER_RATIO = 0.08
_TABLE_BOTTOM_TOLERANCE_PT = 2.0


@dataclass(frozen=True)
class PagePlan:
    page_no: int
    mode: str
    layout: PageLayout
    tokens: int
    ends_with_table: bool


def rendered_size(
    layout: PageLayout, dpi: int, max_image_side: int
) -> Tuple[int, int]:
    width = max(1, int(round(layout.width_pt * dpi / 72.0)))
    height = max(1, int(round(layout.height_pt * dpi / 72.0)))
    longest = max(width, height)
    if longest > max_image_side:
        ratio = max_image_side / longest
        width = max(1, int(width * ratio))
        height = max(1, int(height * ratio))
    return width, height


def estimate_page_tokens(layout: PageLayout, dpi: int, max_image_side: int) -> int:
    width, height = rendered_size(layout, dpi, max_image_side)
    image_tokens = (
        math.ceil(width / _VISION_PATCH_PX)
        * math.ceil(height / _VISION_PATCH_PX)
        + _VISION_IMAGE_OVERHEAD
    )
    candidate_chars = sum(len(candidate.text) for candidate in layout.text_candidates)
    return image_tokens + 240 + max(1, (candidate_chars + 1) // 2)


def _inside_any(bbox, regions: List[pymupdf.Rect]) -> bool:
    rect = pymupdf.Rect(bbox)
    center_x = (rect.x0 + rect.x1) / 2
    center_y = (rect.y0 + rect.y1) / 2
    return any(
        region.x0 <= center_x <= region.x1 and region.y0 <= center_y <= region.y1
        for region in regions
    )


def _display_rect(page: pymupdf.Page, bbox) -> pymupdf.Rect:
    rect = pymupdf.Rect(bbox)
    if page.rotation:
        rect = rect * page.rotation_matrix
    return rect


def page_ends_with_table(
    doc: pymupdf.Document, page_no: int, layout: PageLayout
) -> bool:
    """Best-effort check that the lowest body content on a page is a table.

    Scanned pages usually expose no vector table grid, so they report False and
    rely on the model's own table detection.
    """
    try:
        page = doc[page_no - 1]
        finder = page.find_tables()
        tables = getattr(finder, "tables", None) or []
        regions = [
            _display_rect(page, table.bbox)
            for table in tables
            if getattr(table, "bbox", None)
        ]
    except Exception:
        return False
    if not regions:
        return False

    footer_start = layout.height_pt * (1.0 - _HEADER_FOOTER_RATIO)
    bottoms: List[float] = []
    for candidate in layout.text_candidates + layout.image_candidates:
        bbox = candidate.bbox
        if bbox[3] > footer_start:
            continue
        if _inside_any(bbox, regions):
            continue
        bottoms.append(float(bbox[3]))
    content_bottom = max(bottoms) if bottoms else 0.0
    table_bottom = max(region.y1 for region in regions)
    return table_bottom + _TABLE_BOTTOM_TOLERANCE_PT >= content_bottom


def plan_batches(
    plans: Sequence[PagePlan],
    max_input_tokens: int,
    *,
    max_pages: int = _MAX_PAGES_PER_BATCH,
) -> Tuple[List[List[PagePlan]], List[int]]:
    """Greedily pack consecutive same-mode pages under a token budget.

    A batch never ends on a page whose lowest body content is a table: the
    planner shrinks the batch so that page starts the next batch and can be
    followed by its continuation page. When the page is alone (budget or mode
    boundary), it is reported so the caller can record a warning.
    """
    batches: List[List[PagePlan]] = []
    boundary_pages: List[int] = []
    index = 0
    total = len(plans)
    while index < total:
        mode = plans[index].mode
        end = index + 1
        tokens = _PROMPT_OVERHEAD_TOKENS + plans[index].tokens
        while (
            end < total
            and plans[end].mode == mode
            and plans[end].page_no == plans[end - 1].page_no + 1
            and end - index < max_pages
            and tokens + plans[end].tokens <= max_input_tokens
        ):
            tokens += plans[end].tokens
            end += 1

        while end > index and plans[end - 1].ends_with_table:
            if end - index > 1:
                end -= 1
                tokens -= plans[end].tokens
                continue
            boundary_pages.append(plans[end - 1].page_no)
            break

        batches.append(list(plans[index:end]))
        index = end
    return batches, boundary_pages