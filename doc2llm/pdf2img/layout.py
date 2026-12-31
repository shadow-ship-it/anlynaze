from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from statistics import median
from typing import List, Optional, Tuple

import pymupdf

from doc2llm.logger import get_logger

log = get_logger()

BBox = Tuple[float, float, float, float]

LAYOUT_VERSION = "layout-v5"

MIN_TEXT_CHARS = 50
MIN_IMAGE_AREA_RATIO = 0.01
MAX_IMAGE_AREA_RATIO = 0.85
MIN_IMAGE_SIDE_PT = 20.0
MAX_IMAGE_ASPECT = 10.0
TABLE_IMAGE_MIN_AREA_RATIO = 0.0002
TABLE_IMAGE_MIN_SIDE_PT = 6.0
TABLE_IMAGE_MAX_AREA_RATIO = 0.6
TABLE_IMAGE_MAX_ASPECT = 25.0
HEADER_FOOTER_RATIO = 0.08
PAGE_NUMBER_ZONE_RATIO = 0.90
FULL_PAGE_IMAGE_RATIO = 0.70
WHITE_TEXT_MIN_CHANNEL = 230
DARK_BACKGROUND_LUMA = 0.72
VECTOR_TEXT_RATIO_LIMIT = 0.35
# 位图区域被文字层覆盖的比例上限：超过则视为文字/表格截图，不再作为图片候选。
IMAGE_TEXT_COVER_LIMIT = 0.35
VECTOR_SPARSE_TEXT_LIMIT = 0.15
VECTOR_CLUSTER_TOLERANCE = 20.0
VECTOR_LABEL_MARGIN_PT = 20.0
MAX_VECTOR_CANDIDATES = 20
_CANDIDATE_SPLIT_SIZE_PT = 1.0
_CANDIDATE_SPLIT_LEAD_CHARS = 120
_PAGE_NUMBER_MAX_CHARS = 24
_PAGE_NUMBER_PATTERNS = tuple(
    re.compile(pattern, re.IGNORECASE)
    for pattern in (
        r"\d{1,4}",
        r"[（(]\d{1,4}[)）]",
        r"[-–—·•~]+\d{1,4}[-–—·•~]+",
        r"\d{1,4}/\d{1,4}",
        r"第\d{1,4}页(?:[，,]?共\d{1,4}页)?",
        r"\d{1,4}页",
        r"page\d{1,4}(?:of\d{1,4})?",
        r"[ivxlcdm]{1,8}",
    )
)


@dataclass
class SpanInfo:
    text: str
    bbox: BBox
    size: float
    font: str
    flags: int
    color: int
    line_no: int = 0

    @property
    def bold(self) -> bool:
        return bool(self.flags & 16)

    @property
    def italic(self) -> bool:
        return bool(self.flags & 2)


@dataclass
class TextCandidate:
    block_id: str
    bbox: BBox
    text: str
    font_size: float
    bold: bool
    font: str
    spans: List[SpanInfo] = field(default_factory=list)


@dataclass
class _LineInfo:
    text: str
    bbox: BBox
    spans: List[SpanInfo]


@dataclass
class ImageCandidate:
    image_id: str
    bbox: BBox
    xref: int
    pixel_width: int = 0
    pixel_height: int = 0
    kind: str = "bitmap"
    in_table: bool = False


@dataclass
class PageLayout:
    page: int
    width_pt: float
    height_pt: float
    rotation: int
    char_count: int
    text_candidates: List[TextCandidate]
    image_candidates: List[ImageCandidate]
    full_page_image: bool = False
    line_boxes: List[BBox] = field(default_factory=list)

    @property
    def has_text_layer(self) -> bool:
        return self.char_count >= MIN_TEXT_CHARS

    def summary(self) -> dict:
        return {
            "page": self.page,
            "width_pt": round(self.width_pt, 1),
            "height_pt": round(self.height_pt, 1),
            "rotation": self.rotation,
            "char_count": self.char_count,
            "text_candidates": len(self.text_candidates),
            "image_candidates": len(self.image_candidates),
            "full_page_image": self.full_page_image,
        }


def _display_bbox(page: pymupdf.Page, bbox) -> BBox:
    rect = pymupdf.Rect(bbox)
    if page.rotation:
        rect = rect * page.rotation_matrix
    return (round(rect.x0, 2), round(rect.y0, 2), round(rect.x1, 2), round(rect.y1, 2))


def is_page_number_text(text: str) -> bool:
    """Return True when the whole text is just a page number."""
    compact = "".join((text or "").split())
    if not compact or len(compact) > _PAGE_NUMBER_MAX_CHARS:
        return False
    return any(
        pattern.fullmatch(compact) for pattern in _PAGE_NUMBER_PATTERNS
    )


def is_footer_page_number(text: str, bbox, page_height: float) -> bool:
    """Return True for short footer-only text such as ``12`` or ``第 3 页``."""
    try:
        rect = pymupdf.Rect(bbox)
    except Exception:
        return False
    if rect.y0 < page_height * PAGE_NUMBER_ZONE_RATIO:
        return False
    return is_page_number_text(text)


def region_reject_reason(
    bbox, page_width: float, page_height: float
) -> Optional[str]:
    """Return why a figure-like region should be treated as decoration."""
    try:
        rect = pymupdf.Rect(bbox)
    except Exception:
        return "invalid_bbox"
    if rect.is_empty or rect.width <= 0 or rect.height <= 0:
        return "empty"
    page_area = page_width * page_height
    if page_area <= 0:
        return "empty_page"
    area_ratio = abs(rect) / page_area
    if area_ratio < MIN_IMAGE_AREA_RATIO:
        return "too_small"
    if area_ratio > MAX_IMAGE_AREA_RATIO:
        return "too_large"
    if rect.width < MIN_IMAGE_SIDE_PT or rect.height < MIN_IMAGE_SIDE_PT:
        return "too_thin"
    if rect.width / rect.height > MAX_IMAGE_ASPECT:
        return "wide_decorative"
    if rect.height / rect.width > MAX_IMAGE_ASPECT:
        return "tall_decorative"
    if rect.y1 <= page_height * HEADER_FOOTER_RATIO:
        return "header"
    if rect.y0 >= page_height * (1.0 - HEADER_FOOTER_RATIO):
        return "footer"
    return None


def _table_image_reject_reason(
    bbox, page_width: float, page_height: float
) -> Optional[str]:
    """Relaxed figure filter for small images embedded inside table cells."""
    try:
        rect = pymupdf.Rect(bbox)
    except Exception:
        return "invalid_bbox"
    if rect.is_empty or rect.width <= 0 or rect.height <= 0:
        return "empty"
    page_area = page_width * page_height
    if page_area <= 0:
        return "empty_page"
    area_ratio = abs(rect) / page_area
    if area_ratio < TABLE_IMAGE_MIN_AREA_RATIO:
        return "too_small"
    if area_ratio > TABLE_IMAGE_MAX_AREA_RATIO:
        return "too_large"
    if rect.width < TABLE_IMAGE_MIN_SIDE_PT or rect.height < TABLE_IMAGE_MIN_SIDE_PT:
        return "too_thin"
    if rect.width / rect.height > TABLE_IMAGE_MAX_ASPECT:
        return "wide_decorative"
    if rect.height / rect.width > TABLE_IMAGE_MAX_ASPECT:
        return "tall_decorative"
    return None


def _table_regions(page: pymupdf.Page) -> List[pymupdf.Rect]:
    """Return display-coordinate table regions when table detection works."""
    try:
        finder = page.find_tables()
    except Exception:
        return []
    regions: List[pymupdf.Rect] = []
    for table in getattr(finder, "tables", None) or []:
        bbox = getattr(table, "bbox", None)
        if not bbox:
            continue
        try:
            regions.append(pymupdf.Rect(_display_bbox(page, bbox)))
        except Exception:
            continue
    return regions


def _center_in_regions(display, regions: List[pymupdf.Rect]) -> bool:
    if not regions:
        return False
    rect = pymupdf.Rect(display)
    center_x = (rect.x0 + rect.x1) / 2
    center_y = (rect.y0 + rect.y1) / 2
    return any(
        region.x0 <= center_x <= region.x1 and region.y0 <= center_y <= region.y1
        for region in regions
    )


def _intersection_over(rect: pymupdf.Rect, other: pymupdf.Rect) -> float:
    area = abs(rect)
    if area <= 0:
        return 0.0
    return abs(rect & other) / area


def _is_near_white(color: int) -> bool:
    return min(
        (color >> 16) & 0xFF, (color >> 8) & 0xFF, color & 0xFF
    ) >= WHITE_TEXT_MIN_CHANNEL


def _page_drawings(page: pymupdf.Page) -> list:
    """Return vector drawings once so callers can share the extraction."""
    try:
        return page.get_drawings()
    except Exception:
        return []


def _page_images(page: pymupdf.Page) -> List[Tuple[list, list]]:
    """Return each image and its page rectangles once per page."""
    entries: List[Tuple[list, list]] = []
    try:
        images = page.get_images(full=True)
    except Exception:
        return entries
    for image in images:
        try:
            rects = page.get_image_rects(int(image[0]))
        except Exception:
            continue
        entries.append((image, rects))
    return entries


def _background_regions(
    page: pymupdf.Page,
    drawings: Optional[list] = None,
    image_entries: Optional[List[Tuple[list, list]]] = None,
) -> List[pymupdf.Rect]:
    """Display-coordinate regions (images, dark fills) that justify white text."""
    regions: List[pymupdf.Rect] = []
    if image_entries is None:
        image_entries = _page_images(page)
    for _image, rects in image_entries:
        for rect in rects:
            regions.append(pymupdf.Rect(_display_bbox(page, rect)))
    if drawings is None:
        drawings = _page_drawings(page)
    for drawing in drawings:
        fill = drawing.get("fill")
        if fill is None:
            continue
        try:
            red, green, blue = (float(channel) for channel in fill[:3])
        except (TypeError, ValueError):
            continue
        if 0.299 * red + 0.587 * green + 0.114 * blue > DARK_BACKGROUND_LUMA:
            continue
        rect = drawing.get("rect")
        if not rect:
            continue
        regions.append(pymupdf.Rect(_display_bbox(page, rect)))
    return regions


def _paint_invisible_white_text_black(
    page: pymupdf.Page,
    candidates: List[TextCandidate],
    drawings: Optional[list] = None,
    image_entries: Optional[List[Tuple[list, list]]] = None,
) -> None:
    """Turn white glyphs black when nothing was drawn behind them.

    White text over white paper stays invisible in Word; only keep the colour
    when an image or dark fill actually sits under the glyphs.
    """
    white_spans = [
        span
        for candidate in candidates
        for span in candidate.spans
        if _is_near_white(span.color)
    ]
    if not white_spans:
        return
    regions = _background_regions(page, drawings, image_entries)
    for span in white_spans:
        if not _center_in_regions(span.bbox, regions):
            span.color = 0


def _text_coverage(rect: pymupdf.Rect, text_rects: List[pymupdf.Rect]) -> float:
    area = abs(rect)
    if area <= 0:
        return 0.0
    covered = 0.0
    for text_rect in text_rects:
        covered += abs(rect & text_rect)
    return min(1.0, covered / area)


def _prepare_drawings(drawings) -> List[tuple]:
    prepared = []
    for drawing in drawings:
        raw_rect = drawing.get("rect") or (0, 0, 0, 0)
        rect = pymupdf.Rect(raw_rect)
        has_fill = drawing.get("fill") is not None
        curves = lines = 0
        for item in drawing.get("items", []):
            command = item[0] if item else ""
            if command in ("c", "v", "y"):
                curves += 1
            elif command in ("l", "re"):
                lines += 1
        prepared.append((rect, has_fill, curves, lines))
    return prepared


def _drawing_stats(prepared_drawings, cluster: pymupdf.Rect) -> Tuple[int, int, int]:
    fills = curves = lines = 0
    for rect, has_fill, curve_count, line_count in prepared_drawings:
        if rect.is_empty or not rect.intersects(cluster):
            continue
        if has_fill:
            fills += 1
        curves += curve_count
        lines += line_count
    return fills, curves, lines


def _include_vector_labels(
    cluster: pymupdf.Rect, text_rects: List[pymupdf.Rect]
) -> pymupdf.Rect:
    merged = pymupdf.Rect(cluster)
    window = pymupdf.Rect(
        merged.x0 - VECTOR_LABEL_MARGIN_PT,
        merged.y0 - VECTOR_LABEL_MARGIN_PT,
        merged.x1 + VECTOR_LABEL_MARGIN_PT,
        merged.y1 + VECTOR_LABEL_MARGIN_PT,
    )
    max_label_width = max(merged.width * 1.1, 80.0)
    for rect in text_rects:
        if rect.is_empty or not rect.intersects(window):
            continue
        if rect.width > max_label_width:
            continue
        merged |= rect
    return merged


def _vector_candidates(
    page: pymupdf.Page,
    page_no: int,
    start_index: int,
    bitmap_candidates: List[ImageCandidate],
    text_candidates: List[TextCandidate],
    drawings: Optional[list] = None,
) -> List[ImageCandidate]:
    if drawings is None:
        drawings = _page_drawings(page)
    if not drawings:
        return []
    try:
        clusters = page.cluster_drawings(
            drawings=drawings,
            x_tolerance=VECTOR_CLUSTER_TOLERANCE,
            y_tolerance=VECTOR_CLUSTER_TOLERANCE,
        )
    except Exception:
        return []

    candidates: List[ImageCandidate] = []
    prepared_drawings = _prepare_drawings(drawings)
    bitmap_rects = [pymupdf.Rect(item.bbox) for item in bitmap_candidates]
    text_rects = [pymupdf.Rect(candidate.bbox) for candidate in text_candidates]
    for raw_cluster in sorted(clusters, key=lambda rect: (rect.y0, rect.x0)):
        if len(candidates) >= MAX_VECTOR_CANDIDATES:
            break
        display = _display_bbox(page, raw_cluster)
        if region_reject_reason(display, page.rect.width, page.rect.height):
            continue
        display_rect = pymupdf.Rect(display)
        if any(
            _intersection_over(display_rect, item) > 0.5
            for item in bitmap_rects
        ):
            continue

        text_ratio = _text_coverage(display_rect, text_rects)
        if text_ratio >= VECTOR_TEXT_RATIO_LIMIT:
            continue
        fills, curves, lines = _drawing_stats(prepared_drawings, raw_cluster)
        if fills == 0 and curves == 0:
            if lines < 2 or text_ratio >= VECTOR_SPARSE_TEXT_LIMIT:
                continue

        candidate_rect = _include_vector_labels(display_rect, text_rects)
        start_index += 1
        candidates.append(
            ImageCandidate(
                image_id=f"img-p{page_no}-{start_index}",
                bbox=(
                    round(candidate_rect.x0, 2),
                    round(candidate_rect.y0, 2),
                    round(candidate_rect.x1, 2),
                    round(candidate_rect.y1, 2),
                ),
                xref=0,
                kind="vector",
            )
        )
    return candidates


def _dominant_font(spans: List[SpanInfo]) -> str:
    if not spans:
        return ""
    counts = Counter(span.font for span in spans if span.font)
    return counts.most_common(1)[0][0] if counts else ""


def _is_bold(spans: List[SpanInfo]) -> bool:
    weighted = sum(len(span.text) for span in spans)
    if weighted <= 0:
        return False
    bold_weight = sum(len(span.text) for span in spans if span.bold)
    return bold_weight / weighted >= 0.5


def _median_size(spans: List[SpanInfo]) -> float:
    sizes = [span.size for span in spans if span.size > 0]
    return round(float(median(sizes)), 2) if sizes else 0.0


def _line_size(line: _LineInfo) -> float:
    return _median_size(line.spans)


def _line_bold(line: _LineInfo) -> bool:
    return _is_bold(line.spans)


def _union_bbox(boxes: List[BBox]) -> BBox:
    if not boxes:
        return (0.0, 0.0, 0.0, 0.0)
    return (
        round(min(box[0] for box in boxes), 2),
        round(min(box[1] for box in boxes), 2),
        round(max(box[2] for box in boxes), 2),
        round(max(box[3] for box in boxes), 2),
    )


def _split_candidate_lines(lines: List[_LineInfo]) -> List[List[_LineInfo]]:
    """Split a leading heading line from the body sharing one PDF text block."""
    if len(lines) < 2:
        return [lines]

    lead_size = _line_size(lines[0])
    if lead_size <= 0:
        return [lines]
    lead_bold = _line_bold(lines[0])
    lead_end = 1
    for line in lines[1:]:
        size = _line_size(line)
        if (
            size <= 0
            or abs(size - lead_size) > _CANDIDATE_SPLIT_SIZE_PT
            or _line_bold(line) != lead_bold
        ):
            break
        lead_end += 1

    if lead_end >= len(lines):
        return [lines]
    rest_sizes = [_line_size(line) for line in lines[lead_end:]]
    rest_sizes = [size for size in rest_sizes if size > 0]
    if not rest_sizes:
        return [lines]
    rest_size = float(median(rest_sizes))
    if lead_size - rest_size < _CANDIDATE_SPLIT_SIZE_PT:
        return [lines]
    lead_chars = sum(len(line.text) for line in lines[:lead_end])
    if lead_chars > _CANDIDATE_SPLIT_LEAD_CHARS:
        return [lines]
    return [lines[:lead_end], lines[lead_end:]]


def _candidate_from_lines(
    page_no: int, index: int, lines: List[_LineInfo]
) -> TextCandidate:
    spans = [span for line in lines for span in line.spans]
    return TextCandidate(
        block_id=f"p{page_no}-{index}",
        bbox=_union_bbox([line.bbox for line in lines]),
        text="\n".join(line.text for line in lines).strip(),
        font_size=_median_size(spans),
        bold=_is_bold(spans),
        font=_dominant_font(spans),
        spans=spans,
    )


def extract_layout(
    doc: pymupdf.Document,
    page_no: int,
    *,
    table_regions: Optional[List[pymupdf.Rect]] = None,
) -> PageLayout:
    page = doc[page_no - 1]
    page_dict = page.get_text("dict")

    text_candidates: List[TextCandidate] = []
    line_boxes: List[BBox] = []
    char_count = 0
    candidate_index = 0

    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        lines: List[_LineInfo] = []
        for line_no, line in enumerate(block.get("lines", [])):
            parts: List[str] = []
            line_spans: List[SpanInfo] = []
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text:
                    continue
                parts.append(text)
                char_count += sum(1 for char in text if not char.isspace())
                line_spans.append(
                    SpanInfo(
                        text=text,
                        bbox=_display_bbox(page, span.get("bbox", (0, 0, 0, 0))),
                        size=float(span.get("size", 0.0)),
                        font=str(span.get("font", "")),
                        flags=int(span.get("flags", 0)),
                        color=int(span.get("color", 0)),
                        line_no=line_no,
                    )
                )
            if not parts:
                continue
            line_bbox = _display_bbox(page, line.get("bbox", (0, 0, 0, 0)))
            line_boxes.append(line_bbox)
            lines.append(
                _LineInfo(
                    text="".join(parts),
                    bbox=line_bbox,
                    spans=line_spans,
                )
            )
        for group in _split_candidate_lines(lines):
            if not any(line.text.strip() for line in group):
                continue
            candidate_index += 1
            text_candidates.append(
                _candidate_from_lines(page_no, candidate_index, group)
            )

    page_number_chars = 0
    kept_candidates: List[TextCandidate] = []
    for candidate in text_candidates:
        if is_footer_page_number(
            candidate.text, candidate.bbox, float(page.rect.height)
        ):
            page_number_chars += sum(
                1 for char in candidate.text if not char.isspace()
            )
            continue
        kept_candidates.append(candidate)
    text_candidates = kept_candidates
    char_count = max(0, char_count - page_number_chars)

    # Extract vector drawings and image rects once and share them between stages.
    drawings = _page_drawings(page)
    image_entries = _page_images(page)
    _paint_invisible_white_text_black(
        page, text_candidates, drawings, image_entries
    )

    image_candidates: List[ImageCandidate] = []
    seen = set()
    image_index = 0
    full_page_image = False
    if table_regions is not None:
        table_regions = list(table_regions)
    # 文字层覆盖率高的区域（纯文字截图、带线框的表格截图）不作为图片候选，
    # 其内容由文字候选块以 paragraph / table 输出。
    text_rects = [pymupdf.Rect(candidate.bbox) for candidate in text_candidates]
    page_width = page.rect.width
    page_height = page.rect.height
    page_area = page_width * page_height
    for image, rects in image_entries:
        xref = int(image[0])
        for rect in rects:
            display = _display_bbox(page, rect)
            display_rect = pymupdf.Rect(display)
            if page_area > 0 and abs(display_rect) / page_area >= FULL_PAGE_IMAGE_RATIO:
                full_page_image = True
                continue
            if _text_coverage(display_rect, text_rects) >= IMAGE_TEXT_COVER_LIMIT:
                log.debug(
                    "图片区域文字覆盖率过高（第 {} 页 xref {}），按文字/表格处理",
                    page_no,
                    xref,
                )
                continue
            in_table = False
            reason = region_reject_reason(
                display, page_width, page_height
            )
            if reason:
                if table_regions is None:
                    table_regions = _table_regions(page)
                in_table = _center_in_regions(display, table_regions)
                if not in_table:
                    continue
                if _table_image_reject_reason(
                    display, page_width, page_height
                ):
                    continue
            dedupe_key = (xref, display)
            if dedupe_key in seen:
                continue
            seen.add(dedupe_key)
            image_index += 1
            image_candidates.append(
                ImageCandidate(
                    image_id=f"img-p{page_no}-{image_index}",
                    bbox=display,
                    xref=xref,
                    pixel_width=int(image[2]),
                    pixel_height=int(image[3]),
                    in_table=in_table,
                )
            )

    image_candidates.extend(
        _vector_candidates(
            page,
            page_no,
            image_index,
            image_candidates,
            text_candidates,
            drawings,
        )
    )

    return PageLayout(
        page=page_no,
        width_pt=round(float(page.rect.width), 2),
        height_pt=round(float(page.rect.height), 2),
        rotation=int(page.rotation),
        char_count=char_count,
        text_candidates=text_candidates,
        image_candidates=image_candidates,
        full_page_image=full_page_image,
        line_boxes=line_boxes,
    )


def decide_page_mode(requested: str, layout: PageLayout) -> str:
    """Resolve ``auto`` to hybrid (text layer) or vision (scanned page)."""
    if layout.full_page_image and requested in ("auto", "hybrid"):
        return "vision"
    if requested != "auto":
        return requested
    return "hybrid" if layout.has_text_layer else "vision"