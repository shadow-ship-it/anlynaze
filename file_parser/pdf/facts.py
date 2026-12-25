from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from statistics import median
import unicodedata
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf

from doc2llm.pdf2img.code_tables import _boundaries, _build_html, _span
from doc2llm.pdf2img.layout import (
    LAYOUT_VERSION,
    ImageCandidate,
    PageLayout,
    _center_in_regions,
    _display_bbox,
    extract_layout,
)

FACTS_VERSION = "pdf-facts-v1"
BBox = Tuple[float, float, float, float]

# 与 doc2llm.pdf2img.code_tables 保持同一套代码表格门槛。
TABLE_MIN_WIDTH_PT = 40.0
TABLE_MIN_HEIGHT_PT = 20.0
TABLE_MIN_AREA_RATIO = 0.008
NESTED_MARGIN_PT = 2.0
CROSS_PAGE_BOTTOM_RATIO = 0.88
CROSS_PAGE_TOP_RATIO = 0.12
CROSS_PAGE_OVERLAP_RATIO = 0.6
HEADER_FOOTER_RATIO = 0.08
MIN_COLUMN_GAP_RATIO = 0.04
SUSPECT_TABLE_MIN_ROWS = 3
SUSPECT_TABLE_GAP_PT = 12.0
SUSPECT_TABLE_ALIGN_PT = 6.0
# text 策略表若把正文按 x 间隙切成网格，列边界会落在文本 span 内部。
TEXT_TABLE_MIN_TEXT_ROWS = 3
TEXT_TABLE_MIN_SLICED_ROWS = 3
TEXT_TABLE_MAX_SLICED_RATIO = 0.25
SLICE_EPSILON_PT = 0.5
UNDERLINE_MAX_THICKNESS_PT = 2.5
MATH_FONT_MARKERS = ("math", "symbol", "mt extra", "stix")
MATH_SYMBOLS = set(
    "∑∏∫∬∮√∞≈≠≤≥±×÷∈∉⊂⊃⊄⊆⊇∪∩∧∨¬∀∃∅∂∇∆∘⋅→←↔⇒⇔∝∠⊥∥°′″"
    "αβγδεζηθικλμνξοπρστυφχψωΓΔΘΛΞΠΣΦΨΩ"
)


@dataclass
class LineFact:
    text: str
    bbox: BBox
    font_size: float
    bold: bool
    runs: List[BBox] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "text": self.text,
            "bbox": list(self.bbox),
            "font_size": self.font_size,
            "bold": self.bold,
            "runs": [list(item) for item in self.runs],
        }


@dataclass
class TextQuality:
    replacement_ratio: float = 0.0
    control_ratio: float = 0.0
    invisible_ratio: float = 0.0
    vertical_ratio: float = 0.0
    total_chars: int = 0
    hidden_chars: int = 0
    white_spans: int = 0
    texttrace_available: bool = False

    def to_dict(self) -> Dict[str, Any]:
        return {
            "replacement_ratio": self.replacement_ratio,
            "control_ratio": self.control_ratio,
            "invisible_ratio": self.invisible_ratio,
            "vertical_ratio": self.vertical_ratio,
            "total_chars": self.total_chars,
            "hidden_chars": self.hidden_chars,
            "white_spans": self.white_spans,
            "texttrace_available": self.texttrace_available,
        }


@dataclass
class TableFact:
    page: int
    table_id: str
    bbox: BBox
    strategy: str
    ruled: bool
    html: str = ""
    header_rows: int = 0
    row_count: int = 0
    col_count: int = 0
    text_rows: int = 0
    has_text: bool = True
    header_ambiguous: bool = False
    cell_images: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "page": self.page,
            "table_id": self.table_id,
            "bbox": list(self.bbox),
            "strategy": self.strategy,
            "ruled": self.ruled,
            "html": self.html,
            "header_rows": self.header_rows,
            "row_count": self.row_count,
            "col_count": self.col_count,
            "text_rows": self.text_rows,
            "has_text": self.has_text,
            "header_ambiguous": self.header_ambiguous,
            "cell_images": self.cell_images,
        }


@dataclass
class DrawStats:
    drawings_total: int = 0
    drawings_in_tables: int = 0
    vector_text_crossings: int = 0
    underline_line_count: int = 0
    math_font_ratio: float = 0.0
    math_symbol_ratio: float = 0.0
    math_font_chars: int = 0
    math_symbol_chars: int = 0
    text_chars: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "drawings_total": self.drawings_total,
            "drawings_in_tables": self.drawings_in_tables,
            "vector_text_crossings": self.vector_text_crossings,
            "underline_line_count": self.underline_line_count,
            "math_font_ratio": self.math_font_ratio,
            "math_symbol_ratio": self.math_symbol_ratio,
            "math_font_chars": self.math_font_chars,
            "math_symbol_chars": self.math_symbol_chars,
            "text_chars": self.text_chars,
        }


@dataclass
class PageObjects:
    form_fields: bool = False
    optional_content: bool = False
    annotations: int = 0
    unsupported_annotations: int = 0
    embedded_files: int = 0
    hidden_chars: int = 0
    white_spans: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "form_fields": self.form_fields,
            "optional_content": self.optional_content,
            "annotations": self.annotations,
            "unsupported_annotations": self.unsupported_annotations,
            "embedded_files": self.embedded_files,
            "hidden_chars": self.hidden_chars,
            "white_spans": self.white_spans,
        }


@dataclass
class PageFacts:
    page: int
    width_pt: float
    height_pt: float
    rotation: int
    char_count: int
    has_text_layer: bool
    full_page_image: bool
    layout: PageLayout
    lines: List[LineFact] = field(default_factory=list)
    text_quality: TextQuality = field(default_factory=TextQuality)
    tables: List[TableFact] = field(default_factory=list)
    borderless_table_ids: List[str] = field(default_factory=list)
    nested_table_ids: List[str] = field(default_factory=list)
    cross_page_table_ids: List[str] = field(default_factory=list)
    suspect_undetected_table: bool = False
    suspect_evidence: Dict[str, Any] = field(default_factory=dict)
    columns: int = 1
    column_gap: Optional[Tuple[float, float]] = None
    draw_stats: DrawStats = field(default_factory=DrawStats)
    page_objects: PageObjects = field(default_factory=PageObjects)
    toc_hint: bool = False

    @property
    def line_boxes(self) -> List[BBox]:
        return [line.bbox for line in self.lines]

    @property
    def ruled_tables(self) -> List[TableFact]:
        return [item for item in self.tables if item.strategy == "lines"]

    @property
    def image_candidates(self) -> List[ImageCandidate]:
        return list(self.layout.image_candidates)

    @property
    def cover_large_centered_lines(self) -> int:
        count = 0
        for line in self.lines:
            text = line.text.strip()
            if not text or line.font_size < 18.0:
                continue
            width = line.bbox[2] - line.bbox[0]
            if width >= self.width_pt * 0.8:
                continue
            center = (line.bbox[0] + line.bbox[2]) / 2
            if abs(center - self.width_pt / 2) <= self.width_pt * 0.08:
                count += 1
        return count

    def to_dict(self) -> Dict[str, Any]:
        return {
            "page": self.page,
            "width_pt": self.width_pt,
            "height_pt": self.height_pt,
            "rotation": self.rotation,
            "char_count": self.char_count,
            "has_text_layer": self.has_text_layer,
            "full_page_image": self.full_page_image,
            "text_quality": self.text_quality.to_dict(),
            "columns": self.columns,
            "column_gap": list(self.column_gap) if self.column_gap else None,
            "toc_hint": self.toc_hint,
            "tables": [item.to_dict() for item in self.tables],
            "borderless_table_ids": list(self.borderless_table_ids),
            "nested_table_ids": list(self.nested_table_ids),
            "cross_page_table_ids": list(self.cross_page_table_ids),
            "suspect_undetected_table": self.suspect_undetected_table,
            "suspect_evidence": dict(self.suspect_evidence),
            "draw_stats": self.draw_stats.to_dict(),
            "page_objects": self.page_objects.to_dict(),
            "images": [
                {
                    "image_id": item.image_id,
                    "bbox": list(item.bbox),
                    "xref": item.xref,
                    "kind": item.kind,
                    "in_table": item.in_table,
                }
                for item in self.layout.image_candidates
            ],
            "lines": [line.to_dict() for line in self.lines],
        }


@dataclass
class DocumentFacts:
    source: str
    page_count: int
    pages: List[PageFacts] = field(default_factory=list)
    toc_pages: List[int] = field(default_factory=list)
    nested_pairs: List[Dict[str, Any]] = field(default_factory=list)
    cross_page_pairs: List[Dict[str, Any]] = field(default_factory=list)
    facts_version: str = FACTS_VERSION
    layout_version: str = LAYOUT_VERSION

    def page(self, page_no: int) -> PageFacts:
        for item in self.pages:
            if item.page == page_no:
                return item
        raise KeyError(page_no)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "facts_version": self.facts_version,
            "layout_version": self.layout_version,
            "source": self.source,
            "page_count": self.page_count,
            "toc_pages": list(self.toc_pages),
            "nested_pairs": [dict(item) for item in self.nested_pairs],
            "cross_page_pairs": [dict(item) for item in self.cross_page_pairs],
            "pages": [item.to_dict() for item in self.pages],
        }


def _bbox_contains(
    outer: Sequence[float], inner: Sequence[float], margin: float = NESTED_MARGIN_PT
) -> bool:
    return (
        outer[0] - margin <= inner[0]
        and outer[1] - margin <= inner[1]
        and outer[2] + margin >= inner[2]
        and outer[3] + margin >= inner[3]
    )


def _rectangle_overlap_ratio(
    rect: Sequence[float], other: Sequence[float]
) -> float:
    try:
        first = pymupdf.Rect(rect)
        second = pymupdf.Rect(other)
    except Exception:
        return 0.0
    area = abs(first)
    if area <= 0:
        return 0.0
    return abs(first & second) / area


def _line_facts(page: pymupdf.Page) -> List[LineFact]:
    try:
        page_dict = page.get_text("dict")
    except Exception:
        return []
    result: List[LineFact] = []
    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            spans = [
                span
                for span in line.get("spans", [])
                if str(span.get("text") or "")
            ]
            if not spans:
                continue
            text = "".join(str(span.get("text") or "") for span in spans)
            if not text.strip():
                continue
            sizes = [
                float(span.get("size") or 0.0)
                for span in spans
                if float(span.get("size") or 0.0) > 0
            ]
            weight = sum(len(str(span.get("text") or "")) for span in spans)
            bold_weight = sum(
                len(str(span.get("text") or ""))
                for span in spans
                if int(span.get("flags") or 0) & 16
            )
            result.append(
                LineFact(
                    text=text,
                    bbox=_display_bbox(page, line.get("bbox", (0, 0, 0, 0))),
                    font_size=round(float(median(sizes)), 2) if sizes else 0.0,
                    bold=bool(weight > 0 and bold_weight / weight >= 0.5),
                    runs=[
                        _display_bbox(page, span.get("bbox", (0, 0, 0, 0)))
                        for span in spans
                    ],
                )
            )
    return result


def _text_quality(page: pymupdf.Page) -> TextQuality:
    try:
        raw_text = page.get_text("text")
    except Exception:
        raw_text = ""
    chars = [char for char in raw_text if not char.isspace()]
    denominator = max(1, len(chars))
    replacement = sum(1 for char in raw_text if char == "\ufffd")
    control = sum(
        1
        for char in chars
        if unicodedata.category(char) in ("Cc", "Cf")
    )
    quality = TextQuality(
        replacement_ratio=round(replacement / denominator, 4),
        control_ratio=round(control / denominator, 4),
        total_chars=len(chars),
    )
    try:
        trace = page.get_texttrace()
    except Exception:
        trace = None
    if trace is None:
        return quality
    quality.texttrace_available = True
    total = 0
    invisible = 0
    vertical = 0
    hidden = 0
    white_spans = 0
    for item in trace:
        raw_chars = item.get("chars") or ()
        count = len(raw_chars)
        if count <= 0:
            continue
        total += count
        if int(item.get("type") or 0) == 3:
            invisible += count
        if int(item.get("wmode") or 0) == 1:
            vertical += count
        try:
            opacity = float(item.get("opacity", 1.0))
        except (TypeError, ValueError):
            opacity = 1.0
        if opacity <= 0.0:
            hidden += count
        color = item.get("color")
        if isinstance(color, (tuple, list)) and len(color) >= 3:
            try:
                if all(float(channel) >= 230 / 255 for channel in color[:3]):
                    white_spans += 1
            except (TypeError, ValueError):
                pass
    if total > 0:
        quality.invisible_ratio = round(invisible / total, 4)
        quality.vertical_ratio = round(vertical / total, 4)
    quality.hidden_chars = hidden
    quality.white_spans = white_spans
    return quality


def _configured_font_ratio_and_symbols(
    layout: PageLayout,
) -> Tuple[float, float, int, int, int]:
    total_chars = 0
    math_font_chars = 0
    math_symbol_chars = 0
    for candidate in layout.text_candidates:
        for span in candidate.spans:
            compact = "".join((span.text or "").split())
            count = len(compact)
            if count <= 0:
                continue
            total_chars += count
            font = (span.font or "").lower()
            if any(marker in font for marker in MATH_FONT_MARKERS):
                math_font_chars += count
            math_symbol_chars += sum(1 for char in compact if char in MATH_SYMBOLS)
    if total_chars <= 0:
        return 0.0, 0.0, 0, 0, 0
    return (
        round(math_font_chars / total_chars, 4),
        round(math_symbol_chars / total_chars, 4),
        math_font_chars,
        math_symbol_chars,
        total_chars,
    )


def _drawing_flags(drawing: Dict[str, Any]) -> Tuple[bool, bool, int]:
    """Return (is_horizontal_only, has_curve_or_non_axis_line, line_count)."""
    has_curve = False
    horizontal_only = True
    line_count = 0
    for item in drawing.get("items") or []:
        if not item:
            continue
        command = item[0]
        if command in ("c", "v", "y"):
            has_curve = True
            horizontal_only = False
        elif command == "l" and len(item) >= 3:
            first, second = item[1], item[2]
            dx = abs(float(second.x) - float(first.x))
            dy = abs(float(second.y) - float(first.y))
            line_count += 1
            if dy > 0.5:
                horizontal_only = False
                if dx > 0.5:
                    has_curve = True
        elif command == "re":
            horizontal_only = False
        elif command == "qu":
            horizontal_only = False
            has_curve = True
    rect = drawing.get("rect")
    if rect is None:
        horizontal_only = False
    else:
        try:
            height = abs(float(rect[3]) - float(rect[1]))
            if height > UNDERLINE_MAX_THICKNESS_PT:
                horizontal_only = False
        except (TypeError, ValueError, IndexError):
            horizontal_only = False
    return horizontal_only and line_count >= 1, has_curve, line_count


def _draw_stats(
    page: pymupdf.Page,
    layout: PageLayout,
    lines: List[LineFact],
    table_regions: List[pymupdf.Rect],
) -> DrawStats:
    try:
        drawings = page.get_drawings()
    except Exception:
        drawings = []
    stats = DrawStats(drawings_total=len(drawings))
    (
        stats.math_font_ratio,
        stats.math_symbol_ratio,
        stats.math_font_chars,
        stats.math_symbol_chars,
        stats.text_chars,
    ) = _configured_font_ratio_and_symbols(layout)
    line_rects = [pymupdf.Rect(line.bbox) for line in lines]
    underlined_lines: set = set()
    for drawing in drawings:
        raw_rect = drawing.get("rect")
        if not raw_rect:
            continue
        rect = pymupdf.Rect(_display_bbox(page, raw_rect))
        if rect.is_empty:
            continue
        if table_regions and (
            _center_in_regions(rect, table_regions)
            or any(
                _rectangle_overlap_ratio(rect, region) >= 0.5
                for region in table_regions
            )
        ):
            stats.drawings_in_tables += 1
            continue
        horizontal_only, has_curve, _line_count = _drawing_flags(drawing)
        hit_lines = [
            index
            for index, line_rect in enumerate(line_rects)
            if rect.intersects(line_rect)
        ]
        if horizontal_only:
            for index in hit_lines:
                underlined_lines.add(index)
        if hit_lines and has_curve:
            stats.vector_text_crossings += 1
    stats.underline_line_count = len(underlined_lines)
    return stats


def _detect_columns(
    lines: List[LineFact], page_width: float, page_height: float
) -> Tuple[int, Optional[Tuple[float, float]]]:
    boxes = [
        line.bbox
        for line in lines
        if line.text.strip()
    ]
    if len(boxes) < 4:
        return 1, None
    intervals = sorted((box[0], box[2]) for box in boxes)
    merged: List[List[float]] = []
    for start, end in intervals:
        if merged and start <= merged[-1][1] + 0.5:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    min_gap = max(page_width * MIN_COLUMN_GAP_RATIO, 1.0)
    gaps: List[Tuple[float, float]] = []
    for current, following in zip(merged, merged[1:]):
        gap_width = following[0] - current[1]
        if gap_width < min_gap:
            continue
        left = sum(1 for box in boxes if box[2] <= current[1] + 0.5)
        right = sum(1 for box in boxes if box[0] >= following[0] - 0.5)
        crossing = sum(
            1
            for box in boxes
            if box[0] < following[0] - 0.5
            and box[2] > current[1] + 0.5
        )
        if left >= 2 and right >= 2 and crossing == 0:
            gaps.append((round(current[1], 2), round(following[0], 2)))
    if not gaps:
        return 1, None
    widest = max(gaps, key=lambda item: item[1] - item[0])
    return len(gaps) + 1, widest


def _cell_rects_display(page: pymupdf.Page, cell_rows) -> List[List[Optional[BBox]]]:
    result: List[List[Optional[BBox]]] = []
    for row in cell_rows:
        display_row: List[Optional[BBox]] = []
        for rect in row:
            if rect is None:
                display_row.append(None)
            else:
                try:
                    display_row.append(_display_bbox(page, rect))
                except Exception:
                    display_row.append(None)
        result.append(display_row)
    return result


def _table_fact_from_table(
    page: pymupdf.Page,
    page_no: int,
    table: Any,
    strategy: str,
    index: int,
    page_width: float,
    page_height: float,
) -> Optional[TableFact]:
    try:
        raw_rows = [list(row.cells) for row in table.rows]
        raw_text = table.extract() or []
    except Exception:
        return None
    cell_rows = _cell_rects_display(page, raw_rows)
    rects = [rect for row in cell_rows for rect in row if rect is not None]
    if not rects:
        return None
    try:
        bbox = _display_bbox(page, table.bbox)
    except Exception:
        return None
    width = bbox[2] - bbox[0]
    height = bbox[3] - bbox[1]
    page_area = max(page_width * page_height, 1.0)
    if width < TABLE_MIN_WIDTH_PT or height < TABLE_MIN_HEIGHT_PT:
        return None
    if width * height / page_area < TABLE_MIN_AREA_RATIO:
        return None

    text_rows: List[List[str]] = []
    for row_index in range(len(cell_rows)):
        raw_row = raw_text[row_index] if row_index < len(raw_text) else []
        text_rows.append(
            ["" if cell is None else str(cell) for cell in raw_row]
        )
    has_text = any(
        cell.strip() for row in text_rows for cell in row
    )
    text_row_count = sum(
        1 for row in text_rows if any(cell.strip() for cell in row)
    )
    row_count = len(cell_rows)
    col_count = max((len(row) for row in cell_rows), default=0)
    if col_count <= 0:
        try:
            col_count = int(table.col_count or 0)
        except Exception:
            col_count = 0
    html = ""
    header_rows = 1 if row_count > 1 else 0
    header_ambiguous = False
    if strategy == "lines" and has_text:
        col_bounds = _boundaries(
            [float(rect[0]) for rect in rects]
            + [float(rect[2]) for rect in rects]
        )
        row_bounds = _boundaries(
            [float(rect[1]) for rect in rects]
            + [float(rect[3]) for rect in rects]
        )
        html = _build_html(cell_rows, text_rows, col_bounds, row_bounds)
        for row in cell_rows[:2]:
            for rect in row:
                if rect is None:
                    continue
                if (
                    _span(float(rect[0]), float(rect[2]), col_bounds) > 1
                    or _span(float(rect[1]), float(rect[3]), row_bounds) > 1
                ):
                    header_ambiguous = True
                    break
            if header_ambiguous:
                break
    prefix = "t" if strategy == "lines" else "text-t"
    return TableFact(
        page=page_no,
        table_id=f"{prefix}-p{page_no}-{index}",
        bbox=bbox,
        strategy=strategy,
        ruled=strategy == "lines",
        html=html,
        header_rows=header_rows,
        row_count=row_count,
        col_count=col_count,
        text_rows=text_row_count,
        has_text=has_text,
        header_ambiguous=header_ambiguous,
    )


def _page_text_spans(page: pymupdf.Page) -> List[BBox]:
    try:
        page_dict = page.get_text("dict")
    except Exception:
        return []
    spans: List[BBox] = []
    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                if not str(span.get("text") or "").strip():
                    continue
                spans.append(
                    _display_bbox(page, span.get("bbox", (0, 0, 0, 0)))
                )
    return spans


def _text_grid_sliced_rows(
    page: pymupdf.Page, spans: Sequence[BBox], table: Any
) -> Tuple[int, int]:
    """统计 text 策略表里被列边界切断的文本行数与有文本的行数。"""
    try:
        rows = [list(row.cells) for row in table.rows]
        texts = table.extract() or []
    except Exception:
        return 0, 0
    boundaries: set = set()
    display_rows: List[List[Optional[BBox]]] = []
    for row in rows:
        display_row = [
            None if rect is None else _display_bbox(page, rect)
            for rect in row
        ]
        display_rows.append(display_row)
        for rect in display_row:
            if rect is not None:
                boundaries.add(round(rect[0], 1))
                boundaries.add(round(rect[2], 1))
    inner = sorted(boundaries)[1:-1]
    if not inner:
        return 0, 0
    text_rows = 0
    sliced = 0
    for row_index, display_row in enumerate(display_rows):
        cells = texts[row_index] if row_index < len(texts) else []
        if not any(str(cell or "").strip() for cell in cells):
            continue
        rects = [rect for rect in display_row if rect is not None]
        if not rects:
            continue
        text_rows += 1
        top = min(rect[1] for rect in rects)
        bottom = max(rect[3] for rect in rects)
        band = [
            bbox for bbox in spans if bbox[3] > top and bbox[1] < bottom
        ]
        if any(
            any(
                bbox[0] + SLICE_EPSILON_PT < edge < bbox[2] - SLICE_EPSILON_PT
                for edge in inner
            )
            for bbox in band
        ):
            sliced += 1
    return sliced, text_rows


def _is_sliced_text_grid(
    page: pymupdf.Page, spans: Sequence[BBox], table: Any
) -> bool:
    """列边界切断大量文本行时，该 text 策略表只是正文网格，不是表格。"""
    sliced, text_rows = _text_grid_sliced_rows(page, spans, table)
    if text_rows < TEXT_TABLE_MIN_TEXT_ROWS:
        return False
    if sliced < TEXT_TABLE_MIN_SLICED_ROWS:
        return False
    return sliced / text_rows >= TEXT_TABLE_MAX_SLICED_RATIO


def _extract_table_facts(
    page: pymupdf.Page, page_no: int
) -> List[TableFact]:
    page_width = float(page.rect.width)
    page_height = float(page.rect.height)
    facts: List[TableFact] = []
    spans: Optional[List[BBox]] = None
    for strategy in ("lines", "text"):
        try:
            finder = page.find_tables(strategy=strategy)
        except Exception:
            continue
        tables = list(getattr(finder, "tables", None) or [])
        for index, table in enumerate(tables, start=1):
            if strategy == "text":
                if spans is None:
                    spans = _page_text_spans(page)
                if _is_sliced_text_grid(page, spans, table):
                    continue
            fact = _table_fact_from_table(
                page,
                page_no,
                table,
                strategy,
                index,
                page_width,
                page_height,
            )
            if fact is not None:
                facts.append(fact)
    return facts


def _line_segments(line: LineFact) -> List[Tuple[float, float]]:
    if len(line.runs) < 2:
        return []
    runs = sorted(line.runs, key=lambda item: item[0])
    columns: List[List[float]] = []
    for box in runs:
        if columns and box[0] <= columns[-1][1] + 0.5:
            columns[-1][1] = max(columns[-1][1], box[2])
            columns[-1][3] = max(columns[-1][3], box[3])
        else:
            columns.append([box[0], box[2], box[1], box[3]])
    if len(columns) < 2:
        return []
    for current, following in zip(columns, columns[1:]):
        if following[0] - current[1] < SUSPECT_TABLE_GAP_PT:
            return []
    return [(item[0], item[1]) for item in columns]


def _suspect_undetected_table(
    lines: List[LineFact],
    table_regions: List[pymupdf.Rect],
    page_height: float,
) -> Tuple[bool, Dict[str, Any]]:
    ordered = sorted(lines, key=lambda item: (item.bbox[1], item.bbox[0]))
    window: List[Tuple[LineFact, List[Tuple[float, float]]]] = []
    for line in ordered:
        center_y = (line.bbox[1] + line.bbox[3]) / 2
        if center_y < page_height * HEADER_FOOTER_RATIO:
            window = []
            continue
        if center_y > page_height * (1.0 - HEADER_FOOTER_RATIO):
            window = []
            continue
        if table_regions and _center_in_regions(line.bbox, table_regions):
            window = []
            continue
        segments = _line_segments(line)
        if len(segments) < 2:
            window = []
            continue
        window.append((line, segments))
        if len(window) < SUSPECT_TABLE_MIN_ROWS:
            continue
        recent = window[-SUSPECT_TABLE_MIN_ROWS:]
        min_columns = min(len(item[1]) for item in recent)
        aligned_columns = 0
        for column_index in range(min_columns):
            starts = [item[1][column_index][0] for item in recent]
            if max(starts) - min(starts) <= SUSPECT_TABLE_ALIGN_PT:
                aligned_columns += 1
        if aligned_columns >= 2:
            return True, {
                "lines": [
                    {
                        "text": line.text[:80],
                        "bbox": list(line.bbox),
                        "columns": len(segments),
                    }
                    for line, segments in recent
                ],
                "aligned_columns": aligned_columns,
            }
    return False, {}


def _page_objects(
    page: pymupdf.Page,
    doc_is_form: bool,
    doc_ocgs: int,
    doc_embfiles: int,
    text_quality: TextQuality,
) -> PageObjects:
    widget_count = 0
    try:
        widgets = page.widgets()
        if widgets is not None:
            widget_count = sum(1 for _ in widgets)
    except Exception:
        widget_count = 0
    annotation_count = 0
    unsupported = 0
    try:
        for annot in page.annots() or []:
            annotation_count += 1
            annot_type = getattr(annot, "type", (0, ""))
            code = annot_type[0] if isinstance(annot_type, tuple) else annot_type
            if code not in (1, 20):
                unsupported += 1
    except Exception:
        pass
    return PageObjects(
        form_fields=bool(doc_is_form or widget_count > 0),
        optional_content=bool(doc_ocgs > 0),
        annotations=annotation_count,
        unsupported_annotations=unsupported,
        embedded_files=int(doc_embfiles),
        hidden_chars=text_quality.hidden_chars,
        white_spans=text_quality.white_spans,
    )


def _extract_page_facts(
    doc: pymupdf.Document,
    page_no: int,
    *,
    doc_is_form: bool,
    doc_ocgs: int,
    doc_embfiles: int,
) -> PageFacts:
    page = doc[page_no - 1]
    page_width = float(page.rect.width)
    page_height = float(page.rect.height)
    tables = _extract_table_facts(page, page_no)
    line_table_regions = [
        pymupdf.Rect(item.bbox)
        for item in tables
        if item.strategy == "lines"
    ]
    layout = extract_layout(
        doc, page_no, table_regions=line_table_regions
    )
    lines = _line_facts(page)
    text_quality = _text_quality(page)
    table_regions = [pymupdf.Rect(item.bbox) for item in tables]

    for table in tables:
        table.cell_images = sum(
            1
            for candidate in layout.image_candidates
            if _center_in_regions(candidate.bbox, [pymupdf.Rect(table.bbox)])
        )

    line_tables = [item for item in tables if item.strategy == "lines"]
    text_tables = [item for item in tables if item.strategy == "text"]
    nested_ids: List[str] = []
    for first in line_tables:
        for second in line_tables:
            if first is second:
                continue
            if _bbox_contains(first.bbox, second.bbox):
                if first.table_id not in nested_ids:
                    nested_ids.append(first.table_id)
                if second.table_id not in nested_ids:
                    nested_ids.append(second.table_id)
    borderless_ids = [
        item.table_id
        for item in text_tables
        if not any(
            _rectangle_overlap_ratio(item.bbox, ruled.bbox) >= 0.5
            for ruled in line_tables
        )
    ]
    suspect, suspect_evidence = _suspect_undetected_table(
        lines, table_regions, page_height
    )
    column_lines = [
        line
        for line in lines
        if not (table_regions and _center_in_regions(line.bbox, table_regions))
    ]
    columns, column_gap = _detect_columns(
        column_lines, page_width, page_height
    )
    draw_stats = _draw_stats(page, layout, lines, table_regions)
    page_objects = _page_objects(
        page,
        doc_is_form,
        doc_ocgs,
        doc_embfiles,
        text_quality,
    )
    return PageFacts(
        page=page_no,
        width_pt=round(page_width, 2),
        height_pt=round(page_height, 2),
        rotation=int(page.rotation),
        char_count=int(layout.char_count),
        has_text_layer=bool(layout.has_text_layer),
        full_page_image=bool(layout.full_page_image),
        layout=layout,
        lines=lines,
        text_quality=text_quality,
        tables=tables,
        borderless_table_ids=borderless_ids,
        nested_table_ids=nested_ids,
        suspect_undetected_table=suspect,
        suspect_evidence=suspect_evidence,
        columns=columns,
        column_gap=column_gap,
        draw_stats=draw_stats,
        page_objects=page_objects,
    )


def _apply_cross_page_tables(pages: List[PageFacts]) -> List[Dict[str, Any]]:
    pairs: List[Dict[str, Any]] = []
    for current, following in zip(pages, pages[1:]):
        current_tables = current.ruled_tables
        following_tables = following.ruled_tables
        if not current_tables or not following_tables:
            continue
        last = max(current_tables, key=lambda item: item.bbox[3])
        first = min(following_tables, key=lambda item: item.bbox[1])
        if last.bbox[3] < current.height_pt * CROSS_PAGE_BOTTOM_RATIO:
            continue
        if first.bbox[1] > following.height_pt * CROSS_PAGE_TOP_RATIO:
            continue
        if last.col_count < 2 or last.col_count != first.col_count:
            continue
        overlap = min(last.bbox[2], first.bbox[2]) - max(
            last.bbox[0], first.bbox[0]
        )
        width = min(
            last.bbox[2] - last.bbox[0], first.bbox[2] - first.bbox[0]
        )
        if width <= 0 or overlap / width < CROSS_PAGE_OVERLAP_RATIO:
            continue
        pair = {
            "page_a": current.page,
            "table_a": last.table_id,
            "page_b": following.page,
            "table_b": first.table_id,
            "col_count": last.col_count,
            "overlap_ratio": round(overlap / width, 3),
        }
        pairs.append(pair)
        if last.table_id not in current.cross_page_table_ids:
            current.cross_page_table_ids.append(last.table_id)
        if first.table_id not in following.cross_page_table_ids:
            following.cross_page_table_ids.append(first.table_id)
    return pairs


def _apply_nested_pairs(pages: List[PageFacts]) -> List[Dict[str, Any]]:
    pairs: List[Dict[str, Any]] = []
    for page in pages:
        tables = page.ruled_tables
        for outer in tables:
            for inner in tables:
                if outer is inner:
                    continue
                if outer.table_id not in page.nested_table_ids:
                    continue
                if inner.table_id not in page.nested_table_ids:
                    continue
                if _bbox_contains(outer.bbox, inner.bbox):
                    pairs.append(
                        {
                            "page": page.page,
                            "outer": outer.table_id,
                            "inner": inner.table_id,
                        }
                    )
    return pairs


def build_pdf_facts(pdf_path: Path) -> DocumentFacts:
    path = Path(pdf_path).expanduser()
    doc = pymupdf.open(str(path))
    try:
        page_count = int(doc.page_count)
        try:
            doc_is_form = bool(doc.is_form_pdf)
        except Exception:
            doc_is_form = False
        try:
            doc_ocgs = len(doc.get_ocgs() or {})
        except Exception:
            doc_ocgs = 0
        try:
            doc_embfiles = len(doc.embfile_names() or [])
        except Exception:
            doc_embfiles = 0
        pages = [
            _extract_page_facts(
                doc,
                page_no,
                doc_is_form=doc_is_form,
                doc_ocgs=doc_ocgs,
                doc_embfiles=doc_embfiles,
            )
            for page_no in range(1, page_count + 1)
        ]
    finally:
        doc.close()

    try:
        from doc2llm.pdf2img.toc import detect_toc_pages

        toc_pages = list(
            detect_toc_pages({item.page: item.layout for item in pages})
        )
    except Exception:
        toc_pages = []
    toc_set = set(toc_pages)
    for item in pages:
        item.toc_hint = item.page in toc_set

    nested_pairs = _apply_nested_pairs(pages)
    cross_pairs = _apply_cross_page_tables(pages)
    return DocumentFacts(
        source=str(path.resolve()),
        page_count=page_count,
        pages=pages,
        toc_pages=toc_pages,
        nested_pairs=nested_pairs,
        cross_page_pairs=cross_pairs,
    )
