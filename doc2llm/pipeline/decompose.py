from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from doc2llm.exceptions import FigureCropError, LLMCallError, SchemaValidationError
from doc2llm.llm_client.parser import TableResult, parse_table_result
from doc2llm.llm_client.prompts import build_table_prompt
from doc2llm.logger import get_logger
from doc2llm.pdf2img.figure import crop_page_region
from doc2llm.pdf2img.layout import PageLayout
from doc2llm.pdf2img.renderer import RenderedPage
from doc2llm.pipeline.state import HeadingStack
from doc2llm.schema import PageResult, SourceRef, TableBlock, Warning

log = get_logger()

TABLE_CROP_PADDING_PT = 6.0
# 规则表格兜底：太小的 find_tables 区域多半是页眉线、装饰框或误检。
TABLE_REGION_MIN_AREA_RATIO = 0.008
TABLE_REGION_MIN_WIDTH_PT = 40.0
TABLE_REGION_MIN_HEIGHT_PT = 20.0
# 模型框与代码检测框的匹配阈值（双向覆盖率取最大值）。
TABLE_REGION_MATCH_THRESHOLD = 0.5
_TAG_RE = re.compile(r"<[^>]+>")


def table_html_is_placeholder(html: str) -> bool:
    """True when a table block only carries the region, not cell content."""
    lowered = (html or "").lower()
    if "<table" not in lowered:
        return False
    if "<td" in lowered or "<th" in lowered:
        return False
    return not _TAG_RE.sub("", lowered).strip()


def _as_bbox(value) -> Optional[Tuple[float, float, float, float]]:
    if value is None:
        return None
    try:
        if len(value) != 4:
            return None
        x0, y0, x1, y1 = (float(item) for item in value)
    except (TypeError, ValueError):
        return None
    if x1 <= x0 or y1 <= y0:
        return None
    return (x0, y0, x1, y1)


def _region_bbox(value) -> Optional[Tuple[float, float, float, float]]:
    if hasattr(value, "x0"):
        return _as_bbox((value.x0, value.y0, value.x1, value.y1))
    return _as_bbox(value)


def _bbox_area(bbox: Tuple[float, float, float, float]) -> float:
    return max(0.0, bbox[2] - bbox[0]) * max(0.0, bbox[3] - bbox[1])


def _coverage(
    inner: Tuple[float, float, float, float],
    outer: Tuple[float, float, float, float],
) -> float:
    """How much of ``inner`` is covered by ``outer``."""
    x0 = max(inner[0], outer[0])
    y0 = max(inner[1], outer[1])
    x1 = min(inner[2], outer[2])
    y1 = min(inner[3], outer[3])
    intersection = max(0.0, x1 - x0) * max(0.0, y1 - y0)
    area = _bbox_area(inner)
    return intersection / area if area > 0 else 0.0


def _center_inside(
    bbox: Tuple[float, float, float, float],
    region: Tuple[float, float, float, float],
) -> bool:
    center_x = (bbox[0] + bbox[2]) / 2
    center_y = (bbox[1] + bbox[3]) / 2
    return region[0] <= center_x <= region[2] and region[1] <= center_y <= region[3]


def _match_region_index(
    bbox: Tuple[float, float, float, float],
    regions: Sequence[Tuple[float, float, float, float]],
) -> Optional[int]:
    """Return the code-detected region that best matches a model table bbox.

    Model and code detectors rarely produce identical boxes, so compare both
    coverage directions and accept a center-inside match.  The best score must
    reach ``TABLE_REGION_MATCH_THRESHOLD`` to avoid snapping unrelated tables.
    """
    best_index: Optional[int] = None
    best_score = 0.0
    for index, region in enumerate(regions):
        score = max(_coverage(bbox, region), _coverage(region, bbox))
        if _center_inside(bbox, region):
            score = max(score, TABLE_REGION_MATCH_THRESHOLD)
        if score > best_score:
            best_index = index
            best_score = score
    return (
        best_index
        if best_score >= TABLE_REGION_MATCH_THRESHOLD
        else None
    )


def _block_bbox(
    block,
    layout: PageLayout,
    candidate_map: Dict[str, object],
) -> Optional[Tuple[float, float, float, float]]:
    """Best-effort block position: explicit bbox first, then referenced spans."""
    if block.source is not None:
        bbox = _as_bbox(block.source.bbox)
        if bbox is not None:
            return bbox
        boxes = [
            candidate.bbox
            for candidate_id in block.source.block_ids
            if (candidate := candidate_map.get(candidate_id)) is not None
        ]
        boxes = [bbox for item in boxes if (bbox := _as_bbox(item)) is not None]
        if boxes:
            return (
                min(item[0] for item in boxes),
                min(item[1] for item in boxes),
                max(item[2] for item in boxes),
                max(item[3] for item in boxes),
            )
    return None


def _table_region_is_meaningful(
    region: Tuple[float, float, float, float], layout: PageLayout
) -> bool:
    width = region[2] - region[0]
    height = region[3] - region[1]
    if width < TABLE_REGION_MIN_WIDTH_PT or height < TABLE_REGION_MIN_HEIGHT_PT:
        return False
    page_area = max(layout.width_pt * layout.height_pt, 1.0)
    return _bbox_area(region) / page_area >= TABLE_REGION_MIN_AREA_RATIO


def _insert_table_by_position(
    blocks: List,
    block: TableBlock,
    region: Tuple[float, float, float, float],
    layout: PageLayout,
    candidate_map: Dict[str, object],
) -> None:
    """Insert a synthesized table at roughly its vertical position on the page."""
    index = len(blocks)
    for position, existing in enumerate(blocks):
        if isinstance(existing, TableBlock):
            continue
        bbox = _block_bbox(existing, layout, candidate_map)
        if bbox is not None and bbox[1] > region[1]:
            index = position
            break
    blocks.insert(index, block)


class TableWorkflowMixin:
    """Second-pass table recognition for ``--decompose`` mode."""

    def _recognize_table(
        self,
        prompt: str,
        image_path: Path,
        page_no: int,
        table_id: Optional[str],
        label: str,
    ) -> TableResult:
        self.stats.table_decompose_calls += 1
        raw = self.client.extract_table(prompt, image_path, page_no=page_no)
        try:
            return parse_table_result(raw, table_id or None)
        except SchemaValidationError as exc:
            log.warning(
                "  第 {} 页表格 {} JSON 校验失败，尝试修复：{}",
                page_no,
                label,
                exc,
            )
            raw = self.client.repair_json(raw, str(exc), page_no=page_no)
            return parse_table_result(raw, table_id or None)

    def _record_table_failure(
        self,
        page: PageResult,
        block: TableBlock,
        index: int,
        exc: Exception,
    ) -> None:
        self.stats.table_decompose_failures += 1
        self.warnings.append(
            Warning(
                page=page.page,
                code="TABLE_DECOMPOSE_FAILED",
                message=(
                    f"表格 {block.table_id or index} 单独识别失败，"
                    f"保留页面调用结果：{exc}"
                ),
            )
        )
        log.warning(
            "  第 {} 页表格 {} 单独识别失败，保留占位表格：{}",
            page.page,
            block.table_id or index,
            exc,
        )

    def _ensure_table_placeholders(
        self,
        page: PageResult,
        layout: PageLayout,
        table_regions: Optional[Sequence],
        region_source: str = "auto",
    ) -> None:
        """Synthesize placeholder tables using code-detected regions.

        ``region_source`` controls where table regions come from:

        - ``model``: leave the page model's placeholders untouched;
        - ``auto`` (default): use code regions as a safety net, but keep the
          existing behaviour of bailing out when a table has no bbox;
        - ``code``: code regions are authoritative.  Matching model tables are
          snapped to the code bbox, unmatched model placeholders are dropped,
          and every unmatched code region becomes a placeholder.

        Duplicate text blocks inside the active regions are removed before the
        second-pass recognition.
        """
        if region_source == "model":
            return

        regions: List[Tuple[float, float, float, float]] = []
        for value in table_regions or []:
            bbox = _region_bbox(value)
            if bbox is not None and _table_region_is_meaningful(bbox, layout):
                regions.append(bbox)
        if not regions:
            if region_source == "code" and any(
                isinstance(block, TableBlock) for block in page.blocks
            ):
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="TABLE_REGION_CODE_EMPTY",
                        message=(
                            "表格区域来源为 code，但代码未检测到可用表格区域，"
                            "保留页面调用结果"
                        ),
                    )
                )
            return

        tables = [block for block in page.blocks if isinstance(block, TableBlock)]
        if region_source == "auto" and any(
            _as_bbox(block.source.bbox if block.source else None) is None
            for block in tables
        ):
            # A table without bbox cannot be mapped to a detected region; adding
            # another table could duplicate its content, so leave the page alone.
            return

        candidate_map = {
            candidate.block_id: candidate for candidate in layout.text_candidates
        }
        matched = [False] * len(regions)
        assigned_regions = set()
        dropped_ids = set()

        def claim(block: TableBlock, index: int) -> None:
            """Attach one table to one code region and align its bbox."""
            assigned_regions.add(index)
            matched[index] = True
            if block.source is None:
                block.source = SourceRef(page=page.page, bbox=list(regions[index]))
            else:
                block.source.bbox = list(regions[index])

        # 完整表格优先占用区域；占位表不能抢先，否则同一张表会先按占位
        # 区域识别一次，完整表格又按原 bbox 重复输出。
        for block in tables:
            if table_html_is_placeholder(block.html):
                continue
            bbox = _as_bbox(block.source.bbox if block.source else None)
            index = _match_region_index(bbox, regions) if bbox is not None else None
            if index is not None and index not in assigned_regions:
                claim(block, index)

        for block in tables:
            if not table_html_is_placeholder(block.html):
                continue
            bbox = _as_bbox(block.source.bbox if block.source else None)
            index = _match_region_index(bbox, regions) if bbox is not None else None
            if index is not None and index not in assigned_regions:
                claim(block, index)
                continue
            if index is not None:
                # 一个代码区域只对应一张表；重复占位表直接丢弃。
                dropped_ids.add(id(block))
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="TABLE_REGION_MODEL_DUPLICATE",
                        message=(
                            f"表格 {block.table_id or '?'} 与同一代码"
                            "区域的其他表格重复，已忽略"
                        ),
                    )
                )
                continue
            if region_source == "code":
                # code 模式下模型区域不可信：占位表若匹配不到代码区域就丢弃，
                # 避免用模型的错误 bbox 裁切出重复或空白表格。
                dropped_ids.add(id(block))
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="TABLE_REGION_MODEL_IGNORED",
                        message=(
                            f"表格 {block.table_id or '?'} 的模型区域未匹配到"
                            "代码检测区域，已按 code 模式忽略"
                        ),
                    )
                )
                log.info(
                    "  第 {} 页表格 {} 未匹配代码区域，按 code 模式忽略",
                    page.page,
                    block.table_id or "?",
                )
        if dropped_ids:
            page.blocks = [
                block for block in page.blocks if id(block) not in dropped_ids
            ]

        active_regions = list(regions)
        synthesized: List[Tuple[Tuple[float, float, float, float], TableBlock]] = []
        for index, region in enumerate(regions):
            if matched[index]:
                continue
            block = TableBlock(
                type="table",
                table_id=f"t-p{page.page}-auto{len(synthesized) + 1}",
                html="<table></table>",
                header_rows=1,
                source=SourceRef(page=page.page, bbox=list(region)),
            )
            synthesized.append((region, block))
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_REGION_SYNTHESIZED",
                    message=(
                        f"检测到页面表格区域 {[round(v, 1) for v in region]}，"
                        f"但页面调用未输出表格块，已补占位表 {block.table_id}"
                    ),
                )
            )
            log.info(
                "  第 {} 页检测到未输出的表格区域，已补占位表 {}",
                page.page,
                block.table_id,
            )

        kept = []
        removed = 0
        for block in page.blocks:
            if isinstance(block, TableBlock) or block.type == "page_break":
                kept.append(block)
                continue
            bbox = _block_bbox(block, layout, candidate_map)
            if bbox is not None and any(
                _center_inside(bbox, region) for region in active_regions
            ):
                removed += 1
                continue
            kept.append(block)
        page.blocks = kept
        if removed:
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_REGION_OVERLAP_REMOVED",
                    message=(
                        f"已移除 {removed} 个落在表格区域内的重复段落/标题块"
                    ),
                )
            )

        for region, block in synthesized:
            _insert_table_by_position(
                page.blocks, block, region, layout, candidate_map
            )

    def _decompose_tables(
        self,
        page: PageResult,
        layout: PageLayout,
        rendered: RenderedPage,
        annotated_path: Optional[Path],
        heading_path: HeadingStack,
        table_context: Optional[dict] = None,
    ) -> None:
        if self.client is None:
            return
        annotated = (
            Path(annotated_path)
            if annotated_path and Path(annotated_path).is_file()
            else None
        )
        headings = [text for _level, text in heading_path]
        for index, block in enumerate(page.blocks, start=1):
            if not isinstance(block, TableBlock):
                continue
            if not table_html_is_placeholder(block.html):
                continue
            bbox = block.source.bbox if block.source else None
            image_path: Optional[Path] = None
            cropped = False
            if bbox:
                output = self.figures_dir / (
                    "table-p%04d-%02d.png" % (page.page, index)
                )
                try:
                    # Crop the clean page render: the annotated page draws red
                    # text boxes and labels that obscure table cells.
                    crop_page_region(
                        rendered,
                        bbox,
                        output,
                        padding_pt=TABLE_CROP_PADDING_PT,
                        max_side=self.cfg.max_image_side,
                    )
                    image_path = output
                    cropped = True
                except (FigureCropError, OSError) as exc:
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="TABLE_DECOMPOSE_CROP_FAILED",
                            message=(
                                f"表格 {block.table_id or index} 区域裁切失败，"
                                f"改用整页图识别：{exc}"
                            ),
                        )
                    )
            if image_path is None:
                # Prefer the clean page render: the annotated page draws red
                # candidate boxes and labels that hide table cell text.
                clean_page = Path(rendered.image_path)
                image_path = clean_page if clean_page.is_file() else annotated
            if not image_path.is_file():
                self.warnings.append(
                    Warning(
                        page=page.page,
                        code="TABLE_DECOMPOSE_SKIPPED",
                        message=(
                            f"表格 {block.table_id or index} 缺少可用图片，"
                            "保留页面调用给出的表格 HTML"
                        ),
                    )
                )
                continue

            previous_table = table_context if block.continued_from_previous else None

            def make_prompt(cropped_flag: bool) -> str:
                return build_table_prompt(
                    page_no=page.page,
                    table_id=block.table_id,
                    index=index,
                    heading_path=headings,
                    caption_hint=block.caption,
                    header_rows=block.header_rows,
                    continued_from_previous=block.continued_from_previous,
                    continues_following_page=block.continues_following_page,
                    ended_with_partial_row=(
                        True if block.ended_with_partial_row else None
                    ),
                    previous_table=previous_table,
                    image_candidates=layout.image_candidates,
                    cropped=cropped_flag,
                )

            label = block.table_id or index
            try:
                result = self._recognize_table(
                    make_prompt(cropped),
                    image_path,
                    page.page,
                    block.table_id,
                    str(label),
                )
            except (LLMCallError, SchemaValidationError) as exc:
                clean_page = Path(rendered.image_path)
                fallback_image = (
                    clean_page if clean_page.is_file() else annotated
                )
                if (
                    cropped
                    and fallback_image is not None
                    and fallback_image.is_file()
                    and fallback_image != image_path
                ):
                    self.warnings.append(
                        Warning(
                            page=page.page,
                            code="TABLE_DECOMPOSE_RETRY_FULL_PAGE",
                            message=(
                                f"表格 {label} 裁剪图识别失败，"
                                f"已改用整页图重试：{exc}"
                            ),
                        )
                    )
                    log.warning(
                        "  第 {} 页表格 {} 裁剪图识别失败，改用整页图重试：{}",
                        page.page,
                        label,
                        exc,
                    )
                    try:
                        result = self._recognize_table(
                            make_prompt(False),
                            fallback_image,
                            page.page,
                            block.table_id,
                            str(label),
                        )
                    except (LLMCallError, SchemaValidationError) as retry_exc:
                        self._record_table_failure(
                            page, block, index, retry_exc
                        )
                        continue
                else:
                    self._record_table_failure(page, block, index, exc)
                    continue

            block.html = result.html
            if result.header_rows is not None:
                block.header_rows = result.header_rows
            if result.caption:
                block.caption = result.caption
            if result.ended_with_partial_row is not None:
                block.ended_with_partial_row = (
                    block.ended_with_partial_row
                    or result.ended_with_partial_row
                )
            if not block.table_id:
                block.table_id = result.table_id
            log.info(
                "  第 {} 页表格 {} 已单独识别（第 {} 个）",
                page.page,
                block.table_id or index,
                index,
            )
