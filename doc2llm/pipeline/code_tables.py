from __future__ import annotations

from typing import List, Tuple

import pymupdf

from doc2llm.logger import get_logger
from doc2llm.pdf2img.code_tables import build_code_tables
from doc2llm.pdf2img.layout import PageLayout
from doc2llm.pipeline.decompose import (
    _as_bbox,
    _block_bbox,
    _center_inside,
    _insert_table_by_position,
    _match_region_index,
)
from doc2llm.schema import FigureBlock, PageResult, SourceRef, TableBlock, Warning

log = get_logger()


class CodeTableWorkflowMixin:
    """Replace model table HTML with ruled-table HTML rebuilt from the PDF."""

    def _apply_code_table_html(
        self,
        page: PageResult,
        pdf_page: pymupdf.Page,
        layout: PageLayout,
    ) -> None:
        if page.mode == "vision":
            return
        code_tables = build_code_tables(pdf_page, page.page)
        if not code_tables:
            return

        regions: List[Tuple[float, float, float, float]] = [
            table.bbox for table in code_tables
        ]
        model_tables = [
            block for block in page.blocks if isinstance(block, TableBlock)
        ]
        # 没有 bbox 的模型表格无法判断是否与代码表格重复，只替换、不合成。
        can_synthesize = not any(
            _as_bbox(block.source.bbox if block.source else None) is None
            for block in model_tables
        )

        occupied = set()
        replaced = 0
        for block in model_tables:
            bbox = _as_bbox(block.source.bbox if block.source else None)
            if bbox is None:
                continue
            index = _match_region_index(bbox, regions)
            if index is None or index in occupied:
                continue
            occupied.add(index)
            if "<img" in (block.html or "").lower():
                # 单元格图片仍由模型路径负责，代码表格只含文字。
                continue
            block.html = code_tables[index].html
            block.header_rows = code_tables[index].header_rows
            replaced += 1

        synthesized = 0
        removed = 0
        if can_synthesize:
            pending = [
                index for index in range(len(code_tables)) if index not in occupied
            ]
            if pending:
                candidate_map = {
                    candidate.block_id: candidate
                    for candidate in layout.text_candidates
                }
                pending_regions = [regions[index] for index in pending]
                kept = []
                for block in page.blocks:
                    # 代码表格只含文字，落在区域内的图片块要保留，否则图片丢失。
                    if (
                        isinstance(block, (TableBlock, FigureBlock))
                        or block.type == "page_break"
                    ):
                        kept.append(block)
                        continue
                    bbox = _block_bbox(block, layout, candidate_map)
                    if bbox is not None and any(
                        _center_inside(bbox, region) for region in pending_regions
                    ):
                        removed += 1
                        continue
                    kept.append(block)
                page.blocks = kept

                for index in pending:
                    table = code_tables[index]
                    block = TableBlock(
                        type="table",
                        table_id=f"t-p{page.page}-code{synthesized + 1}",
                        html=table.html,
                        header_rows=table.header_rows,
                        source=SourceRef(page=page.page, bbox=list(table.bbox)),
                    )
                    _insert_table_by_position(
                        page.blocks, block, regions[index], layout, candidate_map
                    )
                    synthesized += 1

        if replaced:
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_HTML_FROM_CODE",
                    message=f"{replaced} 张有线表格改用代码识别的 HTML",
                )
            )
        if synthesized:
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_CODE_SYNTHESIZED",
                    message=f"代码检测到 {synthesized} 张模型未输出的有线表格，已补入",
                )
            )
        if removed:
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_CODE_OVERLAP_REMOVED",
                    message=f"已移除 {removed} 个落在代码表格区域内的重复段落/标题块",
                )
            )
        if replaced or synthesized:
            log.info(
                "  第 {} 页代码表格：替换 {}，补入 {}，移除重复块 {}",
                page.page,
                replaced,
                synthesized,
                removed,
            )
