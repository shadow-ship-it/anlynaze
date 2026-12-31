from __future__ import annotations

import re
from typing import Optional, Tuple

from lxml import html as lxml_html

from doc2llm.logger import get_logger
from doc2llm.pdf2img.layout import PageLayout
from doc2llm.pipeline.state import HeadingStack
from doc2llm.schema import PageResult, TableBlock, Warning
from doc2llm.tables import layout_grid
from doc2llm.tables.parser import TableParseError, parse_table_dom, top_rows

log = get_logger()

_SIGNATURE_RE = re.compile(r"[\s\W_]+", re.UNICODE)


class ContextWorkflowMixin:
    """Cross-page heading and open-table context tracking."""

    def _update_context(
        self,
        page: PageResult,
        layout: PageLayout,
        heading_stack: HeadingStack,
        open_table: Optional[dict],
    ) -> Tuple[HeadingStack, Optional[dict]]:
        id_to_text = {
            candidate.block_id: candidate.text for candidate in layout.text_candidates
        }
        had_open_table = open_table is not None
        saw_table = False

        for block in page.blocks:
            if block.type == "heading":
                text = self._block_text(block, id_to_text)
                heading_stack[:] = [
                    item for item in heading_stack if item[0] < block.level
                ]
                if text:
                    heading_stack.append((block.level, text[:120]))
            elif block.type == "table":
                saw_table = True
                open_table = (
                    self._table_context(block)
                    if block.continues_following_page
                    else None
                )

        if had_open_table and not saw_table:
            self.warnings.append(
                Warning(
                    page=page.page,
                    code="TABLE_CONTINUATION_MISSING",
                    message="上一页标记了未闭合表格，但本页未检测到表格块",
                )
            )
            open_table = None

        return heading_stack, open_table

    @staticmethod
    def _block_text(block, id_to_text: dict) -> str:
        if block.type in ("heading", "paragraph"):
            if block.text.strip():
                return " ".join(block.text.split())
            if block.runs:
                return " ".join("".join(run.text for run in block.runs).split())
            if block.source:
                parts = [
                    id_to_text.get(block_id, "") for block_id in block.source.block_ids
                ]
                return " ".join(" ".join(parts).split())
        if block.type == "list":
            return " ".join(" ".join(block.items).split())
        return ""

    @staticmethod
    def _table_context(block: TableBlock) -> dict:
        column_count = 0
        header_html = ""
        last_row_html = ""
        data_rows = 0
        signature = ""
        table = None
        node = None
        try:
            table, node = parse_table_dom(
                block.html, header_rows=block.header_rows
            )
        except TableParseError:
            pass
        except Exception:
            log.debug("表格表头解析失败，上下文降级为空")

        if table is not None:
            first_row = table.find(".//tr")
            if first_row is not None:
                header_html = lxml_html.tostring(
                    first_row, encoding="unicode", method="html"
                )[:1500]
                for cell in first_row:
                    if not isinstance(cell.tag, str):
                        continue
                    if cell.tag.lower() in ("td", "th"):
                        try:
                            column_count += int(cell.get("colspan") or 1)
                        except ValueError:
                            column_count += 1
            rows = top_rows(table)
            if rows:
                last_row_html = lxml_html.tostring(
                    rows[-1], encoding="unicode", method="html"
                )[:1500]

        if node is not None:
            grid = layout_grid(node)
            column_count = grid.n_cols or column_count
            header_count = min(max(block.header_rows, 0), len(node.rows))
            data_rows = max(0, len(node.rows) - header_count)
            header_text = " ".join(
                " ".join(cell.text() for cell in row.cells)
                for row in node.rows[: max(1, header_count)]
            )
            signature = _SIGNATURE_RE.sub("", header_text).lower()[:200]

        return {
            "table_id": block.table_id,
            "column_count": column_count,
            "header_html": header_html,
            "last_row_html": last_row_html,
            "data_rows": data_rows,
            "signature": signature,
        }
