from __future__ import annotations

from pathlib import Path

from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from doc2llm.docx_writer.html_chunk import add_html_table
from doc2llm.docx_writer.styles import (
    CONTENT_WIDTH_PT,
    apply_alignment,
    apply_run_formatting,
    configure_styles,
)
from doc2llm.fsutil import prepare_file
from doc2llm.logger import get_logger
from doc2llm.schema import (
    Document as DocumentIR,
    FigureBlock,
    HeadingBlock,
    ListBlock,
    PageBreakBlock,
    ParagraphBlock,
    TableBlock,
)
from doc2llm.docx_writer.table_builder import build_table_block
from doc2llm.xml_text import sanitize_xml_text

log = get_logger()

_A4_WIDTH_CM = 21.0
_A4_HEIGHT_CM = 29.7
_MARGIN_CM = 2.54


class DocxWriter:
    """Render the aligned document IR into a Word file."""

    def __init__(
        self,
        document: DocumentIR,
        figure_text_mode: str = "caption",
        table_format: str = "native",
        figure_ocr_text: bool = False,
    ) -> None:
        self.document = document
        self.figure_text_mode = figure_text_mode
        self.table_format = table_format
        self.figure_ocr_text = figure_ocr_text
        self._html_chunk_index = 0

    def write(self, output_path: Path) -> Path:
        doc = DocxDocument()
        self._setup_page(doc)
        configure_styles(doc, self.document.blocks)

        for block in self.document.blocks:
            self._write_block(doc, block)

        doc.core_properties.title = sanitize_xml_text(
            Path(self.document.meta.source).stem
        )
        output_path = Path(output_path).expanduser()
        output_path = prepare_file(output_path, output_path.parent)
        doc.save(str(output_path))
        log.info("Word 已输出: {}", output_path)
        return output_path

    @staticmethod
    def _setup_page(doc: DocxDocument) -> None:
        section = doc.sections[0]
        section.page_width = Cm(_A4_WIDTH_CM)
        section.page_height = Cm(_A4_HEIGHT_CM)
        section.top_margin = Cm(_MARGIN_CM)
        section.bottom_margin = Cm(_MARGIN_CM)
        section.left_margin = Cm(_MARGIN_CM)
        section.right_margin = Cm(_MARGIN_CM)

    def _write_block(self, doc: DocxDocument, block) -> None:
        if isinstance(block, HeadingBlock):
            if block.level == 0:
                paragraph = doc.add_paragraph(style="Title")
                apply_alignment(paragraph, "center")
            else:
                paragraph = doc.add_paragraph(style=f"Heading {block.level}")
                apply_alignment(paragraph, block.style.align)
            self._add_content(paragraph, block)
        elif isinstance(block, ParagraphBlock):
            paragraph = doc.add_paragraph(style="Normal")
            apply_alignment(paragraph, block.style.align)
            self._apply_paragraph_format(paragraph, block.style)
            self._add_content(paragraph, block)
        elif isinstance(block, ListBlock):
            self._write_list(doc, block)
        elif isinstance(block, TableBlock):
            self._write_table(doc, block)
        elif isinstance(block, FigureBlock):
            self._write_figure(doc, block)
        elif isinstance(block, PageBreakBlock):
            doc.add_page_break()
        else:
            log.warning("未知块类型，已跳过: {}", getattr(block, "type", block))

    @staticmethod
    def _add_content(paragraph, block) -> None:
        if block.runs:
            # 尾部换行会变成 <w:br/>，在 Word 里就是一段真实的空行。
            # 找到最后一个有内容的 run，清掉它尾部的空白，并丢弃其后的
            # 纯空白 run；段内换行保持不变。
            last_content = -1
            for index, ir_run in enumerate(block.runs):
                if (ir_run.text or "").strip():
                    last_content = index
            added = False
            if last_content >= 0:
                for index, ir_run in enumerate(block.runs[: last_content + 1]):
                    text = sanitize_xml_text(ir_run.text or "")
                    if index == last_content:
                        text = text.rstrip()
                    if not text:
                        continue
                    run = paragraph.add_run(text)
                    apply_run_formatting(run, ir_run)
                    added = True
            if added:
                return
        if block.text:
            text = sanitize_xml_text(block.text).rstrip()
            if text:
                paragraph.add_run(text)

    @staticmethod
    def _apply_paragraph_format(paragraph, style) -> None:
        if style.first_line_indent_pt is not None:
            paragraph.paragraph_format.first_line_indent = Pt(
                max(0.0, style.first_line_indent_pt)
            )
        if style.space_before_pt is not None:
            paragraph.paragraph_format.space_before = Pt(max(0.0, style.space_before_pt))
        if style.space_after_pt is not None:
            paragraph.paragraph_format.space_after = Pt(max(0.0, style.space_after_pt))
        if style.line_spacing:
            paragraph.paragraph_format.line_spacing = style.line_spacing

    def _write_list(self, doc: DocxDocument, block: ListBlock) -> None:
        # Ordered items carry their literal "1." markers, so Word auto-numbering
        # would duplicate or renumber them; write them as body paragraphs instead.
        style_name = "Normal" if block.ordered else "List Bullet"
        for item in block.items:
            text = sanitize_xml_text(item).rstrip()
            if not text.strip():
                continue
            paragraph = doc.add_paragraph(style=style_name)
            apply_alignment(paragraph, block.style.align)
            if block.ordered:
                self._apply_paragraph_format(paragraph, block.style)
            paragraph.add_run(text)

    def _write_table(self, doc: DocxDocument, block: TableBlock) -> None:
        caption_text = sanitize_xml_text(block.caption or "").strip()
        if caption_text:
            caption = doc.add_paragraph(caption_text, style="Caption")
            caption.paragraph_format.keep_with_next = True

        if self.table_format == "html":
            self._write_html_table(doc, block)
            return

        if self.table_format == "html_text":
            self._write_html_text_table(doc, block)
            return

        if not build_table_block(doc, block, image_paths=block.images):
            log.warning("表格 {} 未能转成原生表格，已写入占位段落", block.table_id)
            doc.add_paragraph(
                sanitize_xml_text(f"【表格 {block.table_id or ''} 解析失败】")
            )
            return

        log.debug("表格 {} 已按 M3 规则写成原生 Word 表格", block.table_id)

    def _write_html_table(self, doc: DocxDocument, block: TableBlock) -> None:
        self._html_chunk_index += 1
        try:
            ok, warnings = add_html_table(
                doc,
                block.html,
                self._html_chunk_index,
                strip_caption=bool(block.caption),
                image_paths=block.images,
            )
        except Exception as exc:
            ok, warnings = False, []
            log.warning("表格 {} 写入 HTML altChunk 失败: {}", block.table_id, exc)
        for code, message in warnings:
            log.debug("表格 {} HTML 清理: {} - {}", block.table_id, code, message)
        if not ok:
            log.warning("表格 {} 未能嵌入 HTML，已写入占位段落", block.table_id)
            doc.add_paragraph(
                sanitize_xml_text(f"【表格 {block.table_id or ''} 解析失败】")
            )
            return

        log.debug("表格 {} 已按 HTML altChunk 写入 Word", block.table_id)

    def _write_html_text_table(self, doc: DocxDocument, block: TableBlock) -> None:
        doc.add_paragraph(sanitize_xml_text(block.html))
        log.debug("表格 {} 已按 HTML 标签文本写入 Word", block.table_id)

    def _write_figure(self, doc: DocxDocument, block: FigureBlock) -> None:
        if not block.image_path:
            log.warning("图片块 {} 缺少本地文件，已跳过", block.image_id)
            return
        image_path = Path(block.image_path)
        if not image_path.is_file():
            log.warning("图片块 {} 文件不存在，已跳过: {}", block.image_id, image_path)
            return

        width_pt = block.width_pt if block.width_pt and block.width_pt > 0 else None
        width = Pt(min(width_pt, CONTENT_WIDTH_PT)) if width_pt else Pt(CONTENT_WIDTH_PT)
        try:
            shape = doc.add_picture(str(image_path), width=width)
        except Exception as exc:
            log.warning("图片块 {} 插入失败: {}", block.image_id, exc)
            return
        image_paragraph = doc.paragraphs[-1]
        image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        alt_text = sanitize_xml_text(
            block.summary or block.caption or ""
        ).strip()
        if alt_text:
            try:
                shape._inline.docPr.set("descr", alt_text)
            except Exception:
                log.debug("图片块 {} 的 alt text 写入失败", block.image_id)

        caption_text = sanitize_xml_text(block.caption or "").strip()
        if caption_text:
            image_paragraph.paragraph_format.keep_with_next = True
            caption = doc.add_paragraph(caption_text, style="Caption")
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER

        if self.figure_ocr_text and block.ocr_text and block.ocr_text.strip():
            ocr_text = sanitize_xml_text(block.ocr_text).strip()
            if ocr_text:
                doc.add_paragraph(ocr_text, style="Normal")

        if self.figure_text_mode in ("paragraph", "both") and block.summary:
            summary = sanitize_xml_text(block.summary).strip()
            if summary:
                doc.add_paragraph(summary, style="Normal")