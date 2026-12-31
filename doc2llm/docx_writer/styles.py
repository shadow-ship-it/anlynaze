from __future__ import annotations

import re
from typing import Optional

from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

DEFAULT_BODY_FONT = "宋体"
DEFAULT_BODY_SIZE_PT = 11.0
# 固定格式：不跟随原文档字体，与 DOCX 标题样式默认规格一致
# （半磅 32/26/24/22/22/22 → 16/13/12/11/11/11pt）。
# 0 级是文档总标题，写成 Title（WPS「标题」）样式，比一级大 2 号=三号(16pt)。
FIXED_HEADING_SIZES = {
    0: 16.0,
    1: 16.0,
    2: 13.0,
    3: 12.0,
    4: 11.0,
    5: 11.0,
    6: 11.0,
}
CONTENT_WIDTH_PT = (21.0 - 2 * 2.54) / 2.54 * 72

_SUBSET_RE = re.compile(r"^[A-Z]{6}\+")
_FONT_ALIASES = {
    "simsun": "宋体",
    "songti": "宋体",
    "songtisc": "宋体",
    "stsong": "宋体",
    "stsonglight": "宋体",
    "sunextlight": "宋体",
    "nsimsun": "新宋体",
    "simhei": "黑体",
    "heiti": "黑体",
    "stheiti": "黑体",
    "stheitilight": "黑体",
    "kaiti": "楷体",
    "kaitigb2312": "楷体",
    "stkaiti": "楷体",
    "fangsong": "仿宋",
    "fangsonggb2312": "仿宋",
    "stfangsong": "仿宋",
    "microsoftyahei": "微软雅黑",
    "msyh": "微软雅黑",
    "yahei": "微软雅黑",
    "dengxian": "等线",
    "pingfangsc": "苹方",
    "sourcehansans": "思源黑体",
    "sourcehanserif": "思源宋体",
    "notosanscjksc": "思源黑体",
    "notoserifcjksc": "思源宋体",
}

_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def clean_font_name(name: Optional[str]) -> Optional[str]:
    if not name:
        return None
    cleaned = _SUBSET_RE.sub("", name.strip())
    return cleaned or None


def east_asia_font(name: Optional[str]) -> str:
    cleaned = clean_font_name(name)
    if not cleaned:
        return "宋体"
    if any("\u4e00" <= char <= "\u9fff" for char in cleaned):
        return cleaned
    key = re.sub(r"[\s_\-]+", "", cleaned).lower()
    return _FONT_ALIASES.get(key, "宋体")


def _set_east_asia(rpr, font_name: str) -> None:
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), east_asia_font(font_name))


def _set_style_font(style, font_name: str, size_pt: float) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    _set_east_asia(style.element.get_or_add_rPr(), font_name)


def _clear_borders(style) -> None:
    p_pr = style.element.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is not None:
        p_pr.remove(borders)


def apply_run_formatting(run, ir_run) -> None:
    """Apply run formatting with a fixed font scheme.

    Original font family, size and colour are intentionally dropped: output
    always uses the styles configured by :func:`configure_styles`. Only
    semantic emphasis (bold/italic/underline, sub/superscript) is kept.
    """
    if ir_run.bold is not None:
        run.font.bold = ir_run.bold
    if ir_run.italic is not None:
        run.font.italic = ir_run.italic
    if ir_run.underline is not None:
        run.font.underline = ir_run.underline
    if ir_run.subscript:
        run.font.subscript = True
    elif ir_run.superscript:
        run.font.superscript = True


def apply_alignment(paragraph, align: Optional[str]) -> None:
    if align in _ALIGN_MAP:
        paragraph.alignment = _ALIGN_MAP[align]


def configure_styles(doc: DocxDocument, blocks=None) -> None:
    """Apply the fixed output format regardless of the source document."""
    style = doc.styles["Normal"]
    _set_style_font(style, DEFAULT_BODY_FONT, DEFAULT_BODY_SIZE_PT)
    style.font.color.rgb = RGBColor(0, 0, 0)

    # python-docx 的默认模板在 docDefaults 里带 after=200(10pt) 和
    # line=276(1.15 倍行距)，Normal 样式不覆盖时每段最后一行下面会多出
    # 一截空白，看起来像多了一层空行。这里显式重置为紧凑正文格式。
    paragraph_format = style.paragraph_format
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(0)
    paragraph_format.line_spacing = 1.0

    for level in range(1, 7):
        style = doc.styles[f"Heading {level}"]
        _set_style_font(style, DEFAULT_BODY_FONT, FIXED_HEADING_SIZES[level])
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        paragraph_format = style.paragraph_format
        paragraph_format.space_before = Pt(12 if level == 1 else 10)
        paragraph_format.space_after = Pt(6)
        paragraph_format.keep_with_next = True

    title = doc.styles["Title"]
    _set_style_font(title, DEFAULT_BODY_FONT, FIXED_HEADING_SIZES[0])
    title.font.bold = True
    title.font.color.rgb = RGBColor(0, 0, 0)
    # 默认模板的 Title 带一条蓝色下边框，与全黑正文风格冲突。
    _clear_borders(title)
    paragraph_format = title.paragraph_format
    paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph_format.space_before = Pt(12)
    paragraph_format.space_after = Pt(6)
    paragraph_format.keep_with_next = True
