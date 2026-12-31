from __future__ import annotations

import math
from typing import Annotated, Dict, List, Literal, Optional, Union

from pydantic import BaseModel, ConfigDict, Field, field_validator

SCHEMA_VERSION = "0.1.0"

# Model output is untrusted: unbounded sizes reach python-docx, where
# Pt(inf) raises OverflowError and Pt(nan) raises ValueError.
_MAX_FONT_SIZE_PT = 200.0
_MIN_LINE_SPACING = 0.5
_MAX_LINE_SPACING = 3.0
_MAX_SPACE_PT = 200.0


class _Model(BaseModel):
    model_config = ConfigDict(extra="ignore")


class SourceRef(_Model):
    page: Optional[int] = None
    block_ids: List[str] = Field(default_factory=list)
    bbox: Optional[List[float]] = None

    @field_validator("bbox")
    @classmethod
    def _bbox_is_rectangle(cls, value: Optional[List[float]]) -> Optional[List[float]]:
        if value is None:
            return None
        if len(value) != 4:
            raise ValueError("bbox 必须包含 4 个数值 [x0, y0, x1, y1]")
        if not all(math.isfinite(item) for item in value):
            raise ValueError("bbox 必须是有限数值")
        return value


class Run(_Model):
    text: str
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    superscript: Optional[bool] = None
    subscript: Optional[bool] = None
    font: Optional[str] = None
    size_pt: Optional[float] = None
    color: Optional[str] = None

    @field_validator("size_pt")
    @classmethod
    def _bounded_size(cls, value: Optional[float]) -> Optional[float]:
        if value is None or not math.isfinite(value) or value <= 0:
            return None
        return min(value, _MAX_FONT_SIZE_PT)


class ParagraphStyle(_Model):
    align: Optional[Literal["left", "center", "right", "justify"]] = None
    line_spacing: Optional[float] = None
    first_line_indent_pt: Optional[float] = None
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None

    @field_validator("line_spacing")
    @classmethod
    def _bounded_line_spacing(cls, value: Optional[float]) -> Optional[float]:
        if value is None or not math.isfinite(value) or value <= 0:
            return None
        return min(max(value, _MIN_LINE_SPACING), _MAX_LINE_SPACING)

    @field_validator("first_line_indent_pt", "space_before_pt", "space_after_pt")
    @classmethod
    def _bounded_spacing_pt(cls, value: Optional[float]) -> Optional[float]:
        if value is None or not math.isfinite(value):
            return None
        return min(max(value, 0.0), _MAX_SPACE_PT)


class _BlockBase(_Model):
    id: str = ""
    source: Optional[SourceRef] = None


class HeadingBlock(_BlockBase):
    type: Literal["heading"]
    # 0 级是文档总标题，写出时映射到 Word 的 Title（WPS「标题」）样式。
    level: int = Field(ge=0, le=6)
    text: str = ""
    runs: List[Run] = Field(default_factory=list)
    style: ParagraphStyle = Field(default_factory=ParagraphStyle)


class ParagraphBlock(_BlockBase):
    type: Literal["paragraph"]
    text: str = ""
    runs: List[Run] = Field(default_factory=list)
    style: ParagraphStyle = Field(default_factory=ParagraphStyle)
    continued_from_previous: bool = False
    continues_following_page: bool = False


class ListBlock(_BlockBase):
    type: Literal["list"]
    ordered: bool = False
    items: List[str] = Field(default_factory=list)
    style: ParagraphStyle = Field(default_factory=ParagraphStyle)


class TableBlock(_BlockBase):
    type: Literal["table"]
    table_id: str = ""
    html: str
    caption: Optional[str] = None
    header_rows: int = Field(default=1, ge=0, le=10)
    repeat_header_rows: Optional[int] = Field(default=None, ge=0, le=10)
    continued_from_previous: bool = False
    continues_following_page: bool = False
    ended_with_partial_row: bool = False
    images: Dict[str, str] = Field(default_factory=dict)

    @field_validator("html")
    @classmethod
    def _html_contains_table(cls, value: str) -> str:
        if "<table" not in value.lower():
            raise ValueError("table.html 必须包含 <table> 元素")
        return value


class FigureBlock(_BlockBase):
    type: Literal["figure"]
    image_id: str = ""
    image_path: Optional[str] = None
    caption: Optional[str] = None
    summary: Optional[str] = None
    ocr_text: Optional[str] = None
    width_pt: Optional[float] = None


class PageBreakBlock(_BlockBase):
    type: Literal["page_break"]


Block = Annotated[
    Union[
        HeadingBlock,
        ParagraphBlock,
        ListBlock,
        TableBlock,
        FigureBlock,
        PageBreakBlock,
    ],
    Field(discriminator="type"),
]


class PageResult(_Model):
    page: int = Field(ge=1)
    mode: Optional[str] = None
    blocks: List[Block] = Field(default_factory=list)
    page_notes: Optional[str] = None


class Warning(_Model):
    page: Optional[int] = None
    code: str
    message: str


class DocumentMeta(_Model):
    source: str
    page_count: int
    model: str
    mode: str
    created_at: str
    schema_version: str = SCHEMA_VERSION
    prompt_version: Optional[str] = None
    output: Optional[str] = None


class Document(_Model):
    meta: DocumentMeta
    blocks: List[Block] = Field(default_factory=list)
    warnings: List[Warning] = Field(default_factory=list)