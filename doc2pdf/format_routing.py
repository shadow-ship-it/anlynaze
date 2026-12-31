# -*- coding: utf-8 -*-
"""doc2pdf 真实格式映射：只把 doc2pdf 自身支持的格式纳入可路由集合。"""

from __future__ import annotations

from ingestion.models.document import FileDetectionResult

from .constants import (
    IMAGE_EXTS,
    PDF_EXTS,
    PPT_EXTS,
    TEXT_EXTS,
    TIFF_EXTS,
    WORD_EXTS,
)

_LLM_EXT_BY_FORMAT = {
    "pdf": ".pdf",
    "docx": ".docx",
    "doc": ".doc",
    "rtf": ".rtf",
    "pptx": ".pptx",
    "ppt": ".ppt",
    "tiff": ".tiff",
    "bmp": ".bmp",
    "png": ".png",
    "jpeg": ".jpg",
    "gif": ".gif",
    "webp": ".webp",
    "txt": ".txt",
    "html": ".html",
    "markdown": ".md",
}

_ARCHIVE_EXT_BY_FORMAT = {
    "pdf": ".pdf",
    "docx": ".docx",
    "doc": ".doc",
    "rtf": ".rtf",
    "pptx": ".pptx",
    "ppt": ".ppt",
    "tiff": ".tiff",
    "bmp": ".bmp",
    "png": ".png",
    "jpeg": ".jpg",
    "gif": ".gif",
    "webp": ".webp",
    "zip": ".zip",
}

_ALLOWED_EXTS = PDF_EXTS | WORD_EXTS | PPT_EXTS | TIFF_EXTS | IMAGE_EXTS | TEXT_EXTS
_ARCHIVE_ALLOWED_EXTS = PDF_EXTS | WORD_EXTS | PPT_EXTS | TIFF_EXTS | IMAGE_EXTS


def target_ext_for_real_format(
    det: FileDetectionResult, for_archive: bool = False
) -> str:
    """返回可交给现有后缀分流逻辑的规范后缀；不支持返回 ``""``。"""
    if not det.content_valid or det.encrypted or not det.canonical_ext:
        return ""
    mapping = _ARCHIVE_EXT_BY_FORMAT if for_archive else _LLM_EXT_BY_FORMAT
    ext = mapping.get(det.format, "")
    if not ext:
        return ""
    if det.format == "doc" and det.declared_ext == ".wps":
        ext = ".wps"
    allowed = _ARCHIVE_ALLOWED_EXTS if for_archive else _ALLOWED_EXTS
    if ext not in allowed:
        return ""
    return ext
