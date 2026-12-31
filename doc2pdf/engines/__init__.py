# -*- coding: utf-8 -*-
"""转换引擎。

- office      Microsoft Office / WPS COM
- libreoffice LibreOffice 无头模式
- images      Pillow 图像处理（archive 转 PDF、LLM 转 PNG）
- registry    引擎选择与降级链
"""

from .office import convert_with_powerpoint, convert_with_word, convert_with_wps
from .libreoffice import convert_with_libreoffice, find_libreoffice
from .images import convert_bmp_to_png, convert_tiff, convert_tiff_pages_to_png

__all__ = [
    "convert_with_powerpoint",
    "convert_with_word",
    "convert_with_wps",
    "convert_with_libreoffice",
    "find_libreoffice",
    "convert_bmp_to_png",
    "convert_tiff",
    "convert_tiff_pages_to_png",
]
