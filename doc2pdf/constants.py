# -*- coding: utf-8 -*-
"""格式白名单、COM 常量与默认参数。"""

APP_NAME = "doc2pdf"

WORD_EXTS = {".doc", ".docx", ".rtf", ".odt", ".wps"}
PPT_EXTS = {".ppt", ".pptx", ".pps", ".ppsx"}
TIFF_EXTS = {".tif", ".tiff"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
TEXT_EXTS = {".txt", ".md", ".markdown", ".csv", ".json", ".html", ".htm",
             ".xml", ".log", ".yaml", ".yml"}
ZIP_EXTS = {".zip"}
ENC_EXTS = {".enc"}
PDF_EXTS = {".pdf"}

# 压缩/归档格式：doc2pdf 不再作为输入类型处理，遇到时直接跳过
ARCHIVE_EXTS = (
    ".zip", ".tar", ".tar.gz", ".tgz", ".tar.bz2", ".tbz2",
    ".tar.xz", ".txz", ".tar.zst", ".7z", ".rar",
    ".gz", ".bz2", ".xz", ".zst",
)

# 输入只接受非压缩包类型：Word/PPT/TIFF/ENC
SUPPORTED_EXTS = WORD_EXTS | PPT_EXTS | TIFF_EXTS | ENC_EXTS


def is_archive_name(name: str) -> bool:
    """按文件名判断是否为压缩/归档格式（支持 .tar.gz 等复合后缀）。"""
    return name.lower().endswith(ARCHIVE_EXTS)

# Word / WPS 常量
WD_FORMAT_PDF = 17
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
# PowerPoint 常量
PP_SAVE_AS_PDF = 32
PP_ALERTS_NONE = 1

WORD_PROG_IDS = ("Word.Application",)
PPT_PROG_IDS = ("PowerPoint.Application",)
WPS_WORD_PROG_IDS = ("KWps.Application", "WPS.Application")
WPS_PPT_PROG_IDS = ("KWpp.Application",)

DEFAULT_TIMEOUT = 180
MAX_ARCHIVE_DEPTH = 4
