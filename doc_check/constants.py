# -*- coding: utf-8 -*-
"""常量：格式白名单、压缩包限制、状态值、标题识别与 Word COM 常量。"""

import re

APP_NAME = "doc-check"
__version__ = "1.2.0"

WORD_EXTS = {".doc", ".docx", ".wps"}
PDF_EXTS = {".pdf"}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm"}
PPT_EXTS = {".ppt", ".pptx"}
IMAGE_EXTS = {
    ".png", ".jpg", ".jpeg", ".jpe", ".jfif",
    ".tif", ".tiff", ".bmp", ".gif", ".webp",
    ".ico", ".heic", ".heif", ".avif", ".svg", ".emf", ".wmf",
}
ARCHIVE_EXTS = (
    ".zip", ".tar", ".tar.gz", ".tgz",
    ".tar.bz2", ".tbz2", ".tar.xz", ".txz",
)
SUPPORTED_EXTS = WORD_EXTS | PDF_EXTS | EXCEL_EXTS | PPT_EXTS | IMAGE_EXTS

MAX_ARCHIVE_ENTRIES = 20000
MAX_ARCHIVE_BYTES = 4 * 1024 ** 3   # 4 GiB
MAX_ARCHIVE_DEPTH = 3

# Windows 会把下列名称解析成设备，把冒号解析成 NTFS 备用数据流（ADS）。
# 解压/整理用户提供的压缩包时必须拒绝，否则可能写到设备或文件隐藏流里。
_WINDOWS_RESERVED_NAMES = (
    {"CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"}
    | {"COM%d" % i for i in range(1, 10)}
    | {"LPT%d" % i for i in range(1, 10)}
)
_WINDOWS_INVALID_NAME_CHARS = set('<>:"|?*')
_TRAILING_DOTS_SPACES = (" ", ".")

STATUS_OK = "ok"
STATUS_ISSUES = "issues"
STATUS_UNSUPPORTED = "unsupported"
STATUS_DIRS = (STATUS_OK, STATUS_ISSUES, STATUS_UNSUPPORTED)

SEVERITY_PROBLEM = "problem"
ROLE_PROBLEM = "problem"
ROLE_ROUTE = "route"
ROLE_INFO = "info"

# 标题识别（Word / PDF 共用）
HEADING_PATTERNS = [
    re.compile(r"^第\s*[一二三四五六七八九十百千零〇两\d]+\s*[章节篇部编条]"),
    re.compile(r"^[一二三四五六七八九十百]+\s*[、．.]\s*\S"),
    re.compile(r"^[（(]\s*[一二三四五六七八九十百]+\s*[）)]\s*\S"),
    re.compile(r"^\d+(?:\.\d+){1,4}\s*[、.．]?\s*\S"),
    re.compile(r"^\d+\s*[、.．]\s*\S"),
    re.compile(r"^[A-Za-z]\s*[、.]\s+\S"),
]

HEADING_KEYWORDS = {
    "摘要", "前言", "引言", "概述", "简介", "背景", "目标", "目的", "范围",
    "总结", "结论", "附录", "附件", "参考文献", "目录", "致谢", "说明",
    "abstract", "introduction", "overview", "summary", "conclusion",
    "appendix", "references", "contents",
}

TERMINAL_PUNCT = "。；;，,！!？?：:"

# 标题例外：图/表题注（如“图1 系统架构”“1.图1”“表2-1”“Figure 1”）不作为标题。
# 允许前面带编号，例如“1.图1”“1.2 表3”。
CAPTION_LEAD_RE = re.compile(
    r"^(?:(?:第\s*)?\d+(?:[.\-－—．]\d+)*\s*[.．、:：\-—]?\s*"
    r"|[一二三四五六七八九十百]+\s*[、.．]\s*)?"
    r"(?:附图|附表|图|表|figure|fig\.?|table)\s*[0-9０-９一二三四五六七八九十]",
    re.I,
)

# 标题例外：命中编号样式但内容超过一行时视为正文。
# 一行约 40~45 个汉字（A4、10.5pt、常规页边距），留出余量取 50。
NUMBERED_HEADING_MAX_CHARS = 20

# Word 样式判定
BODY_STYLE_KEYS = {
    "normal", "bodytext", "正文", "正文文本", "默认", "default",
    "plaintext", "普通", "normalindent",
}
TITLE_STYLE_KEYS = {"title", "subtitle", "标题", "副标题"}
HEADING_STYLE_RE = re.compile(
    r"(?:heading\s*\d|标题\s*[0-9一二三四五六七八九十]|^titre|^überschrift)", re.I
)
DEFAULT_BODY_PT = 10.5

# Word COM 常量
WD_UNDEFINED = 9999999
WD_ALIGN_CENTER = 1
WD_WITHIN_TABLE = 12
WD_ACTIVE_END_PAGE_NUMBER = 3
