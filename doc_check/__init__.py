# -*- coding: utf-8 -*-
"""doc_check - 文档质量检测工具。

检测已有文档的结构/格式问题，并按结果把文件分成三类：

    <outdir>/ok/            没有发现问题
    <outdir>/issues/        发现问题（含图片、压缩包内有问题的文件）
    <outdir>/unsupported/   不支持的格式或无法解析的文件

    <outdir>/zipfile/       压缩包解压目录（解压后保留，不删除）

输出目录内部保持输入目录的相对层级。同时输出检测报告：

    <outdir>/inspection_report.json    完整结构化结果
    <outdir>/inspection_report.xlsx    三个工作表：有问题的 / 没有问题的 / 不支持类型的

检测范围：

    Word   .docx / .doc / .wps
           - 标题被标成正文（疑似）
           - 嵌套表格
           - 跨页表格
           - 存在表格（table_exists，默认关闭，需显式开启）
    PDF    .pdf
           - 是否为扫描件
           - 是否有图片（pdf_facts 图片候选）
           - 嵌套表格
           - 跨页表格
           - 无框线/疑似未检出表格
           - 标题被标成正文（疑似）
    Excel  .xlsx / .xlsm / .xls
           - 合并单元格
           - 列名（表头）不在首行
    图片   .png / .jpg / .jpeg / .tiff / .bmp / .gif / ...
           - 不做内容检测，直接视为有问题
    PPT    .ppt / .pptx
           - 不做内容检测，直接视为有问题
    压缩包 .zip / .tar / .tar.gz / .tgz / .tar.bz2 / .tbz2 / .tar.xz / .txz
           - 解压到 <outdir>/zipfile/ 下并逐个检测成员，解压文件保留
           - 报告中记录压缩包内每个文件及其问题
    真实格式识别（real_format_detection / --real-format-detection，默认关闭）
           - 启用四级纯 Python 探测（Magic → MIME 表 → ZIP/OOXML/OLE 容器 → 内容校验）
           - 后缀与真实格式不一致时记录 extension_mismatch 告警并按真实类型路由

.doc/.wps 通过 Word/WPS COM 直接在原文件上读取大纲级别与分页；嵌套表格仍会临时转成 .docx 检测。

包结构：

    constants       常量、格式白名单与状态值
    errors          异常类型
    deps            可选依赖探测
    logging_setup   日志配置
    models          Issue / FileResult 数据结构
    utils           路径、命名与文件工具
    headings        标题识别（Word / PDF 共用）
    word            Word 检测（python-docx + Word/WPS COM）
    pdf             PDF 检测（pymupdf pdf_facts，缺 pymupdf 时回退 pdfplumber）
    excel           Excel 检测
    archives        压缩包解压与逐成员检测
    dispatch        按文件类型分派检测器
    inputs          输入收集
    report          JSON / xlsx 报告
    cli             命令行入口
"""

# 常量与状态
from .constants import (
    APP_NAME,
    ARCHIVE_EXTS,
    BODY_STYLE_KEYS,
    CAPTION_LEAD_RE,
    DEFAULT_BODY_PT,
    EXCEL_EXTS,
    HEADING_KEYWORDS,
    HEADING_PATTERNS,
    HEADING_STYLE_RE,
    IMAGE_EXTS,
    MAX_ARCHIVE_BYTES,
    MAX_ARCHIVE_DEPTH,
    MAX_ARCHIVE_ENTRIES,
    NUMBERED_HEADING_MAX_CHARS,
    PDF_EXTS,
    PPT_EXTS,
    ROLE_INFO,
    ROLE_PROBLEM,
    ROLE_ROUTE,
    SEVERITY_PROBLEM,
    STATUS_DIRS,
    STATUS_ISSUES,
    STATUS_OK,
    STATUS_UNSUPPORTED,
    SUPPORTED_EXTS,
    TERMINAL_PUNCT,
    TITLE_STYLE_KEYS,
    WD_ACTIVE_END_PAGE_NUMBER,
    WD_ALIGN_CENTER,
    WD_UNDEFINED,
    WD_WITHIN_TABLE,
    WORD_EXTS,
    _TRAILING_DOTS_SPACES,
    _WINDOWS_INVALID_NAME_CHARS,
    _WINDOWS_RESERVED_NAMES,
    __version__,
)
# 日志与异常
from .logging_setup import LOG, setup_logging
from .errors import CheckError
from .checks import Checks

# 可选依赖
from .deps import (
    HAS_COM,
    HAS_DOCX,
    HAS_OPENPYXL,
    HAS_PDFPLUMBER,
    HAS_PYMUPDF,
    HAS_XLRD,
    Document,
    WD_ALIGN_PARAGRAPH,
    openpyxl,
    pdfplumber,
    pymupdf,
    pythoncom,
    qn,
    win32com,
    xlrd,
)

# 数据结构与工具
from .models import FileResult, Issue, _append_error, _error_reason
from .registry import (
    CATEGORY_REGISTRY,
    REGISTRY,
    CategorySpec,
    assert_registry_valid,
    get_category,
    get_issue_action,
    get_issue_role,
    registered_categories,
    validate_registry,
)
from .utils import (
    _cell_ref,
    _is_safe_name_component,
    _norm_name,
    _not_empty,
    copy_file,
    is_archive_path,
    is_under,
    natural_key,
    unique_path,
)

# 标题识别
from .headings import heading_text_cue

# Word 检测
from .word import (
    WordSession,
    _com_cross_page_issues,
    _com_flag,
    _com_font_size,
    _com_heading_issues,
    _com_paragraph_records,
    _com_style_kind,
    _docx_cross_page_issues,
    _docx_heading_issues,
    _docx_table_exists_issues,
    _estimate_body_size,
    _nested_table_issues,
    _paragraph_outline_level,
    _run_bold,
    _run_font_size,
    _style_kind,
    _style_outline_level,
    inspect_word,
)

# PDF 检测
from .pdf import (
    _PdfScan,
    _bbox_contains,
    _collect_pdf_scan,
    _facts_cross_page_table_issues,
    _facts_heading_as_body_issues,
    _facts_images_issue,
    _facts_landscape_issue,
    _facts_nested_table_issues,
    _facts_scanned_issue,
    _facts_unruled_table_issues,
    _inspect_pdf_legacy,
    _issues_from_facts,
    _landscape_issue,
    _pdf_cross_page_table_issues,
    _pdf_heading_as_body_issues,
    _pdf_images_issue,
    _pdf_lines,
    _pdf_nested_table_issues,
    _scanned_pdf_issue,
    inspect_pdf,
)

# Excel 检测
from .excel import (
    _detect_header_row,
    _header_issue,
    _merged_issue,
    inspect_xls,
    inspect_xlsx,
)

# 分派与压缩包
from .dispatch import _kind_for, inspect_file
from .archives import (
    _copy_stream,
    _extract_tar,
    _extract_zip,
    _inspect_member,
    _safe_member_path,
    _skip_member,
    _zip_member_name,
    archive_extract_dir,
    extract_archive,
    inspect_archive,
)

# 输入收集与报告
from .inputs import collect_inputs
from .report import (
    REPORT_COLUMNS,
    REPORT_SHEETS,
    _ILLEGAL_XLSX_CHARS,
    _collect_report_rows,
    _report_row,
    _report_rows,
    _result_dict,
    _walk_results,
    _write_xlsx_report,
    _xlsx_safe,
    write_reports,
)

# 命令行入口
from .cli import build_parser, main
