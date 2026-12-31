# -*- coding: utf-8 -*-
"""可选依赖：缺少时只影响对应格式，不会让整个工具无法启动。"""

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:  # pragma: no cover - 环境缺少依赖时
    Document = None
    qn = None
    WD_ALIGN_PARAGRAPH = None
    HAS_DOCX = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:  # pragma: no cover
    openpyxl = None
    HAS_OPENPYXL = False

try:
    import xlrd
    HAS_XLRD = True
except ImportError:  # pragma: no cover
    xlrd = None
    HAS_XLRD = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:  # pragma: no cover
    pdfplumber = None
    HAS_PDFPLUMBER = False

try:
    import pymupdf
    HAS_PYMUPDF = True
except ImportError:  # pragma: no cover
    pymupdf = None
    HAS_PYMUPDF = False

try:
    import pythoncom
    import win32com.client
    HAS_COM = True
except ImportError:  # pragma: no cover
    pythoncom = None
    win32com = None
    HAS_COM = False
