# -*- coding: utf-8 -*-
"""通用工具：路径、命名、文件头识别与结果校验。"""

import io
import re
import shutil
import tempfile
import zipfile
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator, List, Optional, Sequence

from .errors import ConversionError
from .logging_setup import LOG

# Windows 设备名与非法字符：解压外部压缩包时不得把成员名直接当作文件名。
_WINDOWS_RESERVED_NAMES = (
    {"CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"}
    | {"COM%d" % i for i in range(1, 10)}
    | {"LPT%d" % i for i in range(1, 10)}
)
_WINDOWS_INVALID_NAME_CHARS = set('<>:"|?*')


def is_safe_name_component(part: str) -> bool:
    """单个路径片段能否安全落盘（拒绝设备名、ADS、非法字符、尾随点空格）。"""
    if not part or part in (".", ".."):
        return False
    if any(ch in _WINDOWS_INVALID_NAME_CHARS or ord(ch) < 32 for ch in part):
        return False
    if part.endswith((" ", ".")):
        return False
    stem = part.split(".", 1)[0].rstrip(" ").upper()
    return stem not in _WINDOWS_RESERVED_NAMES


def safe_relative_parts(name: str) -> Optional[List[str]]:
    """把压缩包成员名拆成安全片段；含穿越、盘符或非法片段时返回 None。"""
    value = (name or "").replace("\\", "/")
    if not value or value.startswith("/") or re.match(r"^[A-Za-z]:", value):
        return None
    parts = [part for part in value.split("/") if part and part != "."]
    if not parts or ".." in parts:
        return None
    if not all(is_safe_name_component(part) for part in parts):
        return None
    return parts


def ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def natural_key(value: str) -> List[object]:
    """让 part2 排在 part10 前面。"""
    return [int(part) if part.isdigit() else part.lower()
            for part in re.split(r"(\d+)", value)]


def unique_path(path: Path, overwrite: bool) -> Path:
    if overwrite or not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    for index in range(1, 10000):
        candidate = path.with_name("%s_%d%s" % (stem, index, suffix))
        if not candidate.exists():
            return candidate
    raise ConversionError("无法为输出文件生成唯一名称: %s" % path)


def unique_dir(path: Path, overwrite: bool) -> Path:
    if overwrite or not path.exists():
        return path
    for index in range(1, 10000):
        candidate = path.with_name("%s_%d" % (path.name, index))
        if not candidate.exists():
            return candidate
    raise ConversionError("无法为输出目录生成唯一名称: %s" % path)


def quote_cmd_arg(value: str) -> str:
    if not value:
        return '""'
    if any(ch in value for ch in ' \t"'):
        return '"%s"' % value.replace('"', '\\"')
    return value


def sniff_kind(head: bytes) -> Optional[str]:
    """根据文件头判断真实类型。"""
    if head.startswith(b"%PDF"):
        return ".pdf"
    if head.startswith(b"PK\x03\x04") or head.startswith(b"PK\x05\x06"):
        return ".zip"
    if head.startswith(b"II*\x00") or head.startswith(b"MM\x00*"):
        return ".tiff"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return ".ole"
    if head.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if head.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if head.startswith(b"GIF87a") or head.startswith(b"GIF89a"):
        return ".gif"
    if head.startswith(b"RIFF") and head[8:12] == b"WEBP":
        return ".webp"
    if head.startswith(b"BM"):
        return ".bmp"
    return None


def read_head(path: Path, size: int = 16) -> bytes:
    with path.open("rb") as handle:
        return handle.read(size)


def detect_ooxml(source) -> Optional[str]:
    """区分 OOXML（docx/pptx/xlsx）与普通 ZIP。"""
    archive = None
    try:
        if isinstance(source, (bytes, bytearray)):
            archive = zipfile.ZipFile(io.BytesIO(bytes(source)))
        else:
            archive = zipfile.ZipFile(str(source))
        names = set(archive.namelist())
        if "word/document.xml" in names:
            return ".docx"
        if "ppt/presentation.xml" in names:
            return ".pptx"
        if "xl/workbook.xml" in names:
            return ".xlsx"
    except Exception:
        return None
    finally:
        if archive is not None:
            archive.close()
    return None


def verify_pdf(path: Path) -> None:
    if not path.exists():
        raise ConversionError("转换程序未生成目标文件")
    if path.stat().st_size < 100:
        raise ConversionError("生成的 PDF 为空或损坏（%d 字节）" % path.stat().st_size)
    if read_head(path, 5) != b"%PDF-":
        raise ConversionError("生成的文件不是有效 PDF")


def verify_png(path: Path) -> None:
    if not path.exists() or path.stat().st_size < 20:
        raise ConversionError("PNG 页面生成失败")
    if read_head(path, 8) != b"\x89PNG\r\n\x1a\n":
        raise ConversionError("生成的文件不是有效 PNG")


def pdf_page_count(path: Path) -> Optional[int]:
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(path)).pages)
    except Exception:
        return None


def looks_like_text(data: bytes) -> bool:
    """用于识别解密后/伪加密的纯文本，避免把文本误判为二进制。"""
    if not data:
        return False
    if b"\x00" in data[:1024 * 1024]:
        return False
    for encoding in ("utf-8-sig", "utf-8", "gbk"):
        try:
            text = data.decode(encoding)
        except UnicodeDecodeError:
            continue
        if not text:
            return False
        printable = sum(1 for ch in text if ch.isprintable() or ch in "\r\n\t")
        if printable / len(text) >= 0.95:
            return True
    return False


def is_under(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def write_conversion_log(path: Path, entries: Sequence[str]) -> None:
    """写出“原文档 --> 输出”转换日志，每行一条，UTF-8。"""
    ensure_parent(path)
    text = "\n".join(entries)
    if text:
        text += "\n"
    path.write_text(text, encoding="utf-8")
    LOG.info("转换日志: %s", path)


@contextmanager
def workspace(prefix: str = "doc2pdf_", keep: bool = False) -> Iterator[Path]:
    path = Path(tempfile.mkdtemp(prefix=prefix))
    try:
        yield path
    finally:
        if keep:
            LOG.info("保留临时目录: %s", path)
        else:
            shutil.rmtree(str(path), ignore_errors=True)
