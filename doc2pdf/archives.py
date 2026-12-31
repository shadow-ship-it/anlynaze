# -*- coding: utf-8 -*-
"""ZIP 解压与 PDF 合并。"""

import shutil
import zipfile
from pathlib import Path
from typing import List, Optional, Sequence

from .errors import ConversionError, DependencyError
from .logging_setup import LOG
from .utils import ensure_parent, safe_relative_parts, verify_pdf

# 防止 ZIP 炸弹：限制成员数量与解压后的总体积。
MAX_ARCHIVE_ENTRIES = 20000
MAX_ARCHIVE_BYTES = 4 * 1024 ** 3   # 4 GiB


def decode_zip_name(info: zipfile.ZipInfo) -> str:
    """尽量修复 Windows 下 GBK 文件名乱码。"""
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    for encoding in ("gbk", "utf-8"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return name


def safe_zip_target(root: Path, member_name: str) -> Optional[Path]:
    parts = safe_relative_parts(member_name)
    if not parts:
        return None
    candidate = root.joinpath(*parts)
    try:
        candidate.resolve().relative_to(root.resolve())
    except (OSError, RuntimeError, ValueError):
        return None
    return candidate


def _copy_capped(source, sink, limit: int) -> int:
    """流式复制并在超过剩余额度时中止，返回写入字节数。"""
    written = 0
    while True:
        chunk = source.read(1024 * 1024)
        if not chunk:
            break
        written += len(chunk)
        if written > limit:
            raise ConversionError(
                "压缩包解压后体积超过限制（%.1f GB）"
                % (MAX_ARCHIVE_BYTES / 1024 ** 3)
            )
        sink.write(chunk)
    return written


def open_zip(path: Path):
    """返回 (ZipFile, 是否需要 pyzipper)。"""
    archive = zipfile.ZipFile(str(path))
    try:
        needs_aes = any(
            info.compress_type == 99 for info in archive.infolist()
        )
    except Exception:
        archive.close()
        raise
    if not needs_aes:
        # 复用已打开的句柄，避免对同一压缩包重复解析中央目录。
        return archive, False
    archive.close()
    try:
        import pyzipper
    except ImportError as exc:
        raise DependencyError(
            "压缩包使用 AES 加密，请安装 pyzipper: pip install pyzipper"
        ) from exc
    return pyzipper.AESZipFile(str(path)), True


def extract_zip(src: Path, dest: Path, password: Optional[str]) -> List[Path]:
    dest.mkdir(parents=True, exist_ok=True)
    password_bytes = password.encode("utf-8") if password else None
    extracted: List[Path] = []

    archive, is_aes = open_zip(src)
    try:
        infos = archive.infolist()
        if len(infos) > MAX_ARCHIVE_ENTRIES:
            raise ConversionError(
                "压缩包成员过多（%d 个），已停止解压" % len(infos)
            )
        declared_total = sum(max(0, info.file_size) for info in infos)
        if declared_total > MAX_ARCHIVE_BYTES:
            raise ConversionError(
                "压缩包解压后体积过大（%.1f GB），已停止解压"
                % (declared_total / 1024 ** 3)
            )
        written_total = 0
        for info in infos:
            if info.is_dir():
                continue
            name = decode_zip_name(info)
            target = safe_zip_target(dest, name)
            if target is None:
                LOG.warning("跳过非法压缩包路径: %s", name)
                continue
            ensure_parent(target)
            try:
                with archive.open(info, pwd=password_bytes) as source, \
                        target.open("wb") as sink:
                    written_total += _copy_capped(
                        source, sink, MAX_ARCHIVE_BYTES - written_total)
            except RuntimeError as exc:
                if "password" in str(exc).lower() or "encrypted" in str(exc).lower():
                    raise ConversionError(
                        "压缩包成员已加密，请提供正确的 --password: %s" % name
                    ) from exc
                raise
            extracted.append(target)
    except NotImplementedError as exc:
        hint = "请安装 pyzipper 以支持 AES 加密压缩包" if not is_aes else "压缩算法不受支持"
        raise DependencyError(hint) from exc
    finally:
        archive.close()
    return extracted


def merge_pdfs(pdf_paths: Sequence[Path], dst: Path) -> None:
    if not pdf_paths:
        raise ConversionError("没有可合并的 PDF")
    ensure_parent(dst)
    if len(pdf_paths) == 1:
        shutil.copy2(str(pdf_paths[0]), str(dst))
        verify_pdf(dst)
        return

    try:
        from pypdf import PdfWriter
    except ImportError as exc:
        raise DependencyError("缺少 pypdf，请执行: pip install pypdf") from exc

    writer = PdfWriter()
    try:
        for pdf in pdf_paths:
            try:
                writer.append(str(pdf))
            except Exception as exc:  # noqa: BLE001
                raise ConversionError("合并 PDF 失败（%s）: %s" % (pdf.name, exc)) from exc
        with dst.open("wb") as handle:
            writer.write(handle)
    finally:
        writer.close()
    verify_pdf(dst)
