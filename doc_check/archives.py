# -*- coding: utf-8 -*-
"""压缩包：解压到 <outdir>/zipfile/ 并逐个检测成员，解压文件保留。"""

import re
import shutil
import tarfile
import tempfile
import zipfile
from pathlib import Path, PurePosixPath
from typing import Any, List, Optional

from .checks import Checks
from .constants import (
    MAX_ARCHIVE_BYTES,
    MAX_ARCHIVE_DEPTH,
    MAX_ARCHIVE_ENTRIES,
    STATUS_ISSUES,
    STATUS_OK,
    STATUS_UNSUPPORTED,
    SUPPORTED_EXTS,
)
from .dispatch import _kind_for, inspect_file
from .errors import CheckError
from .logging_setup import LOG
from .models import FileResult, _error_reason
from .real_format import apply_detection, detect_for, route_target
from .utils import (
    _is_safe_name_component,
    is_archive_path,
    natural_key,
    unique_path,
)


def _zip_member_name(info: zipfile.ZipInfo) -> str:
    """还原 ZIP 成员文件名，修复未标记 UTF-8 的中文压缩包乱码。

    ZIP 规范规定未设置 UTF-8 标志位（0x800）时按 CP437 解释文件名，
    Windows 资源管理器等工具常用 GBK 存储中文名且不设标志位，
    于是 zipfile 解出的名字会变成乱码，这里尝试按常见编码重新解码。
    """
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    for encoding in ("utf-8", "gb18030", "gbk", "big5"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return name


def _safe_member_path(name: str) -> Optional[Path]:
    """把压缩包成员名转换为安全的相对路径。

    拒绝绝对路径、`../` 穿越、Windows 设备名（CON/NUL/COM1…）、NTFS
    备用数据流（含冒号）、非法字符以及以点或空格结尾的片段。
    """
    value = (name or "").replace("\\", "/")
    if not value or value.startswith("/"):
        return None
    if re.match(r"^[A-Za-z]:", value):
        return None
    parts = [part for part in value.split("/") if part and part != "."]
    if not parts or ".." in parts:
        return None
    if not all(_is_safe_name_component(part) for part in parts):
        return None
    return Path(*parts)


def _skip_member(relative: str) -> bool:
    parts = relative.split("/")
    if parts and parts[0] == "__MACOSX":
        return True
    name = parts[-1] if parts else relative
    return (name in {".DS_Store", "Thumbs.db", "desktop.ini"}
            or name.startswith("._"))


def _copy_stream(source: Any, target: Path, limit: int) -> int:
    """流式写入，超过解压体积上限时抛错。"""
    written = 0
    with open(target, "wb") as handle:
        while True:
            chunk = source.read(1024 * 1024)
            if not chunk:
                break
            written += len(chunk)
            if written > limit:
                raise CheckError("压缩包解压后体积超过限制（%.1f GB）"
                                 % (MAX_ARCHIVE_BYTES / 1024 ** 3))
            handle.write(chunk)
    return written


def _extract_zip(src: Path, dst: Path) -> None:
    try:
        archive = zipfile.ZipFile(str(src))
    except (zipfile.BadZipFile, OSError) as exc:
        raise CheckError("压缩包损坏或不是有效的 ZIP：%s" % exc)
    with archive:
        infos = archive.infolist()
        if len(infos) > MAX_ARCHIVE_ENTRIES:
            raise CheckError("压缩包成员过多（%d 个），已停止解压" % len(infos))
        total = sum(max(0, info.file_size) for info in infos)
        if total > MAX_ARCHIVE_BYTES:
            raise CheckError("压缩包解压后体积过大（%.1f GB），已停止解压"
                             % (total / 1024 ** 3))
        written_total = 0
        for info in infos:
            name = _zip_member_name(info)
            relative = _safe_member_path(name)
            if relative is None:
                LOG.warning("跳过不安全的压缩包成员: %s", name)
                continue
            target = dst / relative
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            try:
                with archive.open(info) as source:
                    written_total += _copy_stream(
                        source, target, MAX_ARCHIVE_BYTES - written_total)
            except RuntimeError as exc:
                raise CheckError("压缩包成员无法解压（可能已加密）：%s" % exc)


def _extract_tar(src: Path, dst: Path) -> None:
    try:
        archive = tarfile.open(str(src), "r:*")
    except (tarfile.TarError, OSError) as exc:
        raise CheckError("压缩包损坏或不是有效的 TAR：%s" % exc)
    with archive:
        members = archive.getmembers()
        if len(members) > MAX_ARCHIVE_ENTRIES:
            raise CheckError("压缩包成员过多（%d 个），已停止解压" % len(members))
        total = sum(max(0, item.size) for item in members if item.isfile())
        if total > MAX_ARCHIVE_BYTES:
            raise CheckError("压缩包解压后体积过大（%.1f GB），已停止解压"
                             % (total / 1024 ** 3))
        written_total = 0
        for member in members:
            relative = _safe_member_path(member.name)
            if relative is None:
                LOG.warning("跳过不安全的压缩包成员: %s", member.name)
                continue
            if member.issym() or member.islnk():
                LOG.warning("跳过压缩包内的链接: %s", member.name)
                continue
            target = dst / relative
            if member.isdir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            if not member.isfile():
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            source = archive.extractfile(member)
            if source is None:
                continue
            with source:
                written_total += _copy_stream(
                    source, target, MAX_ARCHIVE_BYTES - written_total)


def extract_archive(src: Path, dst: Path) -> None:
    dst.mkdir(parents=True, exist_ok=True)
    if src.name.lower().endswith(".zip"):
        _extract_zip(src, dst)
    else:
        _extract_tar(src, dst)


def archive_extract_dir(outdir: Path, relative: str,
                        overwrite: bool) -> Path:
    target = outdir / "zipfile" / relative
    if target.exists():
        if overwrite:
            shutil.rmtree(target, ignore_errors=True)
        else:
            target = unique_path(target, False)
    target.mkdir(parents=True, exist_ok=True)
    return target


def _inspect_member(path: Path, relative: str, word: Any,
                    keep_temp: bool,
                    checks: Optional[Checks] = None) -> FileResult:
    if checks is None:
        checks = Checks()
    result = FileResult(source=path, relative=relative, kind=_kind_for(path, checks))
    result.extracted = str(path)
    if checks.real_format_detection:
        det = detect_for(path)
        apply_detection(result, det)
        _target_kind, target_ext = route_target(det, path.suffix.lower())
        if target_ext and path.suffix.lower() != target_ext:
            candidate = path.with_name(path.stem + target_ext)
            if candidate.exists():
                candidate = unique_path(candidate, False)
            try:
                path.rename(candidate)
            except OSError as exc:
                LOG.warning("压缩包成员按真实格式改名失败 %s: %s", path, exc)
            else:
                path = candidate
                rel = PurePosixPath(relative)
                relative = (rel.parent / path.name).as_posix()
                result.source = path
                result.relative = relative
                result.extracted = str(path)
                result.kind = _kind_for(path, checks)
    if (
        path.suffix.lower() not in SUPPORTED_EXTS
        and not checks.real_format_detection
    ):
        result.status = STATUS_UNSUPPORTED
        result.error = "不支持的格式：%s" % (path.suffix or "无扩展名")
        return result
    temp_dir = tempfile.mkdtemp(prefix="doc_check_")
    try:
        try:
            kind, issues, notes = inspect_file(path, Path(temp_dir), word, checks)
        except Exception as exc:  # noqa: BLE001
            reason = _error_reason(exc)
            LOG.debug("压缩包成员检测失败 %s: %s", path, exc)
            LOG.warning("压缩包成员检测失败 %s：%s", path, reason)
            result.status = STATUS_UNSUPPORTED
            result.error = reason
            return result
        result.kind = kind
        result.issues = issues
        result.notes = notes
        return result.finish()
    finally:
        if keep_temp:
            LOG.info("保留临时目录: %s", temp_dir)
        else:
            shutil.rmtree(temp_dir, ignore_errors=True)


def inspect_archive(src: Path, relative: str, extract_dir: Path,
                    word: Any, keep_temp: bool,
                    depth: int = 0,
                    checks: Optional[Checks] = None) -> FileResult:
    if checks is None:
        checks = Checks()
    result = FileResult(source=src, relative=relative, kind="archive")
    result.extracted = str(extract_dir)
    extract_archive(src, extract_dir)

    snapshot = sorted(
        (item for item in extract_dir.rglob("*") if item.is_file()),
        key=lambda item: natural_key(str(item.relative_to(extract_dir))),
    )
    members: List[FileResult] = []
    for member_path in snapshot:
        relative_inside = member_path.relative_to(extract_dir).as_posix()
        if _skip_member(relative_inside):
            continue
        if is_archive_path(member_path):
            if depth >= MAX_ARCHIVE_DEPTH:
                member = FileResult(source=member_path,
                                    relative=relative_inside, kind="archive")
                member.status = STATUS_UNSUPPORTED
                member.error = "嵌套压缩包层级超过 %d 层，已跳过" % MAX_ARCHIVE_DEPTH
            else:
                nested_dir = member_path.parent / (member_path.name + "__unpacked")
                try:
                    member = inspect_archive(member_path, relative_inside,
                                             nested_dir, word, keep_temp,
                                             depth + 1, checks)
                except Exception as exc:  # noqa: BLE001
                    reason = _error_reason(exc)
                    LOG.debug("嵌套压缩包解压/检测失败 %s: %s", member_path, exc)
                    LOG.warning("嵌套压缩包解压/检测失败 %s：%s",
                                member_path, reason)
                    member = FileResult(source=member_path,
                                        relative=relative_inside, kind="archive")
                    member.status = STATUS_UNSUPPORTED
                    member.error = reason
            member.member_of = str(src)
            member.extracted = str(member_path)
            members.append(member)
            continue

        member = _inspect_member(member_path, relative_inside, word, keep_temp,
                                 checks)
        member.member_of = str(src)
        members.append(member)

    result.members = members
    result.notes.append("已解压到：%s" % extract_dir)
    if any(item.status == STATUS_ISSUES for item in members):
        result.status = STATUS_ISSUES
    else:
        result.status = STATUS_OK
    return result
