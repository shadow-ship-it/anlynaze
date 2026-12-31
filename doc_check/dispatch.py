# -*- coding: utf-8 -*-
"""按文件类型分派到对应检测器。"""

from pathlib import Path
from typing import List, Optional, Tuple

from .checks import Checks
from .constants import (
    EXCEL_EXTS,
    IMAGE_EXTS,
    PDF_EXTS,
    PPT_EXTS,
    WORD_EXTS,
)
from .errors import CheckError
from .excel import inspect_xls, inspect_xlsx
from .models import Issue
from .pdf import inspect_pdf
from .utils import is_archive_path
from .word import WordSession, inspect_word


def _kind_for(path: Path, checks: Optional[Checks] = None) -> str:
    if (
        checks is not None
        and getattr(checks, "real_format_detection", False)
        and not is_archive_path(path)
    ):
        from .real_format import detect_for, route_target

        det = detect_for(path)
        kind, _target_ext = route_target(det, path.suffix.lower())
        return kind or det.format or "unknown"
    ext = path.suffix.lower()
    if ext in WORD_EXTS:
        return "word"
    if ext in PDF_EXTS:
        return "pdf"
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in PPT_EXTS:
        return "ppt"
    if ext in IMAGE_EXTS:
        return "image"
    if is_archive_path(path):
        return "archive"
    return ext.lstrip(".") or "unknown"


def inspect_file(path: Path, workdir: Path, word: WordSession,
                 checks: Optional[Checks] = None) -> Tuple[str, List[Issue], List[str]]:
    if checks is None:
        checks = Checks()
    inspect_path = Path(path)
    prefix_notes: List[str] = []
    if (
        getattr(checks, "real_format_detection", False)
        and not is_archive_path(inspect_path)
    ):
        from .real_format import (
            detect_for,
            mismatch_note,
            route_target,
            stage_path,
            unsupported_reason,
        )

        det = detect_for(inspect_path)
        target_kind, target_ext = route_target(det, inspect_path.suffix.lower())
        if not target_kind:
            raise CheckError(unsupported_reason(det))
        inspect_path = stage_path(inspect_path, target_ext, Path(workdir))
        if det.extension_mismatch:
            prefix_notes.append(mismatch_note(det))

    ext = inspect_path.suffix.lower()
    if ext in WORD_EXTS:
        issues, notes = inspect_word(inspect_path, workdir, word, checks)
        return "word", issues, prefix_notes + list(notes)
    if ext in PDF_EXTS:
        issues, notes = inspect_pdf(inspect_path, checks)
        return "pdf", issues, prefix_notes + list(notes)
    if ext in EXCEL_EXTS:
        if ext == ".xls":
            issues, notes = inspect_xls(inspect_path, checks)
            return "excel", issues, prefix_notes + list(notes)
        issues, notes = inspect_xlsx(inspect_path, checks)
        return "excel", issues, prefix_notes + list(notes)
    if ext in PPT_EXTS:
        # PPT/PPTX 不做内容检测，直接视为有问题
        if not checks.ppt:
            return "ppt", [], prefix_notes
        return "ppt", [Issue(
            category="ppt_file",
            location="文件",
            detail="PowerPoint 文件（%s），未做内容检测" % ext,
        )], prefix_notes
    if ext in IMAGE_EXTS:
        # 图片不做内容检测，直接视为有问题
        if not checks.images:
            return "image", [], prefix_notes
        return "image", [Issue(
            category="image_file",
            location="文件",
            detail="图片文件（%s），未做内容检测" % ext,
        )], prefix_notes
    raise CheckError("不支持的格式：%s" % (ext or "无扩展名"))
