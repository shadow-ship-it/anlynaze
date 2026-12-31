# -*- coding: utf-8 -*-
"""通用工具：路径、命名、文件复制与安全名称校验。"""

import re
import shutil
from pathlib import Path
from typing import Any, List, Optional

from .constants import (
    ARCHIVE_EXTS,
    _TRAILING_DOTS_SPACES,
    _WINDOWS_INVALID_NAME_CHARS,
    _WINDOWS_RESERVED_NAMES,
)


def _is_safe_name_component(part: str) -> bool:
    """判断单个路径片段是否可安全落盘（拒绝设备名、ADS、非法字符）。"""
    if not part or part in (".", ".."):
        return False
    if any(ch in _WINDOWS_INVALID_NAME_CHARS or ord(ch) < 32 for ch in part):
        return False
    if part.endswith(_TRAILING_DOTS_SPACES):
        return False
    stem = part.split(".", 1)[0].rstrip(" ").upper()
    return stem not in _WINDOWS_RESERVED_NAMES


def is_archive_path(path: Path) -> bool:
    return path.name.lower().endswith(ARCHIVE_EXTS)


def is_under(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def natural_key(text: str) -> List[object]:
    return [int(part) if part.isdigit() else part.lower()
            for part in re.split(r"(\d+)", text)]


def unique_path(path: Path, overwrite: bool) -> Path:
    if overwrite or not path.exists():
        return path
    index = 1
    while True:
        candidate = path.with_name("%s_%d%s" % (path.stem, index, path.suffix))
        if not candidate.exists():
            return candidate
        index += 1


def copy_file(src: Path, dst: Path, overwrite: bool) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    target = unique_path(dst, overwrite)
    shutil.copy2(str(src), str(target))
    return target


def _norm_name(name: Optional[str]) -> str:
    return re.sub(r"[\s_\-]+", "", name or "").lower()


def _not_empty(value: Any) -> bool:
    return value is not None and str(value).strip() != ""


def _cell_ref(row: int, col: int) -> str:
    letters = ""
    col += 1
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return "%s%d" % (letters, row + 1)
