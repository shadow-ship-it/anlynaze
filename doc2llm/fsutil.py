from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Iterator, Optional, Sequence, Union

from doc2llm.exceptions import WritePathError

PathLike = Union[str, Path]


def is_within(path: PathLike, root: PathLike) -> bool:
    """Return True when ``path`` resolves to a location inside ``root``."""
    try:
        Path(path).resolve().relative_to(Path(root).resolve())
        return True
    except (OSError, ValueError):
        return False


def existing_file_within(path: PathLike, root: PathLike) -> Optional[Path]:
    """Return a resolved existing file only when it stays inside ``root``."""
    if path is None:
        return None
    candidate = Path(path).expanduser()
    if not candidate.is_absolute():
        return None
    root = Path(root).resolve()
    try:
        normalized = Path(os.path.abspath(str(candidate)))
        normalized.relative_to(root)
    except (OSError, ValueError):
        return None
    try:
        resolved = normalized.resolve(strict=True)
        resolved.relative_to(root)
    except (OSError, ValueError):
        return None
    return resolved if resolved.is_file() else None


def _absolute(path: PathLike) -> Path:
    return Path(os.path.abspath(str(Path(path).expanduser())))


def _resolve_write_target(path: PathLike, root: PathLike) -> Path:
    target = _absolute(path)
    try:
        if target.is_symlink():
            raise WritePathError(f"拒绝写入符号链接: {target}")
    except OSError as exc:
        raise WritePathError(f"无法检查输出路径: {target}（{exc}）") from exc

    base = _absolute(root).resolve()
    try:
        resolved = target.resolve(strict=False)
        resolved.relative_to(base)
    except (OSError, RuntimeError, ValueError) as exc:
        raise WritePathError(
            f"输出路径超出允许目录: {target}（允许: {base}）"
        ) from exc
    return resolved


def ensure_within(path: PathLike, root: PathLike) -> Path:
    """Return the resolved path when it stays inside ``root``.

    Unlike :func:`is_within`, an escaping path raises ``WritePathError``.
    """
    return _resolve_write_target(path, root)


def prepare_dir(path: PathLike, root: PathLike) -> Path:
    """Create an output directory only when it stays inside ``root``.

    The final component may not be a symlink, and parent symlinks/junctions
    that resolve outside ``root`` are rejected.
    """
    resolved = _resolve_write_target(path, root)
    resolved.mkdir(parents=True, exist_ok=True)
    return resolved


def prepare_file(path: PathLike, root: PathLike) -> Path:
    """Validate an output file and create its parent inside ``root``.

    Existing symlink targets are rejected so a file planted in an output
    directory cannot redirect the write to another location.
    """
    target = _absolute(path)
    try:
        if target.is_symlink():
            raise WritePathError(f"拒绝写入符号链接: {target}")
    except OSError as exc:
        raise WritePathError(f"无法检查输出路径: {target}（{exc}）") from exc

    base = _absolute(root).resolve()
    try:
        parent = target.parent.resolve(strict=False)
        parent.relative_to(base)
        parent.mkdir(parents=True, exist_ok=True)
        resolved = target.resolve(strict=False)
        resolved.relative_to(base)
    except (OSError, RuntimeError, ValueError) as exc:
        raise WritePathError(
            f"输出路径超出允许目录: {target}（允许: {base}）"
        ) from exc

    try:
        exists = resolved.exists()
        links = os.stat(resolved).st_nlink if exists else 1
    except OSError as exc:
        raise WritePathError(f"无法检查输出文件: {resolved}（{exc}）") from exc
    if links > 1:
        raise WritePathError(f"拒绝写入多重硬链接文件: {resolved}")
    return resolved


def atomic_write_text(
    path: PathLike,
    text: str,
    root: PathLike,
    encoding: str = "utf-8",
) -> Path:
    """Atomically write text to a validated path using a sibling temp file."""
    target = prepare_file(path, root)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.name}.",
        suffix=".tmp",
        dir=str(target.parent),
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding=encoding) as handle:
            handle.write(text)
        os.replace(tmp_path, target)
    except BaseException:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise
    return target


def iter_files(
    root: PathLike,
    suffixes: Sequence[str],
    recursive: bool = False,
) -> Iterator[Path]:
    """Yield files under ``root`` without following symlinked directories.

    Symlinked files are kept only when their target resolves inside ``root``.
    """
    root = Path(root).expanduser().resolve()
    wanted = {suffix.lower() for suffix in suffixes}
    seen_dirs = {root}
    for dirpath, dirnames, filenames in os.walk(str(root), followlinks=False):
        keep: list = []
        if recursive:
            for name in sorted(dirnames):
                candidate = Path(dirpath) / name
                try:
                    if candidate.is_symlink():
                        continue
                    resolved = candidate.resolve(strict=True)
                    resolved.relative_to(root)
                except (OSError, RuntimeError, ValueError):
                    continue
                if resolved in seen_dirs:
                    continue
                seen_dirs.add(resolved)
                keep.append(name)
        dirnames[:] = keep
        for name in sorted(filenames):
            path = Path(dirpath) / name
            if path.suffix.lower() not in wanted:
                continue
            if path.is_symlink() and not is_within(path, root):
                continue
            if path.is_file():
                yield path