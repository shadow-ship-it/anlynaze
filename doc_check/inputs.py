# -*- coding: utf-8 -*-
"""输入收集：展开目录并按自然顺序排序。"""

from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from .logging_setup import LOG
from .utils import is_under, natural_key


def collect_inputs(paths: Sequence[str], recursive: bool,
                   exclude_root: Optional[Path]) -> List[Tuple[Path, Path]]:
    """返回 (源文件, 相对父目录)。不做扩展名过滤。"""
    result: List[Tuple[Path, Path]] = []
    for raw in paths:
        path = Path(raw).expanduser().resolve()
        if path.is_dir():
            effective_exclude = None
            if (exclude_root is not None
                    and exclude_root.resolve() != path
                    and is_under(exclude_root, path)):
                # 提前解析一次，避免对每个文件重复解析排除目录。
                effective_exclude = exclude_root.resolve()
            pattern = "**/*" if recursive else "*"
            for item in sorted(path.glob(pattern), key=lambda p: natural_key(str(p))):
                if not item.is_file():
                    continue
                if effective_exclude is not None:
                    try:
                        item.resolve().relative_to(effective_exclude)
                    except ValueError:
                        pass
                    else:
                        continue
                result.append((item, item.relative_to(path).parent))
        elif path.is_file():
            result.append((path, Path(".")))
        else:
            LOG.warning("路径不存在: %s", path)
    return result
