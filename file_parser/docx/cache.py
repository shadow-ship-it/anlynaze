from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict

from ..layout import write_json_atomic


class JsonCache:
    """JSON 文件缓存仓库：统一加载、脏标记与落盘。"""

    def __init__(self, path: Path, *, string_values: bool = False) -> None:
        self.path = Path(path)
        self.dirty = False
        self._data: Dict[str, Any] = {}
        if not self.path.is_file():
            return
        try:
            loaded = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        if not isinstance(loaded, dict):
            return
        for key, value in loaded.items():
            if string_values and not isinstance(value, str):
                continue
            self._data[str(key)] = value

    def get(self, key: str, default: Any = None) -> Any:
        return self._data.get(key, default)

    def has(self, key: str) -> bool:
        return key in self._data

    def set(self, key: str, value: Any) -> None:
        if self._data.get(key) != value:
            self._data[key] = value
            self.dirty = True

    def save(self) -> None:
        if not self.dirty:
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        write_json_atomic(self.path, self._data)
        self.dirty = False
