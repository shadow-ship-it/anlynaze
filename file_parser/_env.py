from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Dict, Optional, Sequence

from dotenv import dotenv_values

from doc2llm.config.env import default_env_path

from .errors import ConfigError

_TRUE_VALUES = {"1", "true", "yes", "y", "on"}
_FALSE_VALUES = {"0", "false", "no", "n", "off"}


def parse_bool(value: Any, label: str) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)) and value in (0, 1):
        return bool(value)
    if isinstance(value, str):
        normalized = value.strip().lower()
        if normalized in _TRUE_VALUES:
            return True
        if normalized in _FALSE_VALUES:
            return False
    raise ConfigError(
        f"{label} 必须是布尔值（true/false/1/0），收到 {value!r}"
    )


class EnvLookup:
    """只读合并进程环境变量与 .env，优先级：进程 env > 指定 .env > 字段默认值。"""

    def __init__(self, env_file: Optional[Path] = None) -> None:
        self.values = self._read_file(env_file)

    @staticmethod
    def _read_file(env_file: Optional[Path]) -> Dict[str, Any]:
        if env_file is not None:
            path = Path(env_file).expanduser()
        else:
            configured = str(os.environ.get("DOC2LLM_ENV_FILE") or "").strip()
            path = (
                Path(configured).expanduser()
                if configured
                else default_env_path()
            )
        if not path.is_file():
            return {}
        try:
            return dict(dotenv_values(path, encoding="utf-8"))
        except Exception as exc:
            raise ConfigError(f"读取环境配置文件失败: {exc}") from exc

    def env_text(self, names: Sequence[str]) -> Optional[str]:
        for name in names:
            for candidate in (os.environ.get(name), self.values.get(name)):
                if candidate is None:
                    continue
                text = str(candidate).strip()
                if text:
                    return text
        return None

    def raw(
        self,
        mapping: Dict[str, Any],
        name: str,
        default: Any,
        env_names: Optional[Sequence[str]] = None,
    ) -> Any:
        if name in mapping and mapping[name] is not None:
            return mapping[name]
        env_value = self.env_text(env_names or (f"DOC2LLM_{name.upper()}",))
        return default if env_value is None else env_value
