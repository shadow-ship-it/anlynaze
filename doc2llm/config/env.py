from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv

from doc2llm.exceptions import ConfigError

_TRUE_VALUES = {"1", "true", "yes", "y", "on"}
_FALSE_VALUES = {"0", "false", "no", "n", "off"}


def default_env_path() -> Path:
    """Return the default config path for source runs and frozen executables."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / ".env"
    return Path.cwd() / ".env"


def _check_default_env_path(path: Path) -> Path:
    """Keep the implicit .env inside the directory that owns it.

    An explicit ``--env-file``/``DOC2LLM_ENV_FILE`` may point anywhere; the
    default ``.env`` must not be a symlink escaping its execution directory.
    """
    base = default_env_path().parent.resolve()
    try:
        resolved = path.resolve(strict=True)
        resolved.relative_to(base)
    except (OSError, RuntimeError, ValueError) as exc:
        raise ConfigError(
            f"默认 .env 不能指向执行目录之外: {path}（允许: {base}）；"
            "如确需外部配置，请使用 --env-file 或 DOC2LLM_ENV_FILE"
        ) from exc
    return resolved


def load_env_file(
    path: Optional[Path] = None, override: bool = False
) -> Optional[Path]:
    """Load a .env file; process environment variables win by default.

    Source runs use ``./.env``. Frozen executables use ``.env`` next to the
    executable, so deployment keys are never inside the binary. Explicitly
    configured env files may live outside the execution directory.
    """
    explicit = path is not None or bool(os.getenv("DOC2LLM_ENV_FILE"))
    if path is None:
        configured = os.getenv("DOC2LLM_ENV_FILE")
        path = Path(configured) if configured else default_env_path()
    path = Path(path).expanduser()
    if not path.is_file():
        return None
    if not explicit:
        path = _check_default_env_path(path)
    load_dotenv(path, override=override, encoding="utf-8")
    return path


def _raw(name: str) -> Optional[str]:
    return os.getenv(f"DOC2LLM_{name}")


def env_str(name: str, default: Optional[str] = None) -> Optional[str]:
    value = _raw(name)
    if value is None:
        return default
    value = value.strip()
    return value if value else default


def env_path(name: str, default: Optional[Path] = None) -> Optional[Path]:
    value = env_str(name)
    return Path(value).expanduser() if value is not None else default


def env_bool(name: str, default: bool = False) -> bool:
    value = _raw(name)
    if value is None or not value.strip():
        return default
    normalized = value.strip().lower()
    if normalized in _TRUE_VALUES:
        return True
    if normalized in _FALSE_VALUES:
        return False
    raise ConfigError(
        f"环境变量 DOC2LLM_{name} 必须是布尔值（true/false/1/0），收到 {value!r}"
    )


def env_optional_bool(name: str) -> Optional[bool]:
    value = _raw(name)
    if value is None or not value.strip():
        return None
    normalized = value.strip().lower()
    if normalized in _TRUE_VALUES:
        return True
    if normalized in _FALSE_VALUES:
        return False
    raise ConfigError(
        f"环境变量 DOC2LLM_{name} 必须是布尔值（true/false/1/0），收到 {value!r}"
    )


def env_int(name: str, default: int) -> int:
    value = _raw(name)
    if value is None or not value.strip():
        return default
    try:
        return int(value.strip())
    except ValueError as exc:
        raise ConfigError(
            f"环境变量 DOC2LLM_{name} 必须是整数，收到 {value!r}"
        ) from exc


def env_optional_int(name: str) -> Optional[int]:
    value = _raw(name)
    if value is None or not value.strip():
        return None
    try:
        return int(value.strip())
    except ValueError as exc:
        raise ConfigError(
            f"环境变量 DOC2LLM_{name} 必须是整数，收到 {value!r}"
        ) from exc


def env_float(name: str, default: float) -> float:
    value = _raw(name)
    if value is None or not value.strip():
        return default
    try:
        return float(value.strip())
    except ValueError as exc:
        raise ConfigError(
            f"环境变量 DOC2LLM_{name} 必须是数字，收到 {value!r}"
        ) from exc