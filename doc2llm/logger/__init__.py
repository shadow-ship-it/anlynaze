from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

from loguru import logger

from doc2llm.fsutil import prepare_file

_DEFAULT_FORMAT = (
    "<green>{time:HH:mm:ss}</green> | <level>{level: <7}</level> | {message}"
)


def setup_logging(workdir: Optional[Path] = None, verbose: bool = False) -> None:
    """Configure the global loguru logger (stderr + optional run.log)."""
    logger.remove()
    logger.add(
        sys.stderr,
        level="DEBUG" if verbose else "INFO",
        format=_DEFAULT_FORMAT,
        colorize=True,
    )
    if workdir is not None:
        log_path = prepare_file(Path(workdir).expanduser() / "run.log", workdir)
        logger.add(
            str(log_path),
            level="DEBUG",
            format=_DEFAULT_FORMAT,
            encoding="utf-8",
            colorize=False,
            enqueue=True,
            backtrace=False,
            diagnose=False,
        )


def force_utf8_stdio() -> None:
    """Reconfigure text streams so child processes also emit UTF-8."""
    for stream in (sys.stdout, sys.stderr):
        encoding = (getattr(stream, "encoding", "") or "").lower().replace("-", "")
        if encoding == "utf8":
            continue
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8")
        except (OSError, ValueError):
            pass


def get_logger():
    return logger