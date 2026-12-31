# -*- coding: utf-8 -*-
"""日志配置。"""

import logging
import sys
from pathlib import Path
from typing import List, Optional

from .constants import APP_NAME

LOG = logging.getLogger(APP_NAME)


def setup_logging(verbose: bool, log_file: Optional[Path] = None) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    handlers: List[logging.Handler] = [logging.StreamHandler(sys.stdout)]
    if log_file:
        log_file.parent.mkdir(parents=True, exist_ok=True)
        handlers.append(logging.FileHandler(str(log_file), encoding="utf-8"))
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
        handlers=handlers,
        force=True,
    )
    # Pillow 在 DEBUG 下会打印大量内部解析日志，统一压到 WARNING
    logging.getLogger("PIL").setLevel(logging.WARNING)
