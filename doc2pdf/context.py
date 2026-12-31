# -*- coding: utf-8 -*-
"""运行配置。"""

from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from .constants import DEFAULT_TIMEOUT


@dataclass
class Context:
    outdir: Optional[Path]
    overwrite: bool = False
    engine: str = "auto"
    password: Optional[str] = None
    zip_mode: str = "merge"          # merge | separate（仅 archive）
    enc_mode: str = "copy"           # copy | decrypt
    decrypt_cmd: Optional[str] = None
    libreoffice: Optional[str] = None
    timeout: int = DEFAULT_TIMEOUT
    keep_temp: bool = False
    dry_run: bool = False
    real_format_detection: bool = False
