from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

from .models import DocxSolverError, DocxTocFixConfig


def load_config(path: Optional[Path]) -> DocxTocFixConfig:
    if path is None:
        return DocxTocFixConfig()
    path = Path(path).expanduser()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise DocxSolverError(f"读取配置失败: {exc}") from exc
    if not isinstance(data, dict):
        raise DocxSolverError("配置文件必须是 JSON 对象")
    return DocxTocFixConfig.from_dict(data)
