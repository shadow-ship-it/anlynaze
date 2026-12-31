from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

from doc2llm.fsutil import atomic_write_text


def _write_json(
    path: Path,
    payload: dict,
    root: Optional[Path] = None,
) -> Path:
    target_root = root if root is not None else path.parent
    return atomic_write_text(
        path,
        json.dumps(payload, ensure_ascii=False, indent=2),
        target_root,
    )
