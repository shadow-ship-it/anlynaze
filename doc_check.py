#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""doc_check 兼容入口。

实际实现已按功能拆分到 `doc_check/` 包中，本文件仅保留
`python doc_check.py ...` 的旧调用方式；也可以使用 `python -m doc_check ...`。
"""

import sys
from pathlib import Path

# 直接运行脚本时，确保同目录下的 doc_check 包优先被导入
sys.path.insert(0, str(Path(__file__).resolve().parent))

from doc_check.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
