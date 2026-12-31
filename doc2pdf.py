#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""doc2pdf 兼容入口。

实际实现已按功能拆分到 `doc2pdf/` 包中，本文件仅保留
`python doc2pdf.py ...` 的旧调用方式；也可以使用 `python -m doc2pdf ...`。
"""

import sys
from pathlib import Path

# 直接运行脚本时，确保同目录下的 doc2pdf 包优先被导入
sys.path.insert(0, str(Path(__file__).resolve().parent))

from doc2pdf.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
