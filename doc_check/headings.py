# -*- coding: utf-8 -*-
"""标题识别（Word / PDF 共用）。"""

import re
from typing import List, Optional

from .constants import (
    CAPTION_LEAD_RE,
    HEADING_KEYWORDS,
    HEADING_PATTERNS,
    NUMBERED_HEADING_MAX_CHARS,
    TERMINAL_PUNCT,
)


def heading_text_cue(text: str, bold: bool = False,
                     size: Optional[float] = None,
                     body_size: Optional[float] = None,
                     centered: bool = False) -> List[str]:
    """判断一段文字是否“看起来像标题”，返回命中的原因。"""
    value = (text or "").strip()
    if not value or len(value) > 80:
        return []
    if value[-1] in TERMINAL_PUNCT:
        return []
    if re.fullmatch(r"[\d\s.\-—–]+", value):
        return []
    if re.search(r"\.{3,}\s*\d+$", value):          # 目录点线
        return []
    if re.fullmatch(r"(?:第\s*)?\d+\s*页", value):   # 页码
        return []
    if CAPTION_LEAD_RE.match(value):                # 图/表题注
        return []

    reasons: List[str] = []
    for pattern in HEADING_PATTERNS:
        if pattern.search(value):
            reasons.append("编号样式")
            break

    key = re.sub(r"[\s:：]+", "", value).lower()
    if key in HEADING_KEYWORDS or key.startswith("附录") or key.startswith("附件"):
        reasons.append("常见标题词")

    styled = bool(bold) or bool(centered) or (
        size is not None and body_size is not None and size >= body_size + 1.0
    )
    if styled and len(value) <= 60:
        reasons.append("加粗/大字号/居中")

    # 编号内容超过一行时按正文处理，不再仅凭编号判定为标题。
    if "编号样式" in reasons and len(value) > NUMBERED_HEADING_MAX_CHARS:
        reasons = [reason for reason in reasons if reason != "编号样式"]
    if not reasons:
        return []

    # 只有编号样式时，要求文字不是明显的列表短句（如“1. 是/否”）
    if reasons == ["编号样式"] and len(value) <= 3:
        return []
    return reasons
