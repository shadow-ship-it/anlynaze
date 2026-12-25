from __future__ import annotations

import hashlib
from typing import Any, Dict, List, Optional

from ._common import extract_json_object
from .heading_structure import HeadingParagraph, normalize_match_text

_CACHE_VERSION = "v1"


class _ModelResponseError(ValueError):
    pass


def _parse_llm_response(raw: Any) -> Dict[str, Dict[str, Any]]:
    obj = extract_json_object(raw, _ModelResponseError)
    raw_results = obj.get("results")
    items: List[Dict[str, Any]] = []
    if isinstance(raw_results, list):
        for item in raw_results:
            if not isinstance(item, dict):
                continue
            items.append(item)
    elif isinstance(raw_results, dict):
        for key, value in raw_results.items():
            if isinstance(value, dict):
                item = dict(value)
                item.setdefault("id", key)
            else:
                item = {"id": key, "is_heading": value}
            items.append(item)
    else:
        raise _ModelResponseError("模型返回缺少 results 列表")
    parsed: Dict[str, Dict[str, Any]] = {}
    for item in items:
        if item.get("id") is None:
            continue
        key = str(item.get("id")).strip()
        if not key:
            continue
        is_heading = _parse_bool(item.get("is_heading"))
        level_raw = item.get("level")
        level: Optional[int] = None
        if level_raw not in (None, ""):
            try:
                level = int(level_raw)
            except (TypeError, ValueError):
                level = -1
        parsed[key] = {"is_heading": is_heading, "level": level}
    if not parsed:
        raise _ModelResponseError("模型返回 results 为空")
    return parsed


def _normalize_cached(raw: Any) -> Optional[Dict[str, Any]]:
    if not isinstance(raw, dict):
        return None
    is_heading = raw.get("is_heading")
    if not isinstance(is_heading, bool):
        return None
    if not is_heading:
        return {"is_heading": False, "level": None}
    level_raw = raw.get("level")
    try:
        level = int(level_raw)
    except (TypeError, ValueError):
        return None
    if not 1 <= level <= 9:
        return None
    return {"is_heading": True, "level": level}


def _field_payload(paragraph: HeadingParagraph) -> Dict[str, Any]:
    return {
        "id": str(paragraph.index),
        "text": paragraph.visible_text,
        "style_name": paragraph.style_name,
        "outline": paragraph.outline_level,
        "font_size": paragraph.size,
        "bold": bool(paragraph.bold),
        "centered": bool(paragraph.centered),
        "numbering": bool(paragraph.numbering),
    }


def _profile_signature(profile: Dict[int, Dict[str, Any]]) -> str:
    return ",".join(
        f"{level}:{profile[level].get('style_id', '')}"
        for level in sorted(profile)
    )


def _cache_key(text: str, profile_sig: str) -> str:
    basis = "|".join(
        (_CACHE_VERSION, normalize_match_text(text), profile_sig)
    )
    return hashlib.sha1(basis.encode("utf-8")).hexdigest()


def _parse_bool(value: Any) -> Optional[bool]:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    text = str(value or "").strip().lower()
    if text in ("true", "yes", "1", "是", "标题"):
        return True
    if text in ("false", "no", "0", "否", "正文", "不是"):
        return False
    return None
