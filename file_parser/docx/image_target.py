from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

from ..models import Issue
from .image_scan import BodyImage


class _TargetError(ValueError):
    pass


@dataclass
class _Target:
    item: Dict[str, Any]
    occurrence: BodyImage
    issue: Issue
    issue_index: int


def _match_occurrence(
    item: Dict[str, Any],
    occurrences: List[BodyImage],
    used: set,
    by_paragraph: Optional[Dict[int, List[BodyImage]]] = None,
) -> BodyImage:
    if not isinstance(item, dict):
        raise _TargetError("定位项必须是对象")
    part = item.get("part")
    if part not in (None, "", "document", "word/document.xml"):
        raise _TargetError(f"不支持的定位部件: {part!r}")
    kind = item.get("kind")
    if kind not in (None, "", "images", "image"):
        raise _TargetError(f"非图片定位 kind: {kind!r}")

    paragraph = _int_field(item, "paragraph")
    run = _int_field(item, "run")
    occurrence = _int_field(item, "occurrence")
    has_table_index = "table_index" in item
    table_index = _int_field(item, "table_index") if has_table_index else None
    cell_filter, cell_path = _cell_path_field(item)
    nested_filter, nested_path = _nested_path_field(item)
    element_raw = item.get("element")
    if element_raw is not None:
        element = str(element_raw).strip().lower()
        if element not in ("drawing", "pict"):
            raise _TargetError(f"非支持图片元素类型: {element_raw!r}")
    else:
        element = None
    has_rel = "rel_id" in item and item.get("rel_id") is not None
    rel_id = str(item.get("rel_id")) if has_rel else None
    has_media = "media" in item and item.get("media") is not None
    media = str(item.get("media")) if has_media else None

    pool = (
        occurrences
        if paragraph is None or by_paragraph is None
        else by_paragraph.get(paragraph, [])
    )
    candidates: List[BodyImage] = []
    for occ in pool:
        if paragraph is not None and occ.paragraph_index != paragraph:
            continue
        if run is not None and occ.run_index != run:
            continue
        if occurrence is not None and occ.occurrence != occurrence:
            continue
        if element is not None and occ.element != element:
            continue
        if has_rel and occ.rel_id != rel_id:
            continue
        if has_media and occ.media_part != media:
            continue
        if has_table_index and occ.table_index != table_index:
            continue
        if cell_filter and occ.cell_path != cell_path:
            continue
        if nested_filter and list(occ.nested_table_path or []) != nested_path:
            continue
        candidates.append(occ)
    if not candidates:
        raise _TargetError("未找到匹配的正文流图片")
    if len(candidates) > 1:
        raise _TargetError("图片定位存在多个候选")
    target_occ = candidates[0]
    if id(target_occ) in used:
        raise _TargetError("定位重复指向同一张图片")
    return target_occ


def _int_field(item: Dict[str, Any], key: str) -> Optional[int]:
    value = item.get(key)
    if value is None:
        return None
    if isinstance(value, bool):
        raise _TargetError(f"{key} 非法: {value!r}")
    try:
        parsed = int(value)
    except (TypeError, ValueError) as exc:
        raise _TargetError(f"{key} 非法: {value!r}") from exc
    if parsed < 0:
        raise _TargetError(f"{key} 不能为负数")
    return parsed


def _cell_path_field(
    item: Dict[str, Any]
) -> Tuple[bool, Optional[List[List[int]]]]:
    if "cell_path" not in item:
        return False, None
    raw = item.get("cell_path")
    if raw is None or raw == []:
        return True, None
    if not isinstance(raw, (list, tuple)):
        raise _TargetError("cell_path 必须是坐标列表或 null")
    result: List[List[int]] = []
    for step in raw:
        if not isinstance(step, (list, tuple)) or len(step) != 2:
            raise _TargetError("cell_path 坐标格式非法")
        pair: List[int] = []
        for value in step:
            if isinstance(value, bool):
                raise _TargetError("cell_path 坐标非法")
            try:
                number = int(value)
            except (TypeError, ValueError) as exc:
                raise _TargetError("cell_path 坐标非法") from exc
            if number < 0:
                raise _TargetError("cell_path 坐标不能为负数")
            pair.append(number)
        result.append(pair)
    return True, result


def _nested_path_field(
    item: Dict[str, Any]
) -> Tuple[bool, Optional[List[int]]]:
    if "nested_table_path" not in item:
        return False, None
    raw = item.get("nested_table_path")
    if raw is None:
        return True, []
    if not isinstance(raw, (list, tuple)):
        raise _TargetError("nested_table_path 必须是整数列表")
    result: List[int] = []
    for value in raw:
        if isinstance(value, bool):
            raise _TargetError("nested_table_path 非法")
        try:
            number = int(value)
        except (TypeError, ValueError) as exc:
            raise _TargetError("nested_table_path 非法") from exc
        if number < 0:
            raise _TargetError("nested_table_path 不能为负数")
        result.append(number)
    return True, result
