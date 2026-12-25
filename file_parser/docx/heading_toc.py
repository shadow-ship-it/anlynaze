from __future__ import annotations

from typing import Any, Dict, List, Set, Tuple

from ..models import Issue, PassResult, SkippedItem
from .heading_structure import HeadingStructure, match_score


def validate_toc_entries(
    toc_issue: Issue,
    structure: HeadingStructure,
    toc_region: Set[int],
    config: Any,
    result: PassResult,
) -> Tuple[Dict[int, int], Set[int]]:
    raw_entries = toc_issue.locator.get("entries") or []
    threshold = float(getattr(config, "match_threshold", 0.8))
    checked: List[Dict[str, Any]] = []
    for entry_index, raw in enumerate(raw_entries):
        if not isinstance(raw, dict):
            continue
        item = dict(raw)
        item["_order"] = entry_index
        item["_reason"] = ""
        try:
            level = int(item.get("level"))
        except (TypeError, ValueError):
            level = 0
        target = item.get("target_paragraph")
        paragraph = None
        if not 1 <= level <= 9:
            item["_reason"] = "目录条目层级非法"
        elif isinstance(target, bool) or not isinstance(target, int):
            item["_reason"] = "目录条目缺少有效目标（书签/文本未匹配）"
        elif (paragraph := structure.paragraph(target)) is None:
            item["_reason"] = "目录条目目标段落越界或不存在"
        elif target in toc_region:
            item["_reason"] = "目录条目目标落在目录区域"
        elif paragraph.generated:
            item["_reason"] = "目录条目目标为前序趟生成段落"
        else:
            score = match_score(str(item.get("text") or ""), paragraph.visible_text)
            if score < threshold:
                item["_reason"] = (
                    f"目录条目文本与目标不一致（相似度 {score:.2f} 低于阈值）"
                )
        checked.append(item)

    grouped: Dict[int, List[Dict[str, Any]]] = {}
    for item in checked:
        if item["_reason"]:
            continue
        grouped.setdefault(int(item["target_paragraph"]), []).append(item)
    for values in grouped.values():
        levels = {
            int(value["level"])
            for value in values
            if not value["_reason"]
        }
        if len(levels) > 1:
            for value in values:
                value["_reason"] = "目录中同一目标出现冲突层级"
    mapping: Dict[int, int] = {}
    invalid_targets: Set[int] = set()
    for item in checked:
        if item["_reason"]:
            target = item.get("target_paragraph")
            if isinstance(target, int) and not isinstance(target, bool):
                invalid_targets.add(target)
            result.unresolved.append(
                SkippedItem(
                    reason=f"目录条目无效：{item['_reason']}",
                    category="toc",
                    location=toc_issue.location or "目录",
                    detail={
                        "code": "toc_entry_unresolved",
                        "text": str(item.get("text") or ""),
                        "level": item.get("level"),
                        "level_source": item.get("level_source") or "",
                        "anchor": item.get("anchor"),
                        "target_paragraph": target,
                        "reason": item["_reason"],
                    },
                )
            )
            continue
        mapping[int(item["target_paragraph"])] = int(item["level"])
    return mapping, invalid_targets
