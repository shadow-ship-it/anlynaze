from __future__ import annotations

import re
from collections import Counter, defaultdict, deque
from dataclasses import replace
from typing import Deque, Dict, List, Optional, Sequence, Tuple

from .models import ElementRecord

_ID_RE = re.compile(r"^el-(\d+)$")


def _max_seq(previous: Sequence[ElementRecord]) -> int:
    largest = 0
    for record in previous:
        match = _ID_RE.match(record.element_id or "")
        if match:
            largest = max(largest, int(match.group(1)))
    return largest


def inherit_element_ids(
    current: Sequence[ElementRecord],
    previous: Sequence[ElementRecord],
    *,
    new_origin: str,
) -> Tuple[List[ElementRecord], int]:
    """为当前版本元素分配 element_id。

    - w14:paraId 仅在存在、全文唯一且指纹一致时作为辅助命中；
    - 其余按 (kind, fingerprint) FIFO 继承上一版 element_id；
    - 未匹配到的元素分配新 id，origin/pass_name 标记为当前趟；
    - 不伪造 paraId。
    """
    seq = _max_seq(previous)
    prev_matched = [False] * len(previous)
    match_for_current: List[Optional[int]] = [None] * len(current)

    prev_para_counts = Counter(
        item.para_id for item in previous if item.para_id
    )
    curr_para_counts = Counter(
        item.para_id for item in current if item.para_id
    )
    prev_by_para: Dict[str, int] = {}
    for index, item in enumerate(previous):
        if item.para_id and prev_para_counts[item.para_id] == 1:
            prev_by_para[item.para_id] = index

    for c_index, item in enumerate(current):
        if not item.para_id or curr_para_counts.get(item.para_id) != 1:
            continue
        p_index = prev_by_para.get(item.para_id)
        if p_index is None or prev_matched[p_index]:
            continue
        prev_item = previous[p_index]
        if (
            prev_item.fingerprint == item.fingerprint
            and prev_item.kind == item.kind
        ):
            match_for_current[c_index] = p_index
            prev_matched[p_index] = True

    queues: Dict[Tuple[str, str], Deque[int]] = defaultdict(deque)
    for p_index, item in enumerate(previous):
        if prev_matched[p_index] or not item.element_id:
            continue
        queues[(item.kind, item.fingerprint)].append(p_index)

    for c_index, item in enumerate(current):
        if match_for_current[c_index] is not None:
            continue
        queue = queues.get((item.kind, item.fingerprint))
        if queue:
            p_index = queue.popleft()
            match_for_current[c_index] = p_index
            prev_matched[p_index] = True

    result: List[ElementRecord] = []
    for c_index, item in enumerate(current):
        p_index = match_for_current[c_index]
        if p_index is not None:
            prev_item = previous[p_index]
            record = replace(
                item,
                element_id=prev_item.element_id,
                origin=prev_item.origin or new_origin,
                pass_name=prev_item.pass_name,
            )
        else:
            seq += 1
            record = replace(
                item,
                element_id=f"el-{seq:06d}",
                origin=new_origin,
                pass_name="" if new_origin == "v0" else new_origin,
            )
        result.append(record)
    return result, seq


def assign_baseline_ids(
    records: Sequence[ElementRecord],
) -> Tuple[List[ElementRecord], int]:
    return inherit_element_ids(records, [], new_origin="v0")
