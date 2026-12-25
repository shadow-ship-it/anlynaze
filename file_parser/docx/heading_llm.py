from __future__ import annotations

import json
from typing import Any, Dict, List

from ..models import PassResult
from ..passes import PassContext
from .cache import JsonCache
from .heading_response import (
    _cache_key,
    _field_payload,
    _ModelResponseError,
    _normalize_cached,
    _parse_llm_response,
)
from .heading_targets import skip_target

_BATCH_SIZE = 20
_LLM_PROMPT = (
    "你是文档结构分析助手。请判断每个候选段落是否为标题，并给出标题层级（1~9）。\n"
    "只依据给定的段落文本与格式元数据判断，不要改写或生成正文。\n"
    "文档现有标题层级画像：{profile}\n"
    "目录提示（可能为空）：{toc_hint}\n"
    "候选段落：\n{candidates}\n"
    "仅输出一个 JSON 对象，不要输出 markdown 或额外说明，格式："
    '{{"results":[{{"id":"0","is_heading":true,"level":1}},'
    '{{"id":"1","is_heading":false}}]}}\n'
    "规则：is_heading=false 表示正文/非标题；is_heading=true 时 level 必须为 1~9 的整数。"
)


class HeadingLLMClassifier:
    """标题候选 LLM 批处理服务：缓存、预算控制、响应解析与结果回写。"""

    def __init__(
        self,
        ctx: PassContext,
        targets: List[Dict[str, Any]],
        *,
        profile: Dict[int, Dict[str, Any]],
        profile_sig: str,
        toc_levels: Dict[int, int],
        result: PassResult,
    ) -> None:
        self.ctx = ctx
        self.targets = targets
        self.profile = profile
        self.profile_sig = profile_sig
        self.toc_levels = toc_levels
        self.result = result
        self.cache = JsonCache(ctx.layout.assets_dir / "heading_cache.json")

    def run(self) -> None:
        pending = self._apply_cache_hits()
        if not pending:
            return
        client = self.ctx.model_client
        if client is None:
            for target in pending:
                self._skip(
                    target,
                    status="no_model_client",
                    reason="未配置模型客户端，无法进行标题判定",
                )
            return
        max_calls = self._max_calls()
        profile_text = (
            "；".join(
                f"{level}级样式={self.profile[level].get('style_id', '')}"
                for level in sorted(self.profile)
            )
            or "无"
        )
        used_calls = 0
        for start in range(0, len(pending), _BATCH_SIZE):
            batch = pending[start : start + _BATCH_SIZE]
            if used_calls >= max_calls:
                self._skip_batch(
                    batch,
                    status="budget_exhausted",
                    reason="标题判定模型调用预算已用尽",
                )
                continue
            prompt = self._build_prompt(batch, profile_text)
            self.result.model_calls.calls += 1
            used_calls += 1
            try:
                raw = client.complete_text(prompt)
            except Exception as exc:  # noqa: BLE001
                self.result.model_calls.failures += 1
                self._skip_batch(
                    batch,
                    status="model_failed",
                    reason=f"标题判定模型调用失败: {exc}",
                    note=True,
                )
                continue
            try:
                parsed = _parse_llm_response(raw)
            except _ModelResponseError as exc:
                self.result.model_calls.failures += 1
                self._skip_batch(
                    batch,
                    status="model_response_invalid",
                    reason=f"模型标题判定返回无效: {exc}",
                    note=True,
                )
                continue
            for target in batch:
                self._apply_parsed_item(target, parsed)
        self.cache.save()

    def _apply_cache_hits(self) -> List[Dict[str, Any]]:
        pending: List[Dict[str, Any]] = []
        for target in self.targets:
            record = target["record"]
            paragraph = target["paragraph"]
            key = _cache_key(paragraph.visible_text, self.profile_sig)
            cached = _normalize_cached(self.cache.get(key))
            if cached is not None:
                self.result.model_calls.cache_hits += 1
                record["cache_hit"] = True
                self._apply_result(target, cached)
                continue
            target["_cache_key"] = key
            pending.append(target)
        return pending

    def _max_calls(self) -> int:
        try:
            max_calls = int(getattr(self.ctx.config, "heading_max_calls", 50))
        except (TypeError, ValueError):
            max_calls = 50
        return max(0, max_calls)

    def _build_prompt(
        self, batch: List[Dict[str, Any]], profile_text: str
    ) -> str:
        payload = []
        for target in batch:
            paragraph = target["paragraph"]
            item = _field_payload(paragraph)
            item["id"] = str(paragraph.index)
            if paragraph.index in self.toc_levels:
                item["toc_level"] = self.toc_levels[paragraph.index]
            payload.append(item)
        return _LLM_PROMPT.format(
            profile=profile_text,
            toc_hint=(
                "目录仅作参考，若目录项无效则以段落本身为准"
                if self.toc_levels
                else "无"
            ),
            candidates=json.dumps(
                payload, ensure_ascii=False, separators=(",", ":")
            ),
        )

    def _apply_parsed_item(
        self, target: Dict[str, Any], parsed: Dict[str, Dict[str, Any]]
    ) -> None:
        paragraph = target["paragraph"]
        item = parsed.get(str(paragraph.index))
        if item is None:
            self._skip(
                target,
                status="model_response_invalid",
                reason="模型未返回该候选段落的判定",
            )
            return
        is_heading = item.get("is_heading")
        if is_heading is None:
            self._skip(
                target,
                status="model_response_invalid",
                reason="模型返回的 is_heading 非法",
            )
            return
        if not is_heading:
            normalized = {"is_heading": False, "level": None}
        else:
            level = item.get("level")
            if not isinstance(level, int) or not 1 <= level <= 9:
                self._skip(
                    target,
                    status="invalid_level",
                    reason=f"模型返回标题层级非法: {level!r}",
                )
                return
            normalized = {"is_heading": True, "level": level}
        self.cache.set(target["_cache_key"], normalized)
        self._apply_result(target, normalized)

    def _apply_result(
        self, target: Dict[str, Any], normalized: Dict[str, Any]
    ) -> None:
        record = target["record"]
        record["matched_by"] = "llm"
        if not normalized.get("is_heading"):
            self._skip(
                target,
                status="not_heading",
                reason="模型判定为非标题",
            )
            return
        level = int(normalized["level"])
        record["llm_level"] = level
        record["level"] = level

    def _skip(self, target: Dict[str, Any], *, status: str, reason: str) -> None:
        skip_target(target, self.result, status=status, reason=reason)

    def _skip_batch(
        self, batch: List[Dict[str, Any]], *, status: str, reason: str, note: bool = False
    ) -> None:
        if note:
            self.result.notes.append(reason)
        for target in batch:
            self._skip(target, status=status, reason=reason)
