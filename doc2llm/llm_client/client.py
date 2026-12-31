from __future__ import annotations

import base64
import json
import os
import re
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import urlparse

import httpx
from tenacity import Retrying, retry_if_exception, stop_after_attempt, wait_exponential

from doc2llm.config import Config
from doc2llm.exceptions import LLMCallError, LLMConfigError
from doc2llm.fsutil import atomic_write_text, prepare_dir, prepare_file
from doc2llm.llm_client.jiter_fallback import ensure_jiter_available
from doc2llm.llm_client.prompts import build_repair_prompt
from doc2llm.logger import get_logger

# Must run before the OpenAI SDK imports its streaming module, which does
# "from jiter import from_json" and fails when the native .pyd is blocked.
_JITER_NATIVE = ensure_jiter_available()

from openai import OpenAI  # noqa: E402

log = get_logger()
if not _JITER_NATIVE:
    log.warning(
        "jiter 原生扩展无法加载，已启用标准库 JSON 回退；"
        "非流式调用不受影响"
    )

_AUTH_ERROR_NAMES = {
    "AuthenticationError",
    "PermissionDeniedError",
    "NotFoundError",
}
_NON_RETRYABLE_NAMES = _AUTH_ERROR_NAMES | {"BadRequestError"}
_SAFE_NAME_RE = re.compile(r"[^\w.\-]+")
# DashScope-compatible endpoints read ``enable_thinking`` directly, while
# vLLM/SGLang deployments forward it through ``chat_template_kwargs``.
_THINKING_EXTRA_VARIANTS = (
    {"enable_thinking": False},
    {"chat_template_kwargs": {"enable_thinking": False}},
)


def _now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="milliseconds")


def _safe_name(value: str) -> str:
    return _SAFE_NAME_RE.sub("_", value).strip("_") or "item"


def _empty_usage() -> Dict[str, int]:
    return {
        "prompt_tokens": 0,
        "completion_tokens": 0,
        "total_tokens": 0,
    }


def _data_url(path: Path) -> str:
    suffix = path.suffix.lower()
    mime = "image/jpeg" if suffix in (".jpg", ".jpeg") else "image/png"
    payload = path.read_bytes()
    if len(payload) > 15 * 1024 * 1024:
        log.warning("图片超过 15MB，模型可能拒绝: {}", path.name)
    encoded = base64.b64encode(payload).decode("ascii")
    return f"data:{mime};base64,{encoded}"


def _json_mode_unsupported(exc: Exception) -> bool:
    message = str(exc).lower()
    if "response_format" not in message and "json_object" not in message:
        return False
    return any(
        keyword in message
        for keyword in (
            "unsupported",
            "not support",
            "unknown",
            "unrecognized",
            "invalid",
            "unexpected",
        )
    )


def _is_retryable(exc: Exception) -> bool:
    return type(exc).__name__ not in _NON_RETRYABLE_NAMES


def _thinking_unsupported(exc: Exception) -> bool:
    message = str(exc).lower()
    if not any(
            keyword in message
            for keyword in ("enable_thinking", "chat_template_kwargs", "extra_body")
    ):
        return False
    return any(
        keyword in message
        for keyword in (
            "unsupported",
            "not support",
            "unknown",
            "unrecognized",
            "invalid",
            "unexpected",
            "extra",
        )
    )


def _explicit_proxy(base_url: Optional[str]) -> Optional[str]:
    host = urlparse(base_url or "https://api.openai.com/v1").hostname or ""
    if host in ("localhost", "127.0.0.1", "::1"):
        return None
    return (
            os.getenv("HTTPS_PROXY")
            or os.getenv("https_proxy")
            or os.getenv("ALL_PROXY")
            or os.getenv("all_proxy")
            or None
    )


def _make_openai_client(cfg: Config) -> OpenAI:
    kwargs = {
        "api_key": cfg.api_key,
        "base_url": cfg.base_url or None,
        "timeout": cfg.timeout,
        "max_retries": 0,
    }
    try:
        return OpenAI(**kwargs)
    except httpx.InvalidURL as exc:
        # Some NO_PROXY values (e.g. "[::1]") break httpx's environment proxy
        # parsing. Fall back to an explicit proxy so the call can still run.
        log.warning("系统代理环境变量与 httpx 不兼容，改用显式代理配置: {}", exc)
        http_client = httpx.Client(
            proxy=_explicit_proxy(cfg.base_url),
            timeout=cfg.timeout,
            trust_env=False,
        )
        return OpenAI(http_client=http_client, **kwargs)


class LLMClient:
    """OpenAI-compatible multimodal client with retries and JSON mode fallback."""

    def __init__(self, cfg: Config) -> None:
        self.cfg = cfg
        self.run_dir = cfg.safe_run_dir()
        if cfg.thinking_disabled:
            log.info("已对模型 {} 关闭思考模式（enable_thinking=false）", cfg.model)
        self._json_mode = True
        self._client = _make_openai_client(cfg)
        self._usage_lock = threading.Lock()
        self._usage = {
            "calls": 0,
            "attempts": 0,
            "prompt_tokens": 0,
            "completion_tokens": 0,
            "total_tokens": 0,
        }
        self._timing = {
            "calls": 0,
            "failures": 0,
            "duration_seconds": 0.0,
            "by_kind": {},
            "by_page": {},
            "by_image": {},
        }
        self._metrics_lock = threading.Lock()
        self._prompt_lock = threading.Lock()
        self._prompt_index = 0

    def extract_page(
            self,
            prompt: str,
            image_paths: List[Path],
            *,
            page_no: Optional[int] = None,
    ) -> str:
        content: List[dict] = [{"type": "text", "text": prompt}]
        for path in image_paths:
            content.append(
                {"type": "image_url", "image_url": {"url": _data_url(path)}}
            )
        messages = [{"role": "user", "content": content}]
        return self._chat(
            messages,
            kind="page",
            page_no=page_no,
            prompt_text=prompt,
            image_paths=image_paths,
        )

    def extract_pages(
            self,
            prompt: str,
            image_paths: List[Path],
            *,
            page_nos: Optional[List[int]] = None,
    ) -> str:
        content: List[dict] = [{"type": "text", "text": prompt}]
        for path in image_paths:
            content.append(
                {"type": "image_url", "image_url": {"url": _data_url(path)}}
            )
        messages = [{"role": "user", "content": content}]
        log.debug("批量提取页面: {}", page_nos or len(image_paths))
        return self._chat(
            messages,
            kind="page_batch",
            prompt_text=prompt,
            image_paths=image_paths,
            max_tokens=self._batch_max_tokens(len(image_paths)),
        )

    def _batch_max_tokens(self, page_count: int) -> Optional[int]:
        if self.cfg.max_tokens is None:
            return None
        scaled = min(32768, max(self.cfg.max_tokens, 3072 * page_count))
        if scaled != self.cfg.max_tokens:
            log.info(
                "批量 {} 页，单次输出上限从 {} 提高到 {}",
                page_count,
                self.cfg.max_tokens,
                scaled,
            )
        return scaled

    def summarize_figure(
            self,
            prompt: str,
            image_path: Path,
            *,
            page_no: Optional[int] = None,
            image_id: Optional[str] = None,
    ) -> str:
        content = [
            {"type": "text", "text": prompt},
            {"type": "image_url", "image_url": {"url": _data_url(image_path)}},
        ]
        return self._chat(
            [{"role": "user", "content": content}],
            kind="figure",
            page_no=page_no,
            image_id=image_id,
            prompt_text=prompt,
            image_paths=[image_path],
        )

    def complete_text(
            self,
            prompt: str,
            *,
            image_id: Optional[str] = None,
    ) -> str:
        return self._chat(
            [{"role": "user", "content": prompt}],
            kind="text",
            image_id=image_id,
            prompt_text=prompt,
            image_paths=[],
        )

    def extract_table(
            self,
            prompt: str,
            image_path: Path,
            *,
            page_no: Optional[int] = None,
    ) -> str:
        content = [
            {"type": "text", "text": prompt},
            {"type": "image_url", "image_url": {"url": _data_url(image_path)}},
        ]
        return self._chat(
            [{"role": "user", "content": content}],
            kind="table",
            page_no=page_no,
            prompt_text=prompt,
            image_paths=[image_path],
        )

    def repair_json(
            self, raw: str, error: str, *, page_no: Optional[int] = None
    ) -> str:
        prompt = build_repair_prompt(raw, error)
        return self._chat(
            [{"role": "user", "content": prompt}],
            kind="repair",
            page_no=page_no,
            prompt_text=prompt,
            image_paths=[],
        )

    def _chat(
            self,
            messages: List[dict],
            *,
            kind: str,
            page_no: Optional[int] = None,
            image_id: Optional[str] = None,
            prompt_text: Optional[str] = None,
            image_paths: Optional[List[Path]] = None,
            max_tokens: Optional[int] = None,
    ) -> str:
        self._record_usage("calls", 1)
        self._write_prompt(kind, page_no, image_id, prompt_text or "", image_paths)

        started_at = _now_iso()
        started = time.perf_counter()
        attempt_durations: List[float] = []
        usage = _empty_usage()
        status = "failed"
        error: Optional[str] = None
        try:
            try:
                response = self._call_with_retry(
                    messages, attempt_durations, max_tokens
                )
            except (LLMConfigError, LLMCallError):
                raise
            except Exception as exc:
                error_name = type(exc).__name__
                if error_name in _AUTH_ERROR_NAMES:
                    raise LLMConfigError(
                        f"模型鉴权或地址错误（{error_name}）：{exc}"
                    ) from exc
                raise LLMCallError(f"模型调用失败（{error_name}）：{exc}") from exc

            usage = self._log_usage(response)
            text = self._content_of(response)
            if not text.strip():
                raise LLMCallError("模型返回内容为空")
            status = "ok"
            return text
        except Exception as exc:
            error = f"{type(exc).__name__}: {exc}"
            raise
        finally:
            self._record_call(
                kind=kind,
                page_no=page_no,
                image_id=image_id,
                started_at=started_at,
                duration=time.perf_counter() - started,
                attempt_durations=attempt_durations,
                prompt_chars=len(prompt_text or ""),
                image_count=len(image_paths or []),
                usage=usage,
                status=status,
                error=error,
            )

    def _call_with_retry(
            self,
            messages: List[dict],
            attempt_durations: List[float],
            max_tokens: Optional[int] = None,
    ):
        retryer = Retrying(
            stop=stop_after_attempt(self.cfg.retries),
            wait=wait_exponential(multiplier=1, min=1, max=15),
            retry=retry_if_exception(_is_retryable),
            reraise=True,
        )
        for attempt in retryer:
            with attempt:
                self._record_usage("attempts", 1)
                started = time.perf_counter()
                try:
                    return self._create(messages, max_tokens)
                finally:
                    attempt_durations.append(time.perf_counter() - started)
        raise LLMCallError("模型调用失败：重试耗尽")

    def _create(
            self, messages: List[dict], max_tokens: Optional[int] = None
    ):
        kwargs = {
            "model": self.cfg.model,
            "messages": messages,
            "temperature": 0,
        }
        effective_max_tokens = (
            max_tokens if max_tokens is not None else self.cfg.max_tokens
        )
        if effective_max_tokens:
            kwargs["max_tokens"] = effective_max_tokens

        extras: List[Optional[dict]] = []
        if self.cfg.thinking_disabled:
            extras.extend(dict(item) for item in _THINKING_EXTRA_VARIANTS)
        extras.append(None)

        last_exc: Optional[Exception] = None
        for extra in extras:
            call_kwargs = dict(kwargs)
            if extra is not None:
                call_kwargs["extra_body"] = extra
            try:
                response = self._create_with_json_mode(call_kwargs)
            except Exception as exc:
                last_exc = exc
                if extra is not None and _thinking_unsupported(exc):
                    log.warning(
                        "服务端不接受思考开关 {}，改用其他参数形式", extra
                    )
                    continue
                raise
            if extra is not None and self._reasoning_only(response):
                log.warning(
                    "服务端忽略了思考开关 {}，仅返回 reasoning_content，改用其他参数形式",
                    extra,
                )
                continue
            return response
        if last_exc is not None:
            raise last_exc
        raise LLMCallError("模型调用失败：未执行任何请求")

    @staticmethod
    def _reasoning_only(response) -> bool:
        choices = getattr(response, "choices", None) or []
        if not choices:
            return False
        message = getattr(choices[0], "message", None)
        content = getattr(message, "content", None)
        has_content = (
            bool(content.strip()) if isinstance(content, str) else bool(content)
        )
        return bool(getattr(message, "reasoning_content", None)) and not has_content

    def _create_with_json_mode(self, kwargs: dict):
        if self._json_mode:
            try:
                return self._client.chat.completions.create(
                    response_format={"type": "json_object"}, **kwargs,
                    extra_body={
                        "chat_template_kwargs": {"enable_thinking": False},
                        "repetition_penalty": 1.15
                    }
                )
            except Exception as exc:
                if _json_mode_unsupported(exc):
                    self._json_mode = False
                    log.warning(
                        "模型不支持 response_format=json_object，后续改用纯文本 JSON 输出"
                    )
                    return self._client.chat.completions.create(**kwargs)
                raise
        return self._client.chat.completions.create(**kwargs)

    @staticmethod
    def _content_of(response) -> str:
        choices = getattr(response, "choices", None) or []
        if not choices:
            raise LLMCallError("模型响应中没有 choices")
        message = getattr(choices[0], "message", None)
        content = getattr(message, "content", None)
        reasoning = getattr(message, "reasoning_content", None)
        if not content and reasoning:
            raise LLMCallError(
                "模型只返回了 reasoning_content（思考内容），没有最终答案；"
                "请关闭思考模式（--no-enable-thinking）或提高 --max-tokens"
            )
        if isinstance(content, str):
            return content
        if isinstance(content, list):
            parts = []
            for item in content:
                if isinstance(item, dict):
                    parts.append(item.get("text") or "")
                else:
                    parts.append(getattr(item, "text", "") or "")
            return "".join(parts)
        raise LLMCallError("模型响应内容为空")

    def _log_usage(self, response) -> Dict[str, int]:
        usage = getattr(response, "usage", None)
        if usage is None:
            return _empty_usage()
        prompt_tokens = int(getattr(usage, "prompt_tokens", 0) or 0)
        completion_tokens = int(getattr(usage, "completion_tokens", 0) or 0)
        total_tokens = int(getattr(usage, "total_tokens", 0) or 0)
        with self._usage_lock:
            self._usage["prompt_tokens"] += prompt_tokens
            self._usage["completion_tokens"] += completion_tokens
            self._usage["total_tokens"] += total_tokens
        log.debug(
            "tokens: prompt={} completion={} total={}",
            prompt_tokens,
            completion_tokens,
            total_tokens,
        )
        return {
            "prompt_tokens": prompt_tokens,
            "completion_tokens": completion_tokens,
            "total_tokens": total_tokens,
        }

    def _record_usage(self, name: str, amount: int) -> None:
        with self._usage_lock:
            self._usage[name] += amount

    def _record_call(
            self,
            *,
            kind: str,
            page_no: Optional[int],
            image_id: Optional[str],
            started_at: str,
            duration: float,
            attempt_durations: List[float],
            prompt_chars: int,
            image_count: int,
            usage: Dict[str, int],
            status: str,
            error: Optional[str],
    ) -> None:
        with self._usage_lock:
            self._timing["calls"] += 1
            self._timing["duration_seconds"] += duration
            if status != "ok":
                self._timing["failures"] += 1
            self._accumulate_timing(self._timing["by_kind"], kind, duration, status)
            if page_no is not None:
                self._accumulate_timing(
                    self._timing["by_page"], str(page_no), duration, status
                )
            if image_id:
                self._accumulate_timing(
                    self._timing["by_image"], image_id, duration, status
                )

        if not self.cfg.llm_call_metrics:
            return

        record = {
            "started_at": started_at,
            "finished_at": _now_iso(),
            "kind": kind,
            "page": page_no,
            "image_id": image_id,
            "model": self.cfg.model,
            "status": status,
            "error": error,
            "duration_seconds": round(duration, 3),
            "attempts": len(attempt_durations),
            "attempt_durations_seconds": [
                round(value, 3) for value in attempt_durations
            ],
            "prompt_chars": prompt_chars,
            "image_count": image_count,
            **usage,
        }
        line = json.dumps(record, ensure_ascii=False)
        try:
            path = prepare_file(self.run_dir / "llm_calls.jsonl", self.run_dir)
            with self._metrics_lock:
                with path.open("a", encoding="utf-8") as handle:
                    handle.write(line + "\n")
        except OSError as exc:
            log.warning("写入 LLM 调用指标失败: {}", exc)

    @staticmethod
    def _accumulate_timing(
            bucket: Dict[str, dict], key: str, duration: float, status: str
    ) -> None:
        entry = bucket.setdefault(
            key, {"calls": 0, "failures": 0, "duration_seconds": 0.0}
        )
        entry["calls"] += 1
        entry["duration_seconds"] += duration
        if status != "ok":
            entry["failures"] += 1

    def _write_prompt(
            self,
            kind: str,
            page_no: Optional[int],
            image_id: Optional[str],
            prompt: str,
            image_paths: Optional[List[Path]],
    ) -> None:
        if not self.cfg.log_llm_prompts:
            return
        try:
            prompts_dir = prepare_dir(self.run_dir / "prompts", self.run_dir)
            with self._prompt_lock:
                self._prompt_index += 1
                index = self._prompt_index

            parts = [f"{index:04d}", datetime.now().strftime("%Y%m%d-%H%M%S")]
            if page_no is not None:
                parts.append(f"p{page_no}")
            parts.append(_safe_name(kind))
            if image_id:
                parts.append(_safe_name(image_id))
            path = prompts_dir / ("-".join(parts) + ".txt")
            lines = [
                f"# generated_at: {_now_iso()}",
                f"# kind: {kind}",
                f"# page: {page_no if page_no is not None else '-'}",
                f"# image_id: {image_id or '-'}",
                f"# model: {self.cfg.model}",
                f"# prompt_chars: {len(prompt)}",
                "# images:",
            ]
            if image_paths:
                for image_path in image_paths:
                    try:
                        size = f"{image_path.stat().st_size} bytes"
                    except OSError:
                        size = "size unknown"
                    lines.append(f"#   {image_path} ({size})")
            else:
                lines.append("#   (none)")
            lines.extend(["", prompt, ""])
            atomic_write_text(path, "\n".join(lines), prompts_dir)
        except OSError as exc:
            log.warning("写入 LLM 提示词失败: {}", exc)

    def usage_snapshot(self) -> dict:
        with self._usage_lock:
            data = dict(self._usage)
            timing = {
                "calls": self._timing["calls"],
                "failures": self._timing["failures"],
                "duration_seconds": self._timing["duration_seconds"],
                "by_kind": self._snapshot_buckets(self._timing["by_kind"]),
                "by_page": self._snapshot_buckets(self._timing["by_page"]),
                "by_image": self._snapshot_buckets(self._timing["by_image"]),
            }
        data["retries"] = max(0, data["attempts"] - data["calls"])
        total_duration = timing["duration_seconds"]
        data["failures"] = timing["failures"]
        data["total_duration_seconds"] = round(total_duration, 3)
        data["average_duration_seconds"] = (
            round(total_duration / timing["calls"], 3) if timing["calls"] else 0.0
        )
        data["by_kind"] = timing["by_kind"]
        data["by_page"] = timing["by_page"]
        data["by_image"] = timing["by_image"]
        return data

    @staticmethod
    def _snapshot_buckets(buckets: Dict[str, dict]) -> Dict[str, dict]:
        return {
            key: {
                "calls": entry["calls"],
                "failures": entry["failures"],
                "duration_seconds": round(entry["duration_seconds"], 3),
                "average_duration_seconds": (
                    round(entry["duration_seconds"] / entry["calls"], 3)
                    if entry["calls"]
                    else 0.0
                ),
            }
            for key, entry in sorted(buckets.items())
        }
