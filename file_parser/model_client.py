from __future__ import annotations

from pathlib import Path
from typing import Any, Optional

from .errors import ConfigError, FileParserError
from .protocols import ModelClient


class Doc2LLMModelClient:
    """把 doc2llm.llm_client.LLMClient 适配为 file_parser.ModelClient。"""

    def __init__(self, llm_client: Any) -> None:
        self._client = llm_client

    @property
    def llm_client(self) -> Any:
        return self._client

    def analyze_image(self, image_path: Path, prompt: str) -> str:
        return self._client.summarize_figure(prompt, Path(image_path))

    def complete_text(self, prompt: str) -> str:
        return self._client.complete_text(prompt)


def create_doc2llm_model_client(
    *,
    source_path: Optional[Path] = None,
    workdir: Optional[Path] = None,
    model: Optional[str] = None,
    base_url: Optional[str] = None,
    api_key: Optional[str] = None,
    env_file: Optional[Path] = None,
    load_env: bool = True,
    required: bool = False,
    timeout: Optional[float] = None,
    retries: Optional[int] = None,
    max_tokens: Optional[int] = None,
    enable_thinking: Optional[bool] = None,
) -> Optional[Doc2LLMModelClient]:
    """按 doc2llm 环境变量/配置构造只读复用的模型客户端。"""
    try:
        from doc2llm.config import (
            Config,
            env_float,
            env_int,
            env_optional_bool,
            env_optional_int,
            env_str,
            load_env_file,
        )
    except Exception as exc:  # pragma: no cover - optional dependency boundary
        if required:
            raise FileParserError(f"无法加载 doc2llm 模型配置: {exc}") from exc
        return None

    if load_env:
        try:
            loaded = load_env_file(
                Path(env_file).expanduser() if env_file is not None else None
            )
        except Exception as exc:
            raise ConfigError(f"加载模型环境配置失败: {exc}") from exc
        if env_file is not None and loaded is None:
            raise ConfigError(f"环境配置文件不存在: {env_file}")

    resolved_model = (model or env_str("MODEL", "") or "").strip()
    resolved_key = api_key if api_key is not None else env_str("API_KEY")
    if not resolved_model or not resolved_key:
        if required:
            raise ConfigError(
                "缺少模型配置：请传 --model/--api-key 或设置 "
                "DOC2LLM_MODEL/DOC2LLM_API_KEY"
            )
        return None
    resolved_base = base_url if base_url is not None else env_str("BASE_URL")
    resolved_timeout = (
        float(timeout) if timeout is not None else env_float("TIMEOUT", 120.0)
    )
    resolved_retries = (
        int(retries) if retries is not None else env_int("RETRIES", 3)
    )
    resolved_max_tokens = (
        max_tokens if max_tokens is not None else env_optional_int("MAX_TOKENS")
    )
    resolved_thinking = (
        enable_thinking
        if enable_thinking is not None
        else env_optional_bool("ENABLE_THINKING")
    )
    run_workdir = Path(workdir).expanduser() if workdir is not None else (
        Path.cwd() / ".file_parser_llm"
    )
    try:
        cfg = Config(
            pdf_path=Path(source_path) if source_path else Path("document.docx"),
            workdir=run_workdir,
            model=resolved_model,
            base_url=resolved_base,
            api_key=resolved_key,
            timeout=resolved_timeout,
            retries=resolved_retries,
            max_tokens=resolved_max_tokens,
            enable_thinking=resolved_thinking,
        )
        from doc2llm.llm_client.client import LLMClient

        return Doc2LLMModelClient(LLMClient(cfg))
    except Exception as exc:
        if isinstance(exc, FileParserError):
            raise
        raise ConfigError(f"初始化模型客户端失败: {exc}") from exc


def is_model_client(value: Any) -> bool:
    return isinstance(value, ModelClient)
