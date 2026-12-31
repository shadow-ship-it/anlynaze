from __future__ import annotations

import hashlib
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping, Optional

from doc2llm.fsutil import atomic_write_text, existing_file_within
from doc2llm.llm_client.parser import FigureSummary
from doc2llm.logger import get_logger
from doc2llm.schema import PageResult

log = get_logger()

CACHE_VERSION = 1


def _sha256_file(path: Path) -> str:
    hasher = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def _fingerprint_bytes(fingerprint: Mapping[str, Any]) -> bytes:
    return json.dumps(
        fingerprint,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
        default=str,
    ).encode("utf-8")


def page_cache_key(
    page_no: int,
    image_path: Path,
    fingerprint: Mapping[str, Any],
) -> str:
    hasher = hashlib.sha256()
    hasher.update(f"doc2llm-page-v{CACHE_VERSION}\0".encode("utf-8"))
    hasher.update(str(page_no).encode("utf-8"))
    hasher.update(b"\0")
    hasher.update(_sha256_file(image_path).encode("ascii"))
    hasher.update(b"\0")
    hasher.update(_fingerprint_bytes(fingerprint))
    return hasher.hexdigest()


def summary_cache_key(
    image_digest: str,
    fingerprint: Mapping[str, Any],
) -> str:
    hasher = hashlib.sha256()
    hasher.update(f"doc2llm-summary-v{CACHE_VERSION}\0".encode("utf-8"))
    hasher.update(image_digest.encode("ascii"))
    hasher.update(b"\0")
    hasher.update(_fingerprint_bytes(fingerprint))
    return hasher.hexdigest()


def _atomic_write_json(path: Path, payload: dict, root: Path) -> None:
    atomic_write_text(
        path,
        json.dumps(payload, ensure_ascii=False, indent=2),
        root,
    )


def _read_json(path: Path) -> Optional[dict]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError, RecursionError) as exc:
        log.warning("缓存文件无法读取，将忽略: {}（{}）", path, exc)
        return None
    if not isinstance(payload, dict):
        log.warning("缓存文件格式非法，将忽略: {}", path)
        return None
    if payload.get("cache_version") != CACHE_VERSION:
        log.info("缓存版本不匹配，忽略: {}", path)
        return None
    return payload


class PageCache:
    """Persist validated page IR keyed by render bytes and extraction settings."""

    def __init__(self, root: Path) -> None:
        self.root = Path(root).expanduser().resolve(strict=False)

    def path_for(self, key: str) -> Path:
        return self.root / f"{key}.json"

    def get(self, key: str) -> Optional[PageResult]:
        path = existing_file_within(self.path_for(key), self.root)
        if path is None:
            return None
        payload = _read_json(path)
        if payload is None:
            return None
        raw_page = payload.get("page")
        if not isinstance(raw_page, dict):
            log.warning("页面缓存缺少 page 对象，将忽略: {}", path)
            return None
        try:
            return PageResult.model_validate(raw_page)
        except (ValueError, RecursionError) as exc:
            log.warning("页面缓存校验失败，将忽略: {}（{}）", path, exc)
            return None

    def put(
        self,
        key: str,
        page: PageResult,
        fingerprint: Optional[Mapping[str, Any]] = None,
    ) -> bool:
        payload = {
            "cache_version": CACHE_VERSION,
            "key": key,
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fingerprint": dict(fingerprint or {}),
            "page": page.model_dump(mode="json", exclude_none=True),
        }
        try:
            _atomic_write_json(self.path_for(key), payload, self.root)
        except OSError as exc:
            log.warning("页面缓存写入失败: {}（{}）", key, exc)
            return False
        return True


class SummaryCache:
    """Persist figure summaries keyed by cropped image hash and model settings."""

    def __init__(self, root: Path) -> None:
        self.root = Path(root).expanduser().resolve(strict=False)

    def path_for(self, key: str) -> Path:
        return self.root / f"{key}.json"

    def get(self, key: str) -> Optional[FigureSummary]:
        path = existing_file_within(self.path_for(key), self.root)
        if path is None:
            return None
        payload = _read_json(path)
        if payload is None:
            return None
        summary = str(payload.get("summary") or "").strip()
        if not summary:
            log.warning("图片摘要缓存缺少 summary，将忽略: {}", path)
            return None
        return FigureSummary(
            image_id=str(payload.get("image_id") or ""),
            caption=str(payload.get("caption") or "").strip(),
            summary=summary,
            ocr_text=str(payload.get("ocr_text") or "").strip(),
        )

    def put(
        self,
        key: str,
        image_digest: str,
        summary: FigureSummary,
        fingerprint: Optional[Mapping[str, Any]] = None,
    ) -> bool:
        payload = {
            "cache_version": CACHE_VERSION,
            "key": key,
            "image_digest": image_digest,
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "fingerprint": dict(fingerprint or {}),
            "image_id": summary.image_id,
            "caption": summary.caption,
            "summary": summary.summary,
            "ocr_text": summary.ocr_text,
        }
        try:
            _atomic_write_json(self.path_for(key), payload, self.root)
        except OSError as exc:
            log.warning("图片摘要缓存写入失败: {}（{}）", key, exc)
            return False
        return True