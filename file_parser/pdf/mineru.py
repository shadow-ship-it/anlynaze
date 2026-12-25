from __future__ import annotations

import hashlib
import io
import json
import logging
import os
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pymupdf

from .config import PdfSolverConfig
from .gates import BASELINE_VERSION

logger = logging.getLogger(__name__)

MINERU_CACHE_VERSION = "mineru-cache-v2"
_POLL_INTERVAL_SECONDS = 2.0
_RETRYABLE_HTTP_STATUS = {408, 429, 500, 502, 503, 504}
_TERMINAL_TASK_STATUSES = {"completed", "partial", "failed", "canceled"}
_SKIP_MIDDLE_TYPES = {
    "header",
    "footer",
    "page_number",
    "aside_text",
    "page_footnote",
}


class MineruError(Exception):
    """MinerU 客户端或响应格式错误。"""


class MineruUnavailable(MineruError):
    """MinerU 服务不可达、超时或返回可重试的非 2xx。"""


def _json_bytes(payload: Any) -> bytes:
    return json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")


def build_b_pages_subpdf(
    source: Path,
    b_pages: Sequence[int],
    output_path: Path,
) -> Tuple[Path, List[Dict[str, int]]]:
    """Create a sub-PDF containing only the requested B pages in order."""
    pages = [int(page) for page in b_pages]
    if not pages:
        raise MineruError("没有 B 类页，无法构造 MinerU 子 PDF")
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    src = pymupdf.open(str(Path(source)))
    sub = pymupdf.open()
    page_map: List[Dict[str, int]] = []
    try:
        for sub_index, original_page in enumerate(pages, start=1):
            if original_page < 1 or original_page > src.page_count:
                raise MineruError(f"B 类页页码越界: {original_page}")
            sub.insert_pdf(
                src, from_page=original_page - 1, to_page=original_page - 1
            )
            page_map.append(
                {
                    "sub_page": sub_index,
                    "original_page": original_page,
                }
            )
        sub.save(str(output_path))
    finally:
        sub.close()
        src.close()
    return output_path, page_map


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def mineru_fingerprint(
    config: PdfSolverConfig,
    source_pdf: Path,
    page_map: Sequence[Dict[str, int]],
) -> Dict[str, Any]:
    """Cache fingerprint for M results; version/model are pinned by config."""
    return {
        "cache_version": MINERU_CACHE_VERSION,
        "baseline_version": BASELINE_VERSION,
        "mineru_version": str(
            getattr(config, "pdf_baseline_mineru_version", "") or "unknown"
        ),
        "mineru_model": str(
            getattr(config, "pdf_baseline_mineru_model", "") or "unknown"
        ),
        "endpoint": str(getattr(config, "pdf_baseline_mineru_url", "") or ""),
        "source_pdf_sha256": _sha256_file(Path(source_pdf)),
        "page_map": [
            {
                "sub_page": int(item["sub_page"]),
                "original_page": int(item["original_page"]),
            }
            for item in page_map
        ],
    }


def mineru_cache_key(fingerprint: Dict[str, Any]) -> str:
    return hashlib.sha256(_json_bytes(fingerprint)).hexdigest()


def load_mineru_cache(
    cache_root: Path, key: str
) -> Optional[Dict[str, Any]]:
    path = Path(cache_root) / f"{key}.json"
    if not path.is_file():
        return None
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(payload, dict) or payload.get("key") != key:
        return None
    response = payload.get("response")
    if not isinstance(response, dict):
        return None
    return response


def write_mineru_cache(
    cache_root: Path,
    key: str,
    fingerprint: Dict[str, Any],
    response: Dict[str, Any],
) -> None:
    cache_root = Path(cache_root)
    cache_root.mkdir(parents=True, exist_ok=True)
    path = cache_root / f"{key}.json"
    payload = {
        "cache_version": MINERU_CACHE_VERSION,
        "key": key,
        "created_at": int(time.time()),
        "fingerprint": dict(fingerprint),
        "response": response,
    }
    tmp = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2, default=str),
            encoding="utf-8",
        )
        tmp.replace(path)
    except OSError:
        try:
            tmp.unlink()
        except OSError:
            pass


def _tasks_endpoint(url: str) -> str:
    base = str(url or "").strip().rstrip("/")
    if not base:
        return ""
    if base.endswith("/v1/tasks"):
        return base
    if base.endswith("/v1"):
        return base + "/tasks"
    return base + "/v1/tasks"


def _resolve_url(base: str, link: str) -> str:
    return urllib.parse.urljoin(base.rstrip("/") + "/", str(link or ""))


def _http_origin(url: str) -> Tuple[str, str, Optional[int]]:
    parsed = urllib.parse.urlparse(str(url or "").strip())
    scheme = parsed.scheme.lower()
    try:
        port = parsed.port
    except ValueError:
        port = None
    if port is None and scheme in ("http", "https"):
        port = 443 if scheme == "https" else 80
    return scheme, (parsed.hostname or "").lower(), port


def _span_text(value: Any) -> str:
    if isinstance(value, str):
        return value
    if isinstance(value, list):
        return "".join(_span_text(item) for item in value)
    if isinstance(value, dict):
        inner = value.get("content")
        if isinstance(inner, (str, list, dict)):
            return _span_text(inner)
        text = value.get("text")
        if isinstance(text, str):
            return text
    return ""


def _valid_raw_bbox(value: Any) -> Optional[List[float]]:
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        return None
    try:
        return [float(v) for v in value]
    except (TypeError, ValueError):
        return None


def _int_or(value: Any, default: int) -> int:
    if isinstance(value, bool):
        return default
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _convert_middle_block(raw: Dict[str, Any], fallback_index: int) -> Optional[Dict[str, Any]]:
    m_type = str(raw.get("type") or "").strip().lower()
    if m_type in _SKIP_MIDDLE_TYPES:
        return None
    out: Dict[str, Any] = {
        "type": "",
        "m_type": m_type,
        "id": str(raw.get("index")) if raw.get("index") is not None else str(fallback_index),
    }
    bbox = _valid_raw_bbox(raw.get("bbox"))
    if bbox is not None:
        out["bbox"] = bbox
    if "continues_prev" in raw:
        out["continues_prev"] = bool(raw.get("continues_prev"))

    children = raw.get("content") if isinstance(raw.get("content"), list) else []

    if m_type in ("doc_title", "paragraph_title"):
        text = _span_text(raw.get("content")).strip()
        if not text:
            return None
        out["type"] = "heading"
        out["text"] = text
        out["level"] = _int_or(raw.get("level"), 1 if m_type == "doc_title" else 2)
        return out
    if m_type in ("text", "ref_text"):
        text = _span_text(raw.get("content")).strip()
        if not text:
            return None
        out["type"] = "paragraph"
        out["text"] = text
        return out
    if m_type == "list":
        items = []
        for child in children:
            if isinstance(child, dict):
                item_text = _span_text(child.get("content")).strip()
                if item_text:
                    items.append(item_text)
        if not items:
            return None
        out["type"] = "list"
        out["items"] = items
        return out
    if m_type == "table":
        html = ""
        captions: List[str] = []
        for child in children:
            if not isinstance(child, dict):
                continue
            child_type = str(child.get("type") or "").strip().lower()
            if child_type == "table_body":
                candidate = child.get("content")
                if isinstance(candidate, str) and "<table" in candidate.lower():
                    html = candidate.strip()
                    break
            elif child_type == "table_caption":
                cap = _span_text(child.get("content")).strip()
                if cap:
                    captions.append(cap)
        out["type"] = "table"
        out["html"] = html
        if captions:
            out["caption"] = " ".join(captions)
        return out
    if m_type in ("image", "chart"):
        captions = []
        body_bbox = None
        for child in children:
            if not isinstance(child, dict):
                continue
            child_type = str(child.get("type") or "").strip().lower()
            if child_type in ("image_caption", "chart_caption"):
                cap = _span_text(child.get("content")).strip()
                if cap:
                    captions.append(cap)
            elif child_type in ("image_body", "chart_body"):
                body_bbox = _valid_raw_bbox(child.get("bbox")) or body_bbox
        out["type"] = "figure"
        if body_bbox is not None:
            out["bbox"] = body_bbox
        if captions:
            out["caption"] = " ".join(captions)
        return out
    if m_type == "equation":
        latex = _span_text(raw.get("content")).strip()
        if not latex:
            return None
        out["type"] = "formula"
        out["latex"] = latex
        return out
    if m_type == "code":
        parts: List[str] = []
        for child in children:
            if not isinstance(child, dict):
                continue
            child_type = str(child.get("type") or "").strip().lower()
            if child_type in ("code_body", "algorithm_body"):
                part = _span_text(child.get("content")).strip()
                if part:
                    parts.append(part)
        if not parts:
            return None
        out["type"] = "paragraph"
        out["text"] = "\n".join(parts)
        return out
    if m_type == "index":
        lines = []
        for child in children:
            if isinstance(child, dict):
                line = _span_text(child.get("content")).strip()
                if line:
                    lines.append(line)
        if not lines:
            return None
        out["type"] = "paragraph"
        out["text"] = "\n".join(lines)
        return out
    text = _span_text(raw.get("content")).strip()
    if not text:
        return None
    out["type"] = "paragraph"
    out["text"] = text
    return out


def middle_json_to_pages(middle_json: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Convert MinerU 4.3 middle_json pages/blocks to internal response pages."""
    if not isinstance(middle_json, dict):
        raise MineruError("middle_json 顶层不是 JSON 对象")
    raw_pages = middle_json.get("pages")
    if not isinstance(raw_pages, list):
        raw_pages = middle_json.get("pdf_info")
    if not isinstance(raw_pages, list):
        raise MineruError("middle_json 缺少 pages 数组")
    pages: List[Dict[str, Any]] = []
    for position, raw_page in enumerate(raw_pages):
        if not isinstance(raw_page, dict):
            continue
        sub_page = _int_or(raw_page.get("page_idx"), position) + 1
        raw_blocks = raw_page.get("blocks")
        blocks: List[Dict[str, Any]] = []
        if isinstance(raw_blocks, list):
            for index, raw_block in enumerate(raw_blocks):
                if not isinstance(raw_block, dict):
                    continue
                converted = _convert_middle_block(raw_block, index)
                if converted is not None:
                    blocks.append(converted)
        pages.append({"page": sub_page, "page_idx": sub_page - 1, "blocks": blocks})
    return pages


class MineruClient:
    """MinerU 4.3 /v1/tasks HTTP 客户端（仅标准库 urllib + zipfile）。"""

    def __init__(
        self,
        url: str,
        *,
        timeout: float = 120.0,
        retries: int = 1,
        raw_dir: Optional[Path] = None,
        tier: Optional[str] = None,
        api_key: str = "",
        save_zip: bool = False,
    ) -> None:
        self.url = str(url or "").strip()
        self.timeout = float(timeout)
        self.retries = max(0, int(retries))
        self.raw_dir = Path(raw_dir) if raw_dir is not None else None
        self.tier = str(tier or "").strip() or None
        self.api_key = str(api_key or "").strip()
        self.save_zip = bool(save_zip)
        self.last_raw_files: List[Dict[str, Any]] = []
        self._raw_records: Dict[Tuple[str, str], Dict[str, Any]] = {}
        self._last_task_raw: bytes = b""

    def _headers(self) -> Dict[str, str]:
        headers = {"Accept": "application/json"}
        if self.api_key:
            headers["Authorization"] = f"Bearer {self.api_key}"
        return headers

    def _remaining(self, deadline: float) -> float:
        return deadline - time.monotonic()

    def _http(
        self,
        method: str,
        url: str,
        *,
        data: Optional[bytes] = None,
        headers: Optional[Dict[str, str]] = None,
        deadline: float,
    ) -> bytes:
        remaining = self._remaining(deadline)
        if remaining <= 0:
            raise MineruUnavailable("MinerU 任务总超时预算已耗尽")
        if _http_origin(url) == _http_origin(self.url):
            merged = self._headers()
        else:
            merged = {"Accept": "application/json"}
        if headers:
            merged.update(headers)
        request = urllib.request.Request(
            url, data=data, method=method, headers=merged
        )
        try:
            with urllib.request.urlopen(
                request, timeout=max(1.0, remaining)
            ) as response:
                return response.read()
        except urllib.error.HTTPError as exc:
            try:
                detail = exc.read(500).decode("utf-8", errors="replace")
            except Exception:
                detail = str(exc.reason or "")
            message = f"MinerU HTTP {exc.code} ({method} {url}): {detail[:300]}"
            if exc.code in _RETRYABLE_HTTP_STATUS:
                raise MineruUnavailable(message) from exc
            raise MineruError(message) from exc
        except (urllib.error.URLError, OSError, TimeoutError) as exc:
            raise MineruUnavailable(
                f"MinerU 连接失败 ({method} {url}): {type(exc).__name__}: {exc}"
            ) from exc

    @staticmethod
    def _json_dict(raw: bytes, context: str) -> Dict[str, Any]:
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, ValueError) as exc:
            raise MineruError(f"{context} 返回非 JSON: {exc}") from exc
        if not isinstance(payload, dict):
            raise MineruError(f"{context} 返回顶层不是 JSON 对象")
        return payload

    def _best_effort_cancel(self, tasks_url: str, task_id: str) -> None:
        cancel_url = _resolve_url(tasks_url, task_id) + "/cancel"
        try:
            request = urllib.request.Request(
                cancel_url, data=b"", method="POST", headers=self._headers()
            )
            with urllib.request.urlopen(request, timeout=5.0):
                pass
        except Exception:
            pass

    def _create_task(
        self, tasks_url: str, pdf_bytes: bytes, filename: str, deadline: float
    ) -> Tuple[Dict[str, Any], str]:
        pure_name = Path(filename or "b_pages.pdf").name or "b_pages.pdf"
        if not pure_name.lower().endswith(".pdf"):
            pure_name += ".pdf"
        file_entry: Dict[str, Any] = {
            "file_name": pure_name,
            "bytes": len(pdf_bytes),
            "sha256sum": hashlib.sha256(pdf_bytes).hexdigest(),
        }
        payload: Dict[str, Any] = {
            "files": [file_entry],
            "output_formats": ["default"],
        }
        if self.tier:
            payload["tier"] = self.tier
        raw = self._http(
            "POST",
            tasks_url,
            data=_json_bytes(payload),
            headers={"Content-Type": "application/json"},
            deadline=deadline,
        )
        task = self._json_dict(raw, "MinerU 创建任务")
        self._last_task_raw = raw
        task_id = task.get("task_id")
        files = task.get("files")
        if not isinstance(task_id, str) or not task_id or not isinstance(files, list) or not files:
            raise MineruError("MinerU 创建任务响应缺少 task_id/files")
        if not isinstance(files[0], dict):
            raise MineruError("MinerU 创建任务响应 files[0] 格式错误")
        return task, task_id

    def _query_task(self, tasks_url: str, task_id: str, deadline: float) -> Tuple[Dict[str, Any], bytes]:
        url = _resolve_url(tasks_url, task_id)
        raw = self._http("GET", url, deadline=deadline)
        self._last_task_raw = raw
        self._save_raw(task_id, task_raw=raw)
        return self._json_dict(raw, "MinerU 查询任务"), raw

    def _upload_pdf(
        self,
        tasks_url: str,
        task_id: str,
        task: Dict[str, Any],
        pdf_bytes: bytes,
        deadline: float,
    ) -> Dict[str, Any]:
        file_info = (task.get("files") or [{}])[0]
        if file_info.get("status") != "waiting-file" and not file_info.get("upload"):
            return task
        last_exc: Optional[Exception] = None
        for attempt in range(self.retries + 1):
            link = file_info.get("upload")
            if not isinstance(link, dict) or not link.get("url"):
                queried, _ = self._query_task(tasks_url, task_id, deadline)
                if (queried.get("files") or [{}])[0].get("status") != "waiting-file":
                    return queried
                file_info = (queried.get("files") or [{}])[0]
                continue
            upload_url = _resolve_url(tasks_url, str(link["url"]))
            put_headers = {
                str(k): str(v)
                for k, v in (link.get("headers") or {}).items()
                if isinstance(k, str) and isinstance(v, str)
            }
            put_headers.setdefault("Content-Type", "application/octet-stream")
            try:
                self._http(
                    "PUT",
                    upload_url,
                    data=pdf_bytes,
                    headers=put_headers,
                    deadline=deadline,
                )
                queried, _ = self._query_task(tasks_url, task_id, deadline)
                return queried
            except MineruUnavailable as exc:
                last_exc = exc
                try:
                    queried, _ = self._query_task(tasks_url, task_id, deadline)
                    if (queried.get("files") or [{}])[0].get("status") != "waiting-file":
                        return queried
                    task = queried
                    file_info = (task.get("files") or [{}])[0]
                except MineruError:
                    pass
                if attempt >= self.retries:
                    break
                time.sleep(min(0.5 * (attempt + 1), max(0.0, self._remaining(deadline))))
        if last_exc is not None:
            raise last_exc
        raise MineruUnavailable(
            f"MinerU 任务持续等待文件上传但未返回 upload.url: task_id={task_id}"
        )

    def _poll_until_done(
        self, tasks_url: str, task_id: str, task: Dict[str, Any], deadline: float
    ) -> Tuple[Dict[str, Any], bytes]:
        consecutive_errors = 0
        last_raw = b""
        while True:
            status = str(task.get("status") or "")
            if status in _TERMINAL_TASK_STATUSES:
                break
            if self._remaining(deadline) <= 0:
                self._best_effort_cancel(tasks_url, task_id)
                raise MineruUnavailable(
                    f"MinerU 任务超时({self.timeout}s)未完成，task_id={task_id}"
                )
            time.sleep(min(_POLL_INTERVAL_SECONDS, self._remaining(deadline)))
            try:
                task, last_raw = self._query_task(tasks_url, task_id, deadline)
                consecutive_errors = 0
            except MineruUnavailable:
                if self._remaining(deadline) <= 0:
                    self._best_effort_cancel(tasks_url, task_id)
                    raise MineruUnavailable(
                        f"MinerU 任务超时({self.timeout}s)未完成，task_id={task_id}"
                    ) from None
                consecutive_errors += 1
                if consecutive_errors > self.retries:
                    raise
            status = str(task.get("status") or "")
        file_info = (task.get("files") or [{}])[0]
        if status != "completed" or file_info.get("status") != "completed":
            error_info = file_info.get("error")
            raise MineruError(
                f"MinerU 任务未成功完成: status={status}, file_status={file_info.get('status')}, "
                f"error={error_info}, task_id={task_id}"
            )
        if not isinstance(file_info.get("result_url"), str) or not file_info.get("result_url"):
            raise MineruError(f"MinerU 任务完成但缺少 result_url: task_id={task_id}")
        return task, last_raw

    def _download_middle(self, tasks_url: str, result_url: str, deadline: float) -> bytes:
        url = _resolve_url(tasks_url, result_url)
        zip_bytes = self._http("GET", url, deadline=deadline)
        try:
            with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
                names = archive.namelist()
                member = "middle_json.json" if "middle_json.json" in names else None
                if member is None:
                    for name in names:
                        if Path(name).name == "middle_json.json":
                            member = name
                            break
                if member is None:
                    raise MineruError("MinerU 产物 ZIP 缺少 middle_json.json")
                return archive.read(member)
        except zipfile.BadZipFile as exc:
            raise MineruError(f"MinerU 产物不是有效 ZIP: {exc}") from exc

    def _save_raw(
        self,
        task_id: str,
        task_raw: Optional[bytes] = None,
        middle_raw: Optional[bytes] = None,
    ) -> List[Dict[str, Any]]:
        if self.raw_dir is None:
            return list(self.last_raw_files)
        try:
            self.raw_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            logger.warning("MinerU raw 目录创建失败: %s", exc)
            return list(self.last_raw_files)
        targets: List[Tuple[str, Path, bytes]] = []
        if task_raw:
            targets.append(
                ("task_json", self.raw_dir / f"{task_id}_task.json", task_raw)
            )
        if middle_raw:
            targets.append(
                (
                    "middle_json",
                    self.raw_dir / f"{task_id}_middle_json.json",
                    middle_raw,
                )
            )
        for kind, path, data in targets:
            try:
                path.write_bytes(data)
            except OSError as exc:
                logger.warning("MinerU raw 落盘失败 (%s): %s", path, exc)
                continue
            self._raw_records[(task_id, kind)] = {
                "task_id": task_id,
                "kind": kind,
                "path": str(path.resolve()),
                "sha256": hashlib.sha256(data).hexdigest(),
                "bytes": len(data),
            }
        self.last_raw_files = list(self._raw_records.values())
        return self.last_raw_files

    def parse_pdf(
        self,
        pdf_bytes: bytes,
        metadata: Optional[Dict[str, Any]] = None,
        *,
        filename: str = "b_pages.pdf",
    ) -> Dict[str, Any]:
        self.last_raw_files = []
        self._raw_records = {}
        self._last_task_raw = b""
        tasks_url = _tasks_endpoint(self.url)
        if not tasks_url:
            raise MineruUnavailable("未配置 MinerU 服务地址")
        pdf_bytes = bytes(pdf_bytes)
        if not pdf_bytes:
            raise MineruError("MinerU 输入 PDF 字节为空")
        deadline = time.monotonic() + max(1.0, self.timeout)
        last_exc: Optional[MineruError] = None
        for attempt in range(self.retries + 1):
            try:
                task, task_id = self._create_task(
                    tasks_url, pdf_bytes, filename, deadline
                )
            except MineruUnavailable as exc:
                last_exc = exc
                if attempt >= self.retries or self._remaining(deadline) <= 0:
                    raise
                time.sleep(
                    min(0.5 * (attempt + 1), max(0.0, self._remaining(deadline)))
                )
                continue
            self._save_raw(task_id, task_raw=self._last_task_raw)
            task = self._upload_pdf(tasks_url, task_id, task, pdf_bytes, deadline)
            task, _ = self._poll_until_done(
                tasks_url, task_id, task, deadline
            )
            result_url = (task.get("files") or [{}])[0].get("result_url")
            middle_raw = self._download_middle(tasks_url, str(result_url), deadline)
            self._save_raw(task_id, middle_raw=middle_raw)
            try:
                middle = json.loads(middle_raw.decode("utf-8"))
            except (UnicodeDecodeError, ValueError) as exc:
                raise MineruError(f"MinerU middle_json.json 非有效 JSON: {exc}") from exc
            pages = middle_json_to_pages(middle)
            file_info = (task.get("files") or [{}])[0]
            parse_info = file_info.get("parse") if isinstance(file_info.get("parse"), dict) else {}
            response: Dict[str, Any] = {
                "pages": pages,
                "meta": {
                    "task_id": task_id,
                    "tier": parse_info.get("tier"),
                    "parser_version": parse_info.get("parser_version"),
                    "duration_ms": parse_info.get("duration_ms"),
                },
            }
            if parse_info.get("parser_version") is not None:
                response["service_version"] = str(parse_info.get("parser_version"))
            return response
        if isinstance(last_exc, MineruError):
            raise last_exc
        raise MineruUnavailable("MinerU 调用失败")


def make_mineru_client(
    config: PdfSolverConfig, *, raw_dir: Optional[Path] = None
) -> MineruClient:
    return MineruClient(
        str(getattr(config, "pdf_baseline_mineru_url", "") or ""),
        timeout=float(getattr(config, "pdf_baseline_mineru_timeout", 120.0)),
        retries=int(getattr(config, "pdf_baseline_mineru_retries", 1)),
        raw_dir=raw_dir,
        api_key=os.environ.get("MINERU_API_KEY", ""),
    )


def response_page_entries(
    response: Dict[str, Any],
    page_map: Sequence[Dict[str, int]],
) -> Tuple[Dict[int, Dict[str, Any]], List[str]]:
    """Map MinerU response pages (sub-PDF numbering) back to original pages."""
    errors: List[str] = []
    raw_pages = response.get("pages")
    if not isinstance(raw_pages, list) or not raw_pages:
        return {}, ["MinerU 响应缺少非空 pages 数组"]
    sub_to_original = {
        int(item["sub_page"]): int(item["original_page"])
        for item in page_map
    }
    mapped: Dict[int, Dict[str, Any]] = {}
    for index, raw in enumerate(raw_pages):
        if not isinstance(raw, dict):
            errors.append(f"pages[{index}] 不是对象")
            continue
        sub_page: Optional[int] = None
        if raw.get("page") is not None:
            try:
                sub_page = int(raw.get("page"))
            except (TypeError, ValueError):
                sub_page = None
        elif raw.get("page_idx") is not None:
            try:
                sub_page = int(raw.get("page_idx")) + 1
            except (TypeError, ValueError):
                sub_page = None
        else:
            sub_page = index + 1
        original = sub_to_original.get(sub_page or -1)
        if original is None:
            errors.append(f"pages[{index}] 子页号无效: {raw.get('page')!r}")
            continue
        if original in mapped:
            errors.append(f"原第 {original} 页在 MinerU 响应中重复")
            continue
        mapped[original] = raw
    missing = sorted(set(sub_to_original.values()) - set(mapped))
    if missing:
        errors.append(
            "MinerU 响应缺少原页: " + ", ".join(str(item) for item in missing)
        )
    return mapped, errors
