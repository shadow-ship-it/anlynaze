from __future__ import annotations

import base64
import hashlib
import json
import re
from html import escape as _escape_html
from pathlib import Path
from typing import Any, Dict, List, Optional

from lxml import etree

from ..layout import write_json_atomic
from ..ooxml import OoxmlPackage
from ..xmlutil import r

_A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_V_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"

_MIME_BY_EXT = {
    "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
    "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff",
    "tiff": "image/tiff", "emf": "image/x-emf", "wmf": "image/x-wmf",
    "svg": "image/svg+xml", "webp": "image/webp",
}

_SAFE_EXT_RE = re.compile(r"^[a-z0-9]{1,10}$")
_IMG_TAG_RE = re.compile(r"<img\b[^>]*>", re.IGNORECASE)
_DATA_SRC_RE = re.compile(r'\s+src="data:[^"]*"', re.IGNORECASE)
_MEDIA_PATH_ATTR_RE = re.compile(r'\bdata-media-path="([^"]*)"')
_SAFE_ID_RE = re.compile(r"[^A-Za-z0-9_-]+")


def strip_html_base64_images(html_text: str) -> str:
    """将 HTML 中的 base64 图片替换为占位路径，避免进入文本切块/embedding。"""
    if "data:" not in html_text:
        return html_text

    def replace(match: re.Match) -> str:
        tag = match.group(0)
        if not _DATA_SRC_RE.search(tag):
            return tag
        media_path = _MEDIA_PATH_ATTR_RE.search(tag)
        restored = media_path.group(1) if media_path else ""
        stripped = _DATA_SRC_RE.sub("", tag, count=1)
        if restored:
            stripped = re.sub(
                r"^<img\b", f'<img src="{restored}"',
                stripped, count=1, flags=re.IGNORECASE)
        return stripped

    return _IMG_TAG_RE.sub(replace, html_text)


class HtmlImageResolver:
    """解析表格单元格内图片，按配置输出占位或受限 base64 内联。"""

    def __init__(
        self, package: OoxmlPackage, *, layout: Any = None,
        work_dir: Optional[Path] = None, mode: str = "placeholder",
        max_bytes: int = 102400,
    ) -> None:
        self.package = package
        self.mode = mode if mode in ("placeholder", "base64") else "placeholder"
        try:
            self.max_bytes = max(0, int(max_bytes))
        except (TypeError, ValueError):
            self.max_bytes = 0
        self.records: List[Dict[str, Any]] = []

        self.images_dir: Optional[Path] = None
        self.media_index_path: Optional[Path] = None
        base_work_dir: Optional[Path] = None
        if layout is not None:
            candidate_dir = getattr(layout, "images_dir", None)
            if candidate_dir:
                self.images_dir = Path(candidate_dir)
            work = getattr(layout, "work_dir", None)
            if work:
                base_work_dir = Path(work)
            index_path = getattr(layout, "media_index_path", None)
            if index_path:
                self.media_index_path = Path(index_path)
        if base_work_dir is None and work_dir is not None:
            base_work_dir = Path(work_dir)
        if self.images_dir is None and base_work_dir is not None:
            self.images_dir = base_work_dir / "assets" / "images"
        if self.media_index_path is None and base_work_dir is not None:
            self.media_index_path = base_work_dir / "assets" / "media_index.json"
        self._src_prefix = "assets/images"
        if self.images_dir is not None and base_work_dir is not None:
            try:
                self._src_prefix = (
                    self.images_dir.resolve()
                    .relative_to(base_work_dir.resolve()).as_posix())
            except ValueError:
                self._src_prefix = "assets/images"

        self.rels: Dict[str, Dict[str, Any]] = {
            str(rel.get("id") or ""): rel
            for rel in package.iter_relationships("word/document.xml")
        }
        self._index: Optional[Dict[str, Any]] = None
        self._index_dirty = False
        self._info_cache: Dict[str, Dict[str, Any]] = {}

    def render_element(self, host: etree._Element) -> List[str]:
        return [self._render_ref(rel_id) for rel_id in self._collect_refs(host)]

    def finalize(self) -> None:
        if not self._index_dirty or self.media_index_path is None:
            return
        if self._index is None:
            self._index = {"images": {}}
        write_json_atomic(self.media_index_path, self._index)
        self._index_dirty = False

    @staticmethod
    def _collect_refs(host: etree._Element) -> List[str]:
        refs: List[str] = []
        for node in host.iter():
            if not isinstance(node.tag, str):
                continue
            if node.tag == _A_BLIP:
                rel_id = node.get(r("embed")) or node.get(r("link")) or ""
            elif node.tag == _V_IMAGEDATA:
                rel_id = node.get(r("id")) or node.get(r("embed")) or ""
            else:
                continue
            if rel_id:
                refs.append(rel_id)
        return refs

    def _record(
        self, info: Dict[str, Any], rel_id: str, *,
        rendered_mode: str = "placeholder", embedded: bool = False,
        status: Optional[str] = None, reason: Optional[str] = None,
    ) -> Dict[str, Any]:
        return {
            "image_id": info.get("image_id", ""), "rel_id": rel_id,
            "media_part": info.get("media_part", ""),
            "sha256": info.get("sha", ""), "bytes": info.get("size", 0),
            "mode": self.mode, "rendered_mode": rendered_mode,
            "embedded": embedded, "path": info.get("path", ""),
            "status": info["status"] if status is None else status,
            "reason": info.get("reason", "") if reason is None else reason,
        }

    def resolve_relation(self, rel_id: str) -> Dict[str, Any]:
        """解析关系并导出媒体资产，不生成 HTML 标签（供图片趟复用）。"""
        info = self._resolve_ref_info(rel_id)
        record = self._record(info, rel_id)
        self.records.append(record)
        result = dict(record)
        result["asset_path"] = info.get("local_path")
        result["extension"] = info.get("ext", "")
        result["content_type"] = info.get("mime", "")
        return result

    def _resolve_ref_info(self, rel_id: str) -> Dict[str, Any]:
        cached = self._info_cache.get(rel_id)
        if cached is not None:
            return cached

        def remember(info: Dict[str, Any]) -> Dict[str, Any]:
            self._info_cache[rel_id] = info
            return info

        def missing(
            status: str, reason: str, media_part: str = ""
        ) -> Dict[str, Any]:
            return remember(
                self._missing_info(
                    rel_id,
                    status=status,
                    reason=reason,
                    media_part=media_part,
                )
            )

        rel = self.rels.get(rel_id)
        if rel is None:
            if rel_id.lower().startswith(("http://", "https://")):
                return missing("external", "外部链接图片不内联")
            return missing("missing", f"未找到图片关系: {rel_id}")
        target_mode = str(rel.get("target_mode") or "").strip().lower()
        part = rel.get("part")
        if target_mode == "external" or not part:
            return missing("external", "外部链接图片不内联")
        part = str(part)
        if not self.package.has(part):
            return missing("missing", f"媒体部件缺失: {part}", part)
        try:
            payload = self.package.read(part)
        except Exception as exc:
            return missing(
                "unreadable",
                f"读取媒体部件失败: {type(exc).__name__}: {exc}",
                part,
            )

        sha = hashlib.sha256(payload).hexdigest()
        image_id = f"image-{sha[:16]}"
        ext = self._extension(part, payload)
        mime = self._mime(ext, payload)
        src = self._export_asset(sha, image_id, ext, payload, part, rel_id, mime)
        local_path = (
            self.images_dir / f"{image_id}.{ext}"
            if self.images_dir is not None else None)
        return remember({
            "status": "ok", "reason": "", "image_id": image_id,
            "rel_id": rel_id, "media_part": part, "sha": sha,
            "size": len(payload), "ext": ext, "mime": mime,
            "path": src, "local_path": local_path, "payload": payload,
        })

    def _missing_info(
        self, rel_id: str, *, status: str, reason: str,
        media_part: str = "",
    ) -> Dict[str, Any]:
        safe_rel = _SAFE_ID_RE.sub("_", rel_id) or "unknown"
        return {
            "status": status, "reason": reason,
            "image_id": f"image-{status}-{safe_rel}", "rel_id": rel_id,
            "media_part": media_part, "sha": "", "size": 0,
            "ext": "", "mime": "", "path": "", "local_path": None,
            "payload": b"",
        }

    def _render_ref(self, rel_id: str) -> str:
        info = self._resolve_ref_info(rel_id)
        if info["status"] != "ok":
            return self._reject(info, rel_id)

        image_id, part, src, payload = (
            info["image_id"],
            info["media_part"],
            info["path"],
            info["payload"],
        )
        if self.mode == "base64":
            if not info["mime"]:
                return self._reject(
                    info, rel_id, status="base64_unsupported",
                    reason="无法识别图片类型，未内联 base64",
                )
            if len(payload) > self.max_bytes:
                return self._reject(
                    info, rel_id, status="base64_limit",
                    reason=(
                        f"图片大小 {len(payload)} 字节超过 "
                        f"base64_max_bytes={self.max_bytes}，已改用占位"
                    ),
                )
            encoded = base64.b64encode(payload).decode("ascii")
            attrs = (
                f'src="data:{info["mime"]};base64,{encoded}" '
                f'alt="image {_attr(image_id)}" '
                f'data-image-id="{_attr(image_id)}"'
            )
            if src:
                attrs += f' data-media-path="{_attr(src)}"'
            attrs += f' data-media-part="{_attr(part)}"'
            self.records.append(
                self._record(info, rel_id, rendered_mode="base64", embedded=True)
            )
            return f"<img {attrs}/>"

        self.records.append(self._record(info, rel_id))
        return _placeholder_tag(image_id, src, media_part=part)

    def _reject(
        self,
        info: Dict[str, Any],
        rel_id: str,
        *,
        status: Optional[str] = None,
        reason: Optional[str] = None,
    ) -> str:
        rendered_status = status or info["status"]
        self.records.append(
            self._record(info, rel_id, status=rendered_status, reason=reason)
        )
        return _placeholder_tag(
            info["image_id"], info["path"],
            media_part=info["media_part"], status=rendered_status,
        )

    def _extension(self, part: str, payload: bytes) -> str:
        suffix = Path(part).suffix.lower().lstrip(".")
        if suffix in _MIME_BY_EXT:
            return suffix
        sniffed = _sniff_extension(payload)
        if sniffed:
            return sniffed
        if suffix and _SAFE_EXT_RE.match(suffix):
            return suffix
        return "bin"

    @staticmethod
    def _mime(ext: str, payload: bytes) -> str:
        if ext in _MIME_BY_EXT:
            return _MIME_BY_EXT[ext]
        return _MIME_BY_EXT.get(_sniff_extension(payload), "")

    def _export_asset(
        self, sha: str, image_id: str, ext: str, payload: bytes,
        part: str, rel_id: str, mime: str,
    ) -> str:
        src = ""
        if self.images_dir is not None:
            self.images_dir.mkdir(parents=True, exist_ok=True)
            filename = f"{image_id}.{ext}"
            target = self.images_dir / filename
            if not target.exists() or target.stat().st_size != len(payload):
                target.write_bytes(payload)
            src = f"{self._src_prefix}/{filename}"
        self._update_index(
            sha, image_id=image_id, src=src, size=len(payload),
            mime=mime, ext=ext, part=part, rel_id=rel_id,
        )
        return src

    def _load_index(self) -> Optional[Dict[str, Any]]:
        if self.media_index_path is None:
            return None
        if self._index is None:
            data: Any = {}
            if self.media_index_path.is_file():
                try:
                    raw = self.media_index_path.read_text(encoding="utf-8")
                    data = json.loads(raw)
                except (OSError, ValueError):
                    data = {}
            if not isinstance(data, dict):
                data = {}
            if not isinstance(data.get("images"), dict):
                data["images"] = {}
            self._index = data
        return self._index

    def _update_index(
        self, sha: str, *, image_id: str, src: str, size: int,
        mime: str, ext: str, part: str, rel_id: str,
    ) -> None:
        index = self._load_index()
        if index is None:
            return
        images = index.setdefault("images", {})
        entry = images.get(sha)
        if not isinstance(entry, dict):
            entry = images[sha] = {}
        entry.update({
            "image_id": image_id, "sha256": sha, "bytes": size,
            "content_type": mime, "extension": ext,
        })
        if src:
            entry["path"] = src
            entry["exported"] = True
        elif "path" not in entry:
            entry["path"] = ""
            entry["exported"] = False
        for key in ("media_parts", "references"):
            if not isinstance(entry.get(key), list):
                entry[key] = []
        if part not in entry["media_parts"]:
            entry["media_parts"].append(part)
        reference = {"rel_id": rel_id, "media_part": part}
        if reference not in entry["references"]:
            entry["references"].append(reference)
        self._index_dirty = True


def _attr(value: Any) -> str:
    return _escape_html(str(value or ""), quote=True)


def _sniff_extension(payload: bytes) -> str:
    head = payload[:6]
    if payload.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if payload.startswith(b"\xff\xd8\xff"):
        return "jpg"
    if head in (b"GIF87a", b"GIF89a"):
        return "gif"
    if payload.startswith(b"BM"):
        return "bmp"
    if payload[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if payload[:4] == b"\x01\x00\x00\x00" and payload[40:44] == b" EMF":
        return "emf"
    if payload[:4] in (b"\xd7\xcd\xc6\x9a", b"\x01\x00\x09\x00", b"\x02\x00\x09\x00"):
        return "wmf"
    if payload[:4] == b"RIFF" and payload[8:12] == b"WEBP":
        return "webp"
    if payload.lstrip()[:4] == b"<svg" or b"<svg" in payload[:200]:
        return "svg"
    return ""


def _placeholder_tag(
    image_id: str,
    src: str,
    *,
    media_part: str = "",
    status: str = "ok",
) -> str:
    attrs: List[str] = []
    if src:
        attrs.append(f'src="{_attr(src)}"')
    attrs.append(f'alt="image {_attr(image_id)}"')
    attrs.append(f'data-image-id="{_attr(image_id)}"')
    if media_part:
        attrs.append(f'data-media-part="{_attr(media_part)}"')
    if status != "ok":
        attrs.append(f'data-image-status="{_attr(status)}"')
    return "<img " + " ".join(attrs) + "/>"
