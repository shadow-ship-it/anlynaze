# -*- coding: utf-8 -*-
"""真实格式路由适配：把探测器格式事实映射为 doc_check 的 kind 与规范后缀。"""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Tuple

from ingestion.detection import get_cached_detection
from ingestion.models.document import FileDetectionResult

from .constants import SUPPORTED_EXTS
from .models import FileResult

_KIND_BY_FORMAT = {
    "pdf": "pdf",
    "docx": "word",
    "doc": "word",
    "xlsx": "excel",
    "xls": "excel",
    "pptx": "ppt",
    "ppt": "ppt",
}


def detect_for(path: Path) -> FileDetectionResult:
    return get_cached_detection(path)


def route_target(det: FileDetectionResult, current_ext: str) -> Tuple[str, str]:
    """返回 ``(doc_check kind, 应使用的后缀)``；不可路由返回 ``("", "")``。"""
    if not det.content_valid or det.encrypted or not det.canonical_ext:
        return "", ""
    kind = _KIND_BY_FORMAT.get(det.format, "")
    if not kind and det.doc_kind == "image":
        kind = "image"
    if not kind:
        return "", ""
    target_ext = current_ext if det.declared_compatible else det.canonical_ext
    if target_ext not in SUPPORTED_EXTS:
        return "", ""
    return kind, target_ext


def mismatch_note(det: FileDetectionResult) -> str:
    declared = det.declared_ext or "（无后缀）"
    return (
        "真实格式识别：%s（MIME %s），与声明后缀 %s 不一致，已按真实格式 %s 路由"
        % (det.format, det.mime, declared, det.canonical_ext)
    )


def unsupported_reason(det: FileDetectionResult) -> str:
    detail = det.reasons[-1] if det.reasons else det.content_check
    flags = []
    if det.encrypted:
        flags.append("加密")
    if not det.content_valid:
        flags.append("内容校验未通过")
    flag_text = ("（%s）" % "、".join(flags)) if flags else ""
    return (
        "真实格式不受支持%s：真实格式=%s，MIME=%s，声明后缀=%s%s"
        % (
            flag_text,
            det.format,
            det.mime,
            det.declared_ext or "无",
            ("；" + detail) if detail else "",
        )
    )


def apply_detection(result: FileResult, det: FileDetectionResult) -> None:
    """把探测元数据写入 ``FileResult``（成功与失败路径均可复用，幂等追加备注）。"""
    result.detected_format = det.format
    result.detected_mime = det.mime
    result.extension_mismatch = det.extension_mismatch
    result.format_warnings = [dict(item) for item in det.warnings]
    result.detection = det.to_dict()
    if det.extension_mismatch:
        note = mismatch_note(det)
        if note not in result.notes:
            result.notes.append(note)


def stage_path(path: Path, target_ext: str, workdir: Path) -> Path:
    """后缀与目标规范后缀不一致时复制到临时 staged 文件，原件保持不变。"""
    if path.suffix.lower() == target_ext:
        return path
    stage_dir = Path(workdir) / "_real_format_stage"
    stage_dir.mkdir(parents=True, exist_ok=True)
    staged = stage_dir / (path.stem + target_ext)
    shutil.copy2(str(path), str(staged))
    return staged
