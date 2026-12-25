from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path
from typing import Dict, Optional

from lxml import etree

from .models import InvalidDocxError, SignedDocxError

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"


def w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def w_el(local: str, **attrs: str) -> etree._Element:
    element = etree.Element(w(local))
    for key, value in attrs.items():
        element.set(w(key), value)
    return element


def parse_xml(data: bytes, part_name: str) -> etree._Element:
    parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False)
    try:
        return etree.fromstring(data, parser=parser)
    except etree.XMLSyntaxError as exc:
        raise InvalidDocxError(f"无法解析 {part_name}: {exc}") from exc


def serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )


def _has_digital_signature(names) -> bool:
    for name in names:
        normalized = name.replace("\\", "/")
        if (
            normalized.startswith("_xmlsignatures/")
            or normalized.startswith("word/_xmlsignatures/")
        ):
            return True
    return False


def inspect_package(
    source: Path,
    *,
    allow_signed: bool = False,
) -> tuple[list[str], Dict[str, bytes]]:
    if not source.is_file():
        raise InvalidDocxError(f"docx 文件不存在: {source}")
    if source.suffix.lower() != ".docx":
        raise InvalidDocxError(f"仅支持 .docx 文件: {source}")
    if not zipfile.is_zipfile(source):
        raise InvalidDocxError(
            "无法读取 docx 包（文件已加密或不是有效的 docx）"
        )
    try:
        with zipfile.ZipFile(source, "r") as zf:
            names = zf.namelist()
            if "word/document.xml" not in names:
                raise InvalidDocxError("docx 缺少 word/document.xml")
            if not allow_signed and _has_digital_signature(names):
                raise SignedDocxError(
                    "文档包含数字签名，修改会使签名失效，已跳过"
                )
            parts: Dict[str, bytes] = {}
            for wanted in (
                "word/document.xml",
                "word/styles.xml",
                "word/_rels/document.xml.rels",
                "[Content_Types].xml",
            ):
                if wanted in names:
                    parts[wanted] = zf.read(wanted)
            return names, parts
    except zipfile.BadZipFile as exc:
        raise InvalidDocxError(
            "无法读取 docx 包（文件已加密或已损坏）"
        ) from exc


def rewrite_package(
    source: Path,
    target: Path,
    replacements: Dict[str, bytes],
    additions: Optional[Dict[str, bytes]] = None,
) -> None:
    additions = additions or {}
    target = target.resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=target.name + ".", suffix=".tmp", dir=str(target.parent)
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(source, "r") as zin:
            with zipfile.ZipFile(
                tmp_path, "w", compression=zipfile.ZIP_DEFLATED
            ) as zout:
                for info in zin.infolist():
                    data = zin.read(info.filename)
                    if info.filename in replacements:
                        data = replacements[info.filename]
                    zout.writestr(info, data)
                for name, data in additions.items():
                    info = zipfile.ZipInfo(name)
                    info.compress_type = zipfile.ZIP_DEFLATED
                    zout.writestr(info, data)
                zout.comment = zin.comment
        if target.exists() and source.resolve() == target:
            pass
        os.replace(tmp_path, target)
    except Exception:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise
