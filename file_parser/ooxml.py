from __future__ import annotations

import copy
import os
import posixpath
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

from .errors import (
    EncryptedPackageError,
    FileParserError,
    InvalidPackageError,
    SignedPackageError,
    XmlValidationError,
)
from .xmlutil import (
    CT_NS,
    REL_NS,
    is_xml_part,
    parse_xml,
    serialize_xml,
)

_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_RELS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-package.relationships+xml"
)


def _rels_part_name(owner_part: Optional[str]) -> str:
    if not owner_part:
        return "_rels/.rels"
    normalized = owner_part.lstrip("/")
    directory = posixpath.dirname(normalized)
    name = posixpath.basename(normalized)
    if directory:
        return f"{directory}/_rels/{name}.rels"
    return f"_rels/{name}.rels"


def _resolve_target(owner_part: Optional[str], target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base = posixpath.dirname((owner_part or "").lstrip("/"))
    joined = posixpath.join(base, target) if base else target
    return posixpath.normpath(joined)


class OoxmlPackage:
    """zip + lxml 局部修补器。

    - 未修改部件按原 ZipInfo 写回，解压后字节不变；
    - 修改/新增的 XML 部件在落盘前做解析校验；
    - 写入采用临时文件 + os.replace 原子替换；
    - 默认拒绝加密/带数字签名的 docx。
    """

    def __init__(self, source: Path, *, allow_signed: bool = False) -> None:
        self.source = Path(source).expanduser()
        self.allow_signed = allow_signed
        if not self.source.is_file():
            raise InvalidPackageError(f"docx 文件不存在: {self.source}")
        if self.source.suffix.lower() != ".docx":
            raise InvalidPackageError(f"仅支持 .docx 文件: {self.source}")
        if not zipfile.is_zipfile(self.source):
            try:
                with open(self.source, "rb") as handle:
                    head = handle.read(8)
            except OSError as exc:
                raise InvalidPackageError(f"无法读取文件: {exc}") from exc
            if head == _OLE_MAGIC:
                raise EncryptedPackageError(
                    "文档已加密（OLE 复合容器），无法安全修改，已跳过"
                )
            raise InvalidPackageError("无法读取 docx 包（不是有效的 zip/docx）")

        self._entries: List[zipfile.ZipInfo] = []
        self._names: set = set()
        self._zip_comment = b""
        has_signature = False
        try:
            with zipfile.ZipFile(self.source, "r") as zf:
                self._zip_comment = zf.comment
                for info in zf.infolist():
                    if info.flag_bits & 0x1:
                        raise EncryptedPackageError(
                            f"docx 条目已加密: {info.filename}"
                        )
                    self._entries.append(copy.copy(info))
                    self._names.add(info.filename)
                if not allow_signed:
                    has_signature = self._has_signature(zf)
        except zipfile.BadZipFile as exc:
            raise InvalidPackageError(f"无法读取 docx 包: {exc}") from exc

        self._modified: Dict[str, bytes] = {}
        self._added: Dict[str, bytes] = {}
        self._added_order: List[str] = []

        if "word/document.xml" not in self._names:
            raise InvalidPackageError("docx 缺少 word/document.xml")
        if has_signature:
            raise SignedPackageError(
                "文档包含数字签名，修改会使签名失效，已跳过"
            )

    # ------------------------------------------------------------------
    # 读取
    # ------------------------------------------------------------------
    @property
    def names(self) -> List[str]:
        return list(self._names) + list(self._added_order)

    def has(self, name: str) -> bool:
        return name in self._names or name in self._added

    def read(self, name: str) -> bytes:
        if name in self._modified:
            return self._modified[name]
        if name in self._added:
            return self._added[name]
        if name not in self._names:
            raise FileParserError(f"docx 缺少部件: {name}")
        with zipfile.ZipFile(self.source, "r") as zf:
            return zf.read(name)

    def parse_part(self, name: str) -> etree._Element:
        return parse_xml(self.read(name), name)

    def _has_signature(self, zf: Optional[zipfile.ZipFile] = None) -> bool:
        rels_names: List[str] = []
        for name in self._names:
            normalized = name.replace("\\", "/")
            if (
                normalized.startswith("_xmlsignatures/")
                or normalized.startswith("word/_xmlsignatures/")
            ):
                return True
            if normalized.lower().endswith(".rels"):
                rels_names.append(name)
        for name in rels_names:
            try:
                data = zf.read(name) if zf is not None else self.read(name)
            except Exception:
                continue
            if b"digital-signature" in data.lower():
                return True
        return False

    # ------------------------------------------------------------------
    # 关系与 content-type
    # ------------------------------------------------------------------
    def _puts(self, name: str, data: bytes) -> None:
        if name in self._names:
            self._modified[name] = data
        elif name in self._added:
            self._added[name] = data
        else:
            self._added[name] = data
            self._added_order.append(name)

    def iter_relationships(
        self, owner_part: Optional[str]
    ) -> List[Dict[str, Any]]:
        rels_name = _rels_part_name(owner_part)
        if not self.has(rels_name):
            return []
        root = self.parse_part(rels_name)
        result: List[Dict[str, Any]] = []
        for child in root:
            if not isinstance(child.tag, str):
                continue
            if child.tag != f"{{{REL_NS}}}Relationship":
                continue
            rel_id = child.get("Id") or ""
            rel_type = child.get("Type") or ""
            target = child.get("Target") or ""
            target_mode = child.get("TargetMode") or ""
            part = (
                None
                if target_mode.lower() == "external"
                else _resolve_target(owner_part, target)
            )
            result.append(
                {
                    "id": rel_id,
                    "type": rel_type,
                    "target": target,
                    "target_mode": target_mode,
                    "part": part,
                }
            )
        return result

    def ensure_content_type_default(
        self, extension: str, content_type: str
    ) -> None:
        ext = extension.lstrip(".").lower()
        root = self._load_content_types()
        for child in root.findall(f"{{{CT_NS}}}Default"):
            if (child.get("Extension") or "").lower() == ext:
                if (child.get("ContentType") or "") != content_type:
                    child.set("ContentType", content_type)
                    self._puts("[Content_Types].xml", serialize_xml(root))
                return
        node = etree.SubElement(root, f"{{{CT_NS}}}Default")
        node.set("Extension", ext)
        node.set("ContentType", content_type)
        self._puts("[Content_Types].xml", serialize_xml(root))

    def ensure_content_type_override(
        self, part_name: str, content_type: str
    ) -> None:
        normalized = "/" + part_name.lstrip("/")
        root = self._load_content_types()
        for child in root.findall(f"{{{CT_NS}}}Override"):
            if (child.get("PartName") or "") == normalized:
                if (child.get("ContentType") or "") != content_type:
                    child.set("ContentType", content_type)
                    self._puts("[Content_Types].xml", serialize_xml(root))
                return
        node = etree.SubElement(root, f"{{{CT_NS}}}Override")
        node.set("PartName", normalized)
        node.set("ContentType", content_type)
        self._puts("[Content_Types].xml", serialize_xml(root))

    def _load_content_types(self) -> etree._Element:
        if self.has("[Content_Types].xml"):
            return self.parse_part("[Content_Types].xml")
        root = etree.Element(
            f"{{{CT_NS}}}Types", nsmap={None: CT_NS}
        )
        return root

    def add_relationship(
        self,
        owner_part: Optional[str],
        rel_type: str,
        target: str,
        *,
        target_mode: Optional[str] = None,
        rel_id: Optional[str] = None,
        dedupe: bool = True,
    ) -> str:
        rels_name = _rels_part_name(owner_part)
        if self.has(rels_name):
            root = self.parse_part(rels_name)
        else:
            root = etree.Element(
                f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS}
            )
            self.ensure_content_type_default("rels", _RELS_CONTENT_TYPE)

        existing_ids = set()
        existing_rels: List[Dict[str, str]] = []
        for child in root:
            if not isinstance(child.tag, str):
                continue
            if child.tag != f"{{{REL_NS}}}Relationship":
                continue
            existing_ids.add(child.get("Id") or "")
            existing_rels.append(
                {
                    "Id": child.get("Id") or "",
                    "Type": child.get("Type") or "",
                    "Target": child.get("Target") or "",
                    "TargetMode": child.get("TargetMode") or "",
                }
            )

        normalized_mode = (target_mode or "").strip()
        if rel_id is None and dedupe:
            for rel in existing_rels:
                if (
                    rel["Type"] == rel_type
                    and rel["Target"] == target
                    and rel["TargetMode"].lower()
                    == normalized_mode.lower()
                ):
                    return rel["Id"]

        if rel_id is not None:
            if rel_id in existing_ids:
                raise FileParserError(f"关系 ID 已存在: {rel_id}")
            new_id = rel_id
        else:
            largest = 0
            for existing_id in existing_ids:
                if existing_id.startswith("rId"):
                    try:
                        largest = max(largest, int(existing_id[3:]))
                    except ValueError:
                        continue
            candidate = largest + 1
            while f"rId{candidate}" in existing_ids:
                candidate += 1
            new_id = f"rId{candidate}"

        node = etree.SubElement(root, f"{{{REL_NS}}}Relationship")
        node.set("Id", new_id)
        node.set("Type", rel_type)
        node.set("Target", target)
        if normalized_mode:
            node.set("TargetMode", normalized_mode)
        self._puts(rels_name, serialize_xml(root))
        return new_id

    # ------------------------------------------------------------------
    # 修改 / 新增部件
    # ------------------------------------------------------------------
    def set_part(self, name: str, data: bytes) -> None:
        if name in self._names:
            self._modified[name] = bytes(data)
            return
        if name in self._added:
            self._added[name] = bytes(data)
            return
        raise FileParserError(
            f"部件不存在，不能 set_part: {name}（新增请用 add_part）"
        )

    def add_part(self, name: str, data: bytes) -> None:
        if self.has(name):
            raise FileParserError(f"部件已存在: {name}")
        self._added[name] = bytes(data)
        self._added_order.append(name)

    def put_part(self, name: str, data: bytes) -> None:
        """新增或覆盖部件（内部使用，也适合样式/媒体等可控场景）。"""
        self._puts(name, bytes(data))

    def set_xml_part(self, name: str, root: etree._Element) -> None:
        self._puts(name, serialize_xml(root))

    # ------------------------------------------------------------------
    # 校验与保存
    # ------------------------------------------------------------------
    def validate(self) -> None:
        for name in sorted(set(self._modified) | set(self._added)):
            if not is_xml_part(name):
                continue
            try:
                parse_xml(self._modified.get(name, self._added.get(name, b"")), name)
            except XmlValidationError:
                raise
            except Exception as exc:
                raise XmlValidationError(
                    f"{name} XML 校验失败: {exc}"
                ) from exc

    def save(self, target: Path) -> Path:
        self.validate()
        target = Path(target).expanduser().resolve()
        target.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            prefix=target.name + ".", suffix=".tmp", dir=str(target.parent)
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        try:
            with zipfile.ZipFile(self.source, "r") as zin:
                zip_comment = zin.comment
                with zipfile.ZipFile(
                    tmp_path, "w", compression=zipfile.ZIP_DEFLATED
                ) as zout:
                    for info in zin.infolist():
                        name = info.filename
                        if name in self._modified:
                            data = self._modified[name]
                        else:
                            data = zin.read(info)
                        out_info = copy.copy(info)
                        zout.writestr(out_info, data)
                    for name in self._added_order:
                        data = self._added[name]
                        out_info = zipfile.ZipInfo(
                            name, date_time=(1980, 1, 1, 0, 0, 0)
                        )
                        out_info.compress_type = zipfile.ZIP_DEFLATED
                        zout.writestr(out_info, data)
                    zout.comment = zip_comment
            os.replace(tmp_path, target)
        except Exception:
            try:
                tmp_path.unlink()
            except OSError:
                pass
            raise
        return target


def rewrite_package(
    source: Path,
    target: Path,
    replacements: Optional[Dict[str, bytes]] = None,
    additions: Optional[Dict[str, bytes]] = None,
    *,
    allow_signed: bool = False,
) -> Path:
    package = OoxmlPackage(source, allow_signed=allow_signed)
    for name, data in (replacements or {}).items():
        package.put_part(name, data)
    for name, data in (additions or {}).items():
        if package.has(name):
            package.put_part(name, data)
        else:
            package.add_part(name, data)
    return package.save(target)
