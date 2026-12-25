from __future__ import annotations

from pathlib import Path
from typing import List, Tuple

from ..errors import InvalidPackageError, XmlValidationError
from ..models import ElementRecord
from ..ooxml import OoxmlPackage
from ..xmlutil import parse_xml, w
from .addressing import scan_root

_CELL_BLOCK_TAGS = frozenset(
    {w("p"), w("tbl"), w("sdt"), w("customXml"), w("altChunk")}
)


class DocxCodec:
    """DOCX 预检、元素扫描与产物校验。"""

    def __init__(self, *, allow_signed: bool = False) -> None:
        self.allow_signed = allow_signed

    @staticmethod
    def _open(path: Path, *, allow_signed: bool) -> Tuple[OoxmlPackage, object]:
        package = OoxmlPackage(path, allow_signed=allow_signed)
        root = parse_xml(package.read("word/document.xml"), "word/document.xml")
        return package, root

    def probe(self, path: Path) -> None:
        _package, root = self._open(path, allow_signed=self.allow_signed)
        if root.find(w("body")) is None:
            raise InvalidPackageError("word/document.xml 缺少 w:body")

    def scan_elements(self, path: Path) -> List[ElementRecord]:
        return scan_root(self._open(path, allow_signed=True)[1])

    def validate(self, path: Path) -> None:
        package, root = self._open(path, allow_signed=True)
        if root.find(w("body")) is None:
            raise XmlValidationError("word/document.xml 缺少 w:body")
        for cell_index, cell in enumerate(root.iter(w("tc")), 1):
            blocks = [
                child for child in cell
                if isinstance(child.tag, str)
                and child.tag in _CELL_BLOCK_TAGS
            ]
            if not blocks or blocks[-1].tag != w("p"):
                raise XmlValidationError(
                    f"word/document.xml 第 {cell_index} 个 w:tc "
                    "的最后一个块级元素必须是 w:p"
                )
        for name in package.names:
            lowered = name.lower()
            if lowered == "word/styles.xml" or lowered.endswith(".rels"):
                parse_xml(package.read(name), name)
