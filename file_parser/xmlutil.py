from __future__ import annotations

from typing import Any

from lxml import etree

from .errors import XmlValidationError

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"

XML_SPACE = f"{{{XML_NS}}}space"


def w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def r(local: str) -> str:
    return f"{{{R_NS}}}{local}"


def w14(local: str) -> str:
    return f"{{{W14_NS}}}{local}"


def w_el(local: str, **attrs: Any) -> etree._Element:
    element = etree.Element(w(local))
    for key, value in attrs.items():
        element.set(w(key), str(value))
    return element


def local_name(tag: Any) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.rsplit("}", 1)[-1]
    return tag


def parse_xml(data: bytes, part_name: str = "XML") -> etree._Element:
    parser = etree.XMLParser(
        remove_blank_text=False,
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
    )
    try:
        return etree.fromstring(data, parser=parser)
    except etree.XMLSyntaxError as exc:
        raise XmlValidationError(f"{part_name} XML 解析失败: {exc}") from exc


def serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )


def is_xml_part(name: str) -> bool:
    lowered = name.lower()
    return lowered.endswith(".xml") or lowered.endswith(".rels")
