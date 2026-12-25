from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree

from ..xmlutil import w
from ._common import int_or_none as _int_or_none

_HEADING_NAME_RE = re.compile(
    r"^\s*(?:heading|标题|標題|titre|titel)\s*([1-9])\s*$", re.IGNORECASE
)
_HEADING_STYLE_RE = re.compile(
    r"(?:heading\s*\d|标题\s*[0-9一二三四五六七八九十]|^titre|^überschrift)",
    re.IGNORECASE,
)


@dataclass
class StyleInfo:
    style_id: str
    name: str
    based_on: Optional[str]
    element: etree._Element


class StyleCatalog:
    """styles.xml 只读/局部修补辅助。"""

    def __init__(self, root: etree._Element) -> None:
        self.root = root
        self.dirty = False
        self._infos: Dict[str, StyleInfo] = {}
        self._by_name: Dict[str, StyleInfo] = {}
        self._children: Dict[Tuple[str, str, str], Optional[etree._Element]] = {}
        self._chains: Dict[str, List[StyleInfo]] = {}
        self._normal_id: Optional[str] = None
        self._normal_cached = False
        self._refresh()

    def get(self, style_id: Optional[str]) -> Optional[StyleInfo]:
        return self._infos.get(style_id) if style_id else None

    def chain(self, style_id: Optional[str]) -> List[StyleInfo]:
        key = style_id or ""
        cached = self._chains.get(key)
        if cached is not None:
            return cached
        result: List[StyleInfo] = []
        seen: Set[str] = set()
        current = self.get(style_id)
        while current is not None and current.style_id not in seen:
            seen.add(current.style_id)
            result.append(current)
            current = self.get(current.based_on)
        self._chains[key] = result
        return result

    def style_child(
        self, style_id: Optional[str], parent_tag: str, tag: str
    ) -> Optional[etree._Element]:
        key = (style_id or "", parent_tag, tag)
        if key in self._children:
            return self._children[key]
        found = None
        for info in self.chain(style_id):
            parent = info.element.find(w(parent_tag))
            if parent is not None:
                found = parent.find(w(tag))
                if found is not None:
                    break
        self._children[key] = found
        return found

    def find_exact(
        self, style_id: Optional[str], name: Optional[str]
    ) -> Optional[StyleInfo]:
        if style_id and style_id in self._infos:
            return self._infos[style_id]
        if name:
            return self._by_name.get(_norm_style_name(name))
        return None

    def normal_style_id(self) -> Optional[str]:
        if self._normal_cached:
            return self._normal_id
        result: Optional[str] = None
        for element in self.root.findall(w("style")):
            style_type = (element.get(w("type")) or "paragraph").lower()
            default = (element.get(w("default")) or "").lower()
            if style_type == "paragraph" and default in ("1", "true", "on"):
                result = element.get(w("styleId"))
                break
        else:
            result = "Normal" if "Normal" in self._infos else None
        self._normal_id = result
        self._normal_cached = True
        return result

    def create_style(self, spec: Any, level: int) -> StyleInfo:
        base_id = str(getattr(spec, "style_id", None) or f"Heading{level}")
        name = str(getattr(spec, "name", None) or f"heading {level}")
        existing = self.find_exact(base_id, name)
        if existing is not None:
            return existing
        style_id = base_id
        suffix = 2
        while style_id in self._infos:
            style_id = f"{base_id}_{suffix}"
            suffix += 1
        raw_size = getattr(spec, "size_half_points", None)
        size = int(raw_size) if raw_size else {1: 32, 2: 26, 3: 24, 4: 22}.get(level, 22)
        normal_id = self.normal_style_id()
        style_el = etree.SubElement(self.root, w("style"))
        style_el.set(w("type"), "paragraph")
        style_el.set(w("styleId"), style_id)
        etree.SubElement(style_el, w("name")).set(w("val"), name)
        if normal_id and normal_id != style_id:
            etree.SubElement(style_el, w("basedOn")).set(w("val"), normal_id)
            etree.SubElement(style_el, w("next")).set(w("val"), normal_id)
        etree.SubElement(style_el, w("qFormat"))
        ppr = etree.SubElement(style_el, w("pPr"))
        etree.SubElement(ppr, w("keepNext"))
        etree.SubElement(ppr, w("keepLines"))
        etree.SubElement(ppr, w("outlineLvl")).set(w("val"), str(level - 1))
        rpr = etree.SubElement(style_el, w("rPr"))
        if bool(getattr(spec, "bold", True)):
            etree.SubElement(rpr, w("b"))
            etree.SubElement(rpr, w("bCs"))
        etree.SubElement(rpr, w("sz")).set(w("val"), str(size))
        etree.SubElement(rpr, w("szCs")).set(w("val"), str(size))
        self.dirty = True
        self._refresh()
        return self._infos[style_id]

    def _refresh(self) -> None:
        infos: Dict[str, StyleInfo] = {}
        by_name: Dict[str, StyleInfo] = {}
        for element in self.root.findall(w("style")):
            style_id = element.get(w("styleId"))
            if not style_id:
                continue
            info = StyleInfo(
                style_id=style_id,
                name=_style_name(element),
                based_on=_style_based_on(element),
                element=element,
            )
            infos[style_id] = info
            for candidate in (
                _norm_style_name(info.name),
                _norm_style_name(info.style_id),
            ):
                by_name.setdefault(candidate, info)
        self._infos = infos
        self._by_name = by_name
        self._children = {}
        self._chains = {}
        self._normal_cached = False


def _norm_style_name(value: Optional[str]) -> str:
    return " ".join((value or "").split()).lower()


def _heading_name_level(value: Optional[str]) -> Optional[int]:
    match = _HEADING_NAME_RE.match(value or "")
    return int(match.group(1)) if match else None


def _outline_from_ppr(element: etree._Element) -> Optional[int]:
    ppr = element.find(w("pPr"))
    if ppr is None:
        return None
    outline = ppr.find(w("outlineLvl"))
    return _int_or_none(outline.get(w("val"))) if outline is not None else None


def _style_name(style_el: etree._Element) -> str:
    name_el = style_el.find(w("name"))
    return (name_el.get(w("val")) or "").strip() if name_el is not None else ""


def _style_based_on(style_el: etree._Element) -> Optional[str]:
    node = style_el.find(w("basedOn"))
    if node is None:
        return None
    return (node.get(w("val")) or "").strip() or None
