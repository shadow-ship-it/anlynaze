from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Callable, Dict, Iterator, List, Optional, Tuple

from lxml import etree

from ..xmlutil import R_NS, local_name, w
from ._common import WRAPPER_TAGS as _WRAPPER_TAGS, choose_alternate

A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
V_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"
WP_EXTENT_LOCAL = "extent"
R_EMBED = f"{{{R_NS}}}embed"
R_LINK = f"{{{R_NS}}}link"
R_ID = f"{{{R_NS}}}id"

_INLINE_SKIP_TAGS = {w("p"), w("txbxContent")}
_EXCLUDED_ANCESTOR_LOCALS = {
    "txbxContent",
    "object",
    "textbox",
    "chart",
    "relIds",
    "OLEObject",
}
_DRAWING_EXCLUDE_LOCALS = {"chart", "relIds", "OLEObject", "txbxContent"}
_PICT_EXCLUDE_LOCALS = {"object"}

_WHOLE_PAGE_WIDTH_RATIO = 0.75
_WHOLE_PAGE_HEIGHT_RATIO = 0.70
_EMU_PER_TWIP = 635
_DEFAULT_PAGE_TWIPS = (11906, 16838)
_DEFAULT_MARGIN_TWIPS = 1440

_VML_SIZE_RE = re.compile(
    r"(width|height)\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*([a-z%]*)",
    re.IGNORECASE,
)
_VML_UNIT_EMU = {
    "pt": 12700,
    "in": 914400,
    "cm": 360000,
    "mm": 36000,
    "px": 9525,
    "": 9525,
}


@dataclass
class BodyImage:
    paragraph_index: int
    run_index: int
    occurrence: int
    element: str
    rel_id: str
    media_part: str
    paragraph: etree._Element
    container: etree._Element
    node: etree._Element
    cell_path: Optional[List[List[int]]] = None
    table_index: Optional[int] = None
    nested_table_path: Optional[List[int]] = None
    whole_page: bool = False

    def to_locator_item(self) -> Dict[str, Any]:
        return {
            "part": "document",
            "paragraph": self.paragraph_index,
            "run": self.run_index,
            "occurrence": self.occurrence,
            "element": self.element,
            "rel_id": self.rel_id,
            "media": self.media_part,
            "cell_path": (
                [list(step) for step in self.cell_path]
                if self.cell_path is not None
                else None
            ),
            "whole_page": bool(self.whole_page),
            "table_index": self.table_index,
            "nested_table_path": list(self.nested_table_path or []),
        }


def paragraph_visible_text(paragraph: etree._Element) -> str:
    return _collect_text(paragraph)


def scan_body_images(
    body: etree._Element,
    *,
    media_lookup: Optional[Callable[[str], str]] = None,
) -> List[BodyImage]:
    lookup = media_lookup or (lambda _rel_id: "")
    content_w, content_h = _page_content_emu(body)
    state = {"paragraph": 0, "top_table": 0}
    results: List[BodyImage] = []

    def process_paragraph(
        paragraph: etree._Element, table_ctx: Optional[Dict[str, Any]]
    ) -> None:
        paragraph_index = state["paragraph"]
        state["paragraph"] += 1
        candidates: List[Dict[str, Any]] = []
        run_counter = -1

        def collect(
            container: etree._Element, element_kind: str, run_index: int
        ) -> None:
            if element_kind == "drawing":
                nodes = _select_tagged(container, A_BLIP, _DRAWING_EXCLUDE_LOCALS)
                attr_names = (R_EMBED, R_LINK)
            else:
                nodes = _select_tagged(container, V_IMAGEDATA, _PICT_EXCLUDE_LOCALS)
                attr_names = (R_ID, R_EMBED)
            for node in nodes:
                if _has_excluded_ancestor(node, paragraph):
                    continue
                rel_id = node.get(attr_names[0]) or node.get(attr_names[1]) or ""
                candidates.append({
                    "element": element_kind, "rel_id": rel_id,
                    "run_index": run_index, "container": container, "node": node,
                })

        def walk_inline(node: etree._Element, run_index: int) -> None:
            nonlocal run_counter
            for child in node:
                if not isinstance(child.tag, str):
                    continue
                tag = child.tag
                if tag in _INLINE_SKIP_TAGS:
                    continue
                if local_name(tag) == "AlternateContent":
                    branch = choose_alternate(child)
                    if branch is not None:
                        walk_inline(branch, run_index)
                    continue
                if tag == w("r"):
                    run_counter += 1
                    walk_inline(child, run_counter)
                elif tag == w("drawing"):
                    collect(child, "drawing", run_index)
                elif tag == w("pict"):
                    collect(child, "pict", run_index)
                elif tag != w("object"):
                    walk_inline(child, run_index)

        walk_inline(paragraph, -1)
        if not candidates:
            return

        has_text = bool(_collect_text(paragraph).strip())
        cell_path = table_ctx["cell_path"] if table_ctx is not None else None
        table_index = (
            table_ctx["top_table_index"] if table_ctx is not None else None
        )
        nested_path = (
            list(table_ctx["nested_table_path"]) if table_ctx is not None else []
        )
        for occurrence, candidate in enumerate(candidates):
            rel_id = str(candidate["rel_id"] or "")
            item = BodyImage(
                paragraph_index=paragraph_index,
                run_index=int(candidate["run_index"]),
                occurrence=occurrence,
                element=str(candidate["element"]),
                rel_id=rel_id,
                media_part=lookup(rel_id) if rel_id else "",
                paragraph=paragraph,
                container=candidate["container"],
                node=candidate["node"],
                cell_path=(
                    [list(step) for step in cell_path]
                    if cell_path is not None else None
                ),
                table_index=table_index, nested_table_path=nested_path,
            )
            if len(candidates) == 1 and not has_text:
                extent = _extent_emu(item.container, item.element)
                if extent is not None:
                    width, height = extent
                    if (width >= content_w * _WHOLE_PAGE_WIDTH_RATIO
                            and height >= content_h * _WHOLE_PAGE_HEIGHT_RATIO):
                        item.whole_page = True
            results.append(item)

    def process_table(
        table: etree._Element, parent_ctx: Optional[Dict[str, Any]]
    ) -> None:
        if parent_ctx is None:
            top_index = state["top_table"]
            state["top_table"] += 1
            base_cell_path: List[List[int]] = []
            nested_path: List[int] = []
        else:
            top_index = int(parent_ctx["top_table_index"])
            base_cell_path = [list(step) for step in parent_ctx["cell_path"]]
            nested_index = int(parent_ctx["next_nested"])
            parent_ctx["next_nested"] += 1
            nested_path = list(parent_ctx["nested_table_path"]) + [nested_index]
        for row_index, row in enumerate(_iter_tagged(table, w("tr"))):
            for cell_index, cell in enumerate(_iter_tagged(row, w("tc"))):
                walk_container(cell, {
                    "top_table_index": top_index,
                    "cell_path": [list(step) for step in base_cell_path]
                    + [[row_index, cell_index]],
                    "nested_table_path": list(nested_path),
                    "next_nested": 0,
                })

    def walk_container(
        container: etree._Element, table_ctx: Optional[Dict[str, Any]]
    ) -> None:
        for child in container:
            if not isinstance(child.tag, str):
                continue
            if child.tag == w("p"):
                process_paragraph(child, table_ctx)
            elif child.tag == w("tbl"):
                process_table(child, table_ctx)
            elif child.tag in _WRAPPER_TAGS:
                walk_container(child, table_ctx)

    walk_container(body, None)
    return results


def _selected_descendants(node: etree._Element) -> Iterator[etree._Element]:
    for child in node:
        if not isinstance(child.tag, str):
            continue
        if local_name(child.tag) == "AlternateContent":
            branch = choose_alternate(child)
            if branch is not None:
                yield from _selected_descendants(branch)
            continue
        yield child
        yield from _selected_descendants(child)


def _select_tagged(
    node: etree._Element, target_tag: str, exclude_locals: set
) -> List[etree._Element]:
    matches: List[etree._Element] = []
    for descendant in _selected_descendants(node):
        if local_name(descendant.tag) in exclude_locals:
            return []
        if descendant.tag == target_tag:
            matches.append(descendant)
    return matches


def _has_excluded_ancestor(node: etree._Element, stop: etree._Element) -> bool:
    current = node
    while current is not None:
        if local_name(current.tag) in _EXCLUDED_ANCESTOR_LOCALS:
            return True
        if current is stop:
            break
        current = current.getparent()
    return False


def _collect_text(node: etree._Element) -> str:
    pieces: List[str] = []

    def walk(current: etree._Element) -> None:
        for child in current:
            if not isinstance(child.tag, str):
                continue
            name = local_name(child.tag)
            if name in ("txbxContent", "drawing", "pict", "object"):
                continue
            if child.tag == w("t"):
                pieces.append(child.text or "")
            else:
                walk(child)

    walk(node)
    return "".join(pieces)


def _parse_int_attr(
    element: Optional[etree._Element], attr: str, default: int
) -> int:
    if element is None:
        return default
    raw = element.get(w(attr))
    try:
        return int(str(raw).strip()) if raw is not None else default
    except (TypeError, ValueError):
        return default


def _page_content_emu(body: etree._Element) -> Tuple[int, int]:
    page_w, page_h = _DEFAULT_PAGE_TWIPS
    margin_l = margin_r = margin_t = margin_b = _DEFAULT_MARGIN_TWIPS
    sect = None
    for node in body.iter(w("sectPr")):
        sect = node
    if sect is not None:
        pg_sz = sect.find(w("pgSz"))
        if pg_sz is not None:
            page_w = _parse_int_attr(pg_sz, "w", page_w)
            page_h = _parse_int_attr(pg_sz, "h", page_h)
        pg_mar = sect.find(w("pgMar"))
        if pg_mar is not None:
            margin_l = _parse_int_attr(pg_mar, "left", margin_l)
            margin_r = _parse_int_attr(pg_mar, "right", margin_r)
            margin_t = _parse_int_attr(pg_mar, "top", margin_t)
            margin_b = _parse_int_attr(pg_mar, "bottom", margin_b)
    content_w = max(1, page_w - margin_l - margin_r)
    content_h = max(1, page_h - margin_t - margin_b)
    return content_w * _EMU_PER_TWIP, content_h * _EMU_PER_TWIP


def _vml_style_size_emu(style: str) -> Optional[Tuple[int, int]]:
    width_emu = height_emu = None
    for match in _VML_SIZE_RE.finditer(style or ""):
        factor = _VML_UNIT_EMU.get(match.group(3).lower())
        if factor is None:
            continue
        try:
            emu = int(float(match.group(2)) * factor)
        except ValueError:
            continue
        if match.group(1).lower() == "width":
            width_emu = emu
        else:
            height_emu = emu
    if width_emu is None or height_emu is None:
        return None
    return width_emu, height_emu


def _extent_emu(
    container: etree._Element, element_kind: str
) -> Optional[Tuple[int, int]]:
    if element_kind != "drawing":
        for node in _selected_descendants(container):
            if local_name(node.tag) == "shape":
                size = _vml_style_size_emu(node.get("style") or "")
                if size is not None:
                    return size
        return None
    for node in _selected_descendants(container):
        if local_name(node.tag) != WP_EXTENT_LOCAL:
            continue
        try:
            cx = int(str(node.get("cx")).strip())
            cy = int(str(node.get("cy")).strip())
        except (TypeError, ValueError):
            continue
        if cx > 0 and cy > 0:
            return cx, cy
    return None


def _iter_tagged(
    container: etree._Element, target_tag: str
) -> Iterator[etree._Element]:
    for child in container:
        if not isinstance(child.tag, str):
            continue
        if child.tag == target_tag:
            yield child
        elif child.tag in _WRAPPER_TAGS:
            yield from _iter_tagged(child, target_tag)
