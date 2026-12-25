from __future__ import annotations

import copy
import os
import shutil
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple, Union

from docx import Document as DocxDocument
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from doc2llm.exceptions import DocSplitError
from doc2llm.fsutil import prepare_dir, prepare_file
from doc2llm.split import (
    _heading_level,
    _heading_sections,
    _normalize_levels,
    _prune_body,
    _safe_stem,
    _style_level_map,
    parse_heading_levels,
)


def _section_ancestor_headings(
    doc: DocxDocument,
    sections: Sequence[Tuple[int, int, Optional[int], str]],
) -> Dict[int, List[object]]:
    section_levels: Dict[int, int] = {}
    for start, _end, level, _title in sections:
        if level is not None and level > 1:
            section_levels[start] = level
    if not section_levels:
        return {}

    body_children = [
        child
        for child in doc.element.body.iterchildren()
        if child.tag != qn("w:sectPr")
    ]
    style_levels = _style_level_map(doc)
    latest_by_level: Dict[int, object] = {}
    ancestors: Dict[int, List[object]] = {}
    last_index = max(section_levels)
    for index, child in enumerate(body_children):
        if index > last_index:
            break
        section_level = section_levels.get(index)
        if section_level is not None:
            ancestors[index] = [
                latest_by_level[level]
                for level in sorted(latest_by_level)
                if level < section_level
            ]
        if child.tag != qn("w:p"):
            continue
        level = _heading_level(Paragraph(child, doc.part), style_levels)
        if level is None:
            continue
        for existing in [key for key in latest_by_level if key > level]:
            del latest_by_level[existing]
        latest_by_level[level] = child
    return ancestors


def split_docx_by_levels(
    source: Path,
    levels: Union[str, int, Iterable[int]],
    output_dir: Optional[Path] = None,
    *,
    include_front_matter: bool = True,
    overwrite: bool = True,
    carry_parent_headings: bool = True,
) -> List[Path]:
    """Split a docx by heading levels and keep parent headings in each part."""
    source = Path(source).expanduser()
    if not source.is_file():
        raise DocSplitError(f"docx 文件不存在: {source}")
    if source.suffix.lower() != ".docx":
        raise DocSplitError(f"仅支持 .docx 文件: {source}")
    source = source.resolve()

    normalized_levels = _normalize_levels(
        parse_heading_levels(levels) if isinstance(levels, str) else levels
    )
    if output_dir is None:
        name = _safe_stem(source.stem, None, "document")
        output_dir = Path(".doc2llm") / f"{name}_split"
        output_root = Path.cwd()
    else:
        output_dir = Path(output_dir).expanduser()
        output_root = output_dir.parent

    doc = DocxDocument(str(source))
    sections = _heading_sections(
        doc, normalized_levels, include_front_matter
    )
    ancestors = (
        _section_ancestor_headings(doc, sections)
        if carry_parent_headings
        else {}
    )
    output_dir = prepare_dir(output_dir, output_root)
    source_abs = source

    outputs: List[Path] = []
    for order, (start, end, level, title) in enumerate(sections, start=1):
        if level is None:
            name = f"{order:03d}_{_safe_stem(title, None, '前置内容')}.docx"
        else:
            name = (
                f"{order:03d}_H{level}_"
                f"{_safe_stem(title, level, 'section')}.docx"
            )
        target = prepare_file(output_dir / name, output_dir)
        try:
            same_file = target.exists() and os.path.samefile(
                target, source_abs
            )
        except OSError:
            same_file = False
        if target == source_abs or same_file:
            raise DocSplitError(f"切分输出会覆盖源文件: {target}")
        if target.exists() and not overwrite:
            raise DocSplitError(f"目标文件已存在: {target}")

        shutil.copyfile(source, target)
        part = DocxDocument(str(target))
        _prune_body(part, start, end)
        for offset, heading in enumerate(ancestors.get(start, [])):
            part.element.body.insert(offset, copy.deepcopy(heading))
        part.save(str(target))
        outputs.append(target)
    return outputs
