from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple

from docx import Document as DocxDocument
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from doc2llm.exceptions import ConfigError, Doc2LLMError, DocSplitError
from doc2llm.fsutil import prepare_dir, prepare_file
from doc2llm.logger import force_utf8_stdio, get_logger

log = get_logger()

_HEADING_STYLE_RE = re.compile(
    r"^(?:heading|标题|標題|titre|titel)\s*([1-6])$",
    re.IGNORECASE,
)
_HEADING_STYLE_ID_RE = re.compile(
    r"^(?:heading|标题|標題)([1-6])$",
    re.IGNORECASE,
)
_ILLEGAL_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def parse_heading_levels(value: str) -> Tuple[int, ...]:
    """Parse ``"1"`` or ``"1,2"`` into sorted unique heading levels."""
    levels = set()
    for chunk in re.split(r"[,，]", value or ""):
        chunk = chunk.strip()
        if not chunk:
            continue
        try:
            level = int(chunk)
        except ValueError as exc:
            raise ConfigError(f"标题层级格式错误: {chunk!r}") from exc
        if not 1 <= level <= 6:
            raise ConfigError(f"标题层级必须在 1~6 之间，收到 {level}")
        levels.add(level)
    if not levels:
        raise ConfigError("标题层级不能为空")
    return tuple(sorted(levels))


def _normalize_levels(levels: Iterable[int]) -> Tuple[int, ...]:
    if isinstance(levels, int):
        levels = (levels,)
    try:
        normalized = tuple(sorted({int(level) for level in levels}))
    except (TypeError, ValueError) as exc:
        raise DocSplitError(f"标题层级格式错误: {levels!r}") from exc
    if not normalized:
        raise DocSplitError("标题层级不能为空")
    if any(level < 1 or level > 6 for level in normalized):
        raise DocSplitError(f"标题层级必须在 1~6 之间，收到 {normalized}")
    return normalized


def _match_heading_name(value: object) -> Optional[int]:
    normalized = " ".join(str(value or "").split())
    for pattern in (_HEADING_STYLE_RE, _HEADING_STYLE_ID_RE):
        match = pattern.match(normalized)
        if match:
            return int(match.group(1))
    return None


def _style_outline_level(style) -> Optional[int]:
    element = getattr(style, "element", None)
    p_pr = getattr(element, "pPr", None)
    outline = getattr(p_pr, "outlineLvl", None) if p_pr is not None else None
    if outline is None:
        return None
    try:
        value = int(outline.val)
    except (TypeError, ValueError):
        return None
    return value + 1 if 0 <= value <= 5 else None


def _style_level_map(doc: DocxDocument) -> dict:
    """Map ``w:pStyle`` values to heading levels using the document's styles."""
    mapping = {}
    for style in doc.styles:
        level = _match_heading_name(getattr(style, "name", ""))
        if level is None:
            level = _match_heading_name(getattr(style, "style_id", ""))
        if level is None:
            level = _style_outline_level(style)
        if level is None:
            continue
        for key in (getattr(style, "style_id", None), getattr(style, "name", None)):
            if key:
                mapping[str(key)] = level
    return mapping


def _heading_level(paragraph: Paragraph, style_levels: dict) -> Optional[int]:
    p_pr = paragraph._p.pPr
    if p_pr is not None and p_pr.pStyle is not None:
        style_id = str(p_pr.pStyle.val or "").strip()
        if style_id in style_levels:
            return style_levels[style_id]
        level = _match_heading_name(style_id)
        if level is not None:
            return level

    style = paragraph.style
    if style is not None:
        for candidate in (getattr(style, "name", ""), getattr(style, "style_id", "")):
            level = _match_heading_name(candidate)
            if level is not None:
                return level
        level = _style_outline_level(style)
        if level is not None:
            return level

    outline = getattr(p_pr, "outlineLvl", None) if p_pr is not None else None
    if outline is not None:
        try:
            value = int(outline.val)
        except (TypeError, ValueError):
            value = -1
        if 0 <= value <= 5:
            return value + 1
    return None


def _text_of_paragraph(element) -> str:
    return " ".join(
        "".join(node.text or "" for node in element.iter(qn("w:t"))).split()
    )


def _heading_sections(
    doc: DocxDocument,
    levels: Sequence[int],
    include_front_matter: bool,
) -> List[Tuple[int, int, Optional[int], str]]:
    body_children = [
        child
        for child in doc.element.body.iterchildren()
        if child.tag != qn("w:sectPr")
    ]
    style_levels = _style_level_map(doc)
    all_headings: List[Tuple[int, int, str]] = []
    for index, child in enumerate(body_children):
        if child.tag != qn("w:p"):
            continue
        paragraph = Paragraph(child, doc.part)
        level = _heading_level(paragraph, style_levels)
        if level is not None:
            all_headings.append((index, level, _text_of_paragraph(child)))
    headings = [item for item in all_headings if item[1] in levels]

    if not headings:
        raise DocSplitError(
            "未找到指定层级的标题: "
            + ", ".join(f"Heading {level}" for level in levels)
        )

    sections: List[Tuple[int, int, Optional[int], str]] = []
    if (
        include_front_matter
        and headings[0][0] > 0
        and _has_visible_content(body_children[: headings[0][0]])
    ):
        sections.append((0, headings[0][0], None, "前置内容"))
    for start, level, text in headings:
        end = len(body_children)
        for next_index, next_level, _next_text in all_headings:
            if next_index <= start:
                continue
            if next_level <= level or next_level in levels:
                end = next_index
                break
        sections.append((start, end, level, text))
    return sections


def _has_visible_content(elements: Sequence[object]) -> bool:
    for element in elements:
        if element.tag == qn("w:tbl") or element.tag == qn("w:altChunk"):
            return True
        if element.tag == qn("w:p"):
            if _text_of_paragraph(element):
                return True
            if element.find(f".//{qn('w:drawing')}") is not None:
                return True
            if element.find(f".//{qn('w:pict')}") is not None:
                return True
    return False


def _safe_stem(text: str, level: Optional[int], fallback: str) -> str:
    cleaned = _ILLEGAL_FILENAME_RE.sub("_", text or "")
    cleaned = " ".join(cleaned.split()).strip(" .")
    if cleaned:
        return cleaned[:80]
    if level is not None:
        return f"{fallback}_H{level}"
    return fallback


def _prune_body(doc: DocxDocument, start: int, end: int) -> None:
    body = doc.element.body
    children = [
        child for child in body.iterchildren() if child.tag != qn("w:sectPr")
    ]
    for index, child in enumerate(children):
        if index < start or index >= end:
            body.remove(child)


def split_docx_by_headings(
    source: Path,
    output_dir: Optional[Path] = None,
    levels: Iterable[int] = (1,),
    *,
    include_front_matter: bool = True,
    overwrite: bool = True,
) -> List[Path]:
    """Split a docx into one file per matching heading.

    A section starts at a heading whose level is in ``levels`` and ends before
    the next matching heading. Content before the first matching heading can be
    written as a separate front-matter file.
    """
    source = Path(source).expanduser()
    if not source.is_file():
        raise DocSplitError(f"docx 文件不存在: {source}")
    if source.suffix.lower() != ".docx":
        raise DocSplitError(f"仅支持 .docx 文件: {source}")
    source = source.resolve()

    normalized_levels = _normalize_levels(levels)
    if output_dir is None:
        name = _safe_stem(source.stem, None, "document")
        output_dir = Path(".doc2llm") / f"{name}_split"
        output_root = Path.cwd()
    else:
        output_dir = Path(output_dir).expanduser()
        output_root = output_dir.parent

    doc = DocxDocument(str(source))
    sections = _heading_sections(doc, normalized_levels, include_front_matter)
    output_dir = prepare_dir(output_dir, output_root)
    source_abs = source

    outputs: List[Path] = []
    for order, (start, end, level, title) in enumerate(sections, start=1):
        if level is None:
            name = f"{order:03d}_{_safe_stem(title, None, '前置内容')}.docx"
        else:
            name = f"{order:03d}_H{level}_{_safe_stem(title, level, 'section')}.docx"
        target = prepare_file(output_dir / name, output_dir)
        try:
            same_file = target.exists() and os.path.samefile(target, source_abs)
        except OSError:
            same_file = False
        if target == source_abs or same_file:
            raise DocSplitError(f"切分输出会覆盖源文件: {target}")
        if target.exists() and not overwrite:
            raise DocSplitError(f"目标文件已存在: {target}")

        shutil.copyfile(source, target)
        part = DocxDocument(str(target))
        _prune_body(part, start, end)
        part.save(str(target))
        outputs.append(target)
        log.info("已切分: {} -> {}", title or "前置内容", target)

    log.debug("共切分 {} 个文档，标题层级={}", len(outputs), normalized_levels)
    return outputs


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doc2llm-split",
        description="按指定标题层级切分 docx 文档",
    )
    parser.add_argument("docx", type=Path, help="待切分的 .docx 文件")
    parser.add_argument(
        "-l",
        "--levels",
        required=True,
        help="切分标题层级，如 1 或 1,2；范围 1~6",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="输出目录；默认 .doc2llm/<docx 名>_split",
    )
    parser.add_argument(
        "--include-front-matter",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="是否输出首个匹配标题前的前置内容",
    )
    parser.add_argument(
        "--overwrite",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="目标文件已存在时是否覆盖",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    force_utf8_stdio()
    args = build_parser().parse_args(argv)
    try:
        levels = parse_heading_levels(args.levels)
        outputs = split_docx_by_headings(
            args.docx,
            args.output_dir,
            levels,
            include_front_matter=args.include_front_matter,
            overwrite=args.overwrite,
        )
    except (Doc2LLMError, OSError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 2

    for path in outputs:
        print(path)
    print(f"共切分 {len(outputs)} 个文档: {outputs[0].parent}")
    return 0


if __name__ == "__main__":
    sys.exit(main())