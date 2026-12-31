# -*- coding: utf-8 -*-
"""Word 检测：python-docx 结构化检查 + Word/WPS COM 读取大纲与分页。"""

import hashlib
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .checks import Checks
from .constants import (
    BODY_STYLE_KEYS,
    DEFAULT_BODY_PT,
    HEADING_STYLE_RE,
    TITLE_STYLE_KEYS,
    WD_ACTIVE_END_PAGE_NUMBER,
    WD_ALIGN_CENTER,
    WD_UNDEFINED,
    WD_WITHIN_TABLE,
)
from .deps import (
    Document,
    HAS_COM,
    HAS_DOCX,
    WD_ALIGN_PARAGRAPH,
    pythoncom,
    qn,
    win32com,
)
from .errors import CheckError
from .headings import heading_text_cue
from .logging_setup import LOG
from .models import Issue, _error_reason
from .utils import _norm_name

_A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_V_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"
_W_DRAWING = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing"
_W_PICT = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pict"

# wdInlineShapePicture / wdInlineShapeLinkedPicture
_WD_INLINE_PICTURE_TYPES = (3, 4)
# msoLinkedPicture / msoPicture
_MSO_PICTURE_TYPES = (11, 13)


# ---------------------------------------------------------------------------
# .docx 结构化检测
# ---------------------------------------------------------------------------
def _style_outline_level(style: Any) -> Optional[int]:
    seen = set()
    while style is not None:
        key = id(style.element)
        if key in seen:
            break
        seen.add(key)
        p_pr = style.element.find(qn("w:pPr"))
        if p_pr is not None:
            node = p_pr.find(qn("w:outlineLvl"))
            if node is not None:
                try:
                    return int(node.get(qn("w:val")))
                except (TypeError, ValueError):
                    pass
        style = style.base_style
    return None


def _paragraph_outline_level(paragraph: Any) -> Optional[int]:
    p_pr = paragraph._p.pPr
    if p_pr is not None:
        node = p_pr.find(qn("w:outlineLvl"))
        if node is not None:
            try:
                return int(node.get(qn("w:val")))
            except (TypeError, ValueError):
                pass
    return _style_outline_level(paragraph.style)


def _style_kind(paragraph: Any) -> str:
    """heading / title / body / other。"""
    name = paragraph.style.name if paragraph.style is not None else ""
    outline = _paragraph_outline_level(paragraph)
    if outline is not None and 0 <= outline <= 8:
        return "heading"
    if HEADING_STYLE_RE.search(name or ""):
        return "heading"
    key = _norm_name(name)
    if key in TITLE_STYLE_KEYS:
        return "title"
    if key in BODY_STYLE_KEYS or key.startswith("正文"):
        return "body"
    return "other"


def _run_font_size(run: Any) -> Optional[float]:
    size = run.font.size
    if size is not None:
        return size.pt
    style = run.style
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        if style.font.size is not None:
            return style.font.size.pt
        style = style.base_style
    return None


def _run_bold(run: Any) -> bool:
    if run.bold is not None:
        return bool(run.bold)
    style = run.style
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        if style.font.bold is not None:
            return bool(style.font.bold)
        style = style.base_style
    return False


def _estimate_body_size(doc: Any) -> float:
    counter: Counter = Counter()
    for paragraph in doc.paragraphs:
        if not paragraph.text.strip():
            continue
        if _style_kind(paragraph) != "body":
            continue
        for run in paragraph.runs:
            text = run.text.strip()
            if not text:
                continue
            size = _run_font_size(run)
            if size:
                counter[round(size * 2) / 2] += len(text)
    if not counter:
        return DEFAULT_BODY_PT
    return float(counter.most_common(1)[0][0])


def _load_numbering_root(path: Path) -> Any:
    import zipfile

    from file_parser.xmlutil import parse_xml

    try:
        with zipfile.ZipFile(path) as zf:
            if "word/numbering.xml" not in zf.namelist():
                return None
            return parse_xml(
                zf.read("word/numbering.xml"), "word/numbering.xml"
            )
    except Exception:
        return None


def _docx_rule_heading_issues(structure: Any, numbering_root: Any) -> List[Issue]:
    from file_parser.docx.heading_rule import analyze_heading_rules
    from file_parser.docx.toc import hash_paragraph_text

    analysis = analyze_heading_rules(
        structure, numbering_root=numbering_root
    )
    issues: List[Issue] = []
    for paragraph in structure.paragraphs:
        decision = analysis.decisions.get(paragraph.index)
        if decision is None or not decision.is_heading or decision.level is None:
            continue
        if (
            paragraph.style_kind == "heading"
            and paragraph.heading_level == decision.level
        ):
            continue
        snippet = paragraph.visible_text
        if len(snippet) > 40:
            snippet = snippet[:40] + "…"
        locator: Dict[str, Any] = {
            "kind": "paragraph",
            "part": "document",
            "in_table": False,
            "index": paragraph.index,
            "text_hash": hash_paragraph_text(paragraph.raw_text),
            "source": "rule_heading",
            "rule_level": decision.level,
            "rule_raw": decision.raw,
            "rule_score": round(decision.score, 4),
            "rule_family": decision.family,
            "reasons": list(decision.reasons),
        }
        para_id = paragraph.element.get(
            "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
        )
        if para_id:
            locator["para_id"] = para_id
        issues.append(Issue(
            category="heading_as_body",
            location="第 %d 段" % (paragraph.index + 1),
            detail="纯规则识别标题（%d 级，得分 %.2f）：%s" % (
                decision.level, decision.score, snippet
            ),
            locator=locator,
        ))
    return issues


def _docx_heading_issues(
    doc: Any,
    *,
    rule_inference: bool = False,
    numbering_root: Any = None,
) -> List[Issue]:
    from file_parser.docx.toc import (
        hash_paragraph_text,
        scan_heading_structure,
    )

    issues: List[Issue] = []
    body = getattr(getattr(doc, "element", None), "body", None)
    if body is None:
        return issues
    styles_root = None
    try:
        styles_root = doc.styles.element
    except Exception:
        styles_root = None
    structure = scan_heading_structure(body, styles_root)
    body_size = structure.body_size
    toc_detected = (
        structure.toc_kind != "none" and bool(structure.toc_entries)
    )
    if rule_inference and not toc_detected:
        return _docx_rule_heading_issues(structure, numbering_root)

    toc_region = set(structure.toc_region)
    targets: Dict[int, List[Dict[str, Any]]] = {}
    for entry in structure.toc_entries:
        target = entry.get("target_paragraph")
        if isinstance(target, int):
            targets.setdefault(target, []).append(entry)

    candidates: List[Dict[str, Any]] = []
    for paragraph in structure.paragraphs:
        if paragraph.generated or not paragraph.visible_text:
            continue
        if paragraph.index in toc_region:
            continue
        target_entries = targets.get(paragraph.index) or []
        toc_level: Optional[int] = None
        toc_anchor = ""
        toc_level_source = ""
        toc_pending = False
        if target_entries:
            levels = {
                int(item["level"])
                for item in target_entries
                if item.get("level")
            }
            if len(levels) == 1:
                toc_level = next(iter(levels))
            if paragraph.heading_level is not None:
                if toc_level is not None and paragraph.heading_level == toc_level:
                    continue
                if toc_level is None:
                    continue
            toc_pending = True
            toc_anchor = next(
                (
                    str(item.get("anchor") or "")
                    for item in target_entries
                    if item.get("anchor")
                ),
                "",
            )
            toc_level_source = next(
                (
                    str(item.get("level_source") or "")
                    for item in target_entries
                    if item.get("level_source")
                ),
                "",
            )

        reasons: List[str] = []
        if paragraph.style_kind == "body":
            size = paragraph.size or body_size
            reasons = heading_text_cue(
                paragraph.visible_text,
                bold=paragraph.bold,
                size=size,
                body_size=body_size,
                centered=paragraph.centered,
            )
        if not reasons and not toc_pending:
            continue
        if toc_pending:
            if toc_level is not None:
                if paragraph.heading_level is None:
                    reasons = reasons + ["目录目标待处理"]
                else:
                    reasons = reasons + [
                        "目录目标为 %d 级，当前为 %d 级"
                        % (toc_level, paragraph.heading_level)
                    ]
            else:
                reasons = reasons + ["目录目标层级冲突"]
        snippet = paragraph.visible_text
        if len(snippet) > 40:
            snippet = snippet[:40] + "…"
        if toc_pending and paragraph.heading_level is not None:
            detail = "标题层级与目录不一致（%s）：%s" % (
                "、".join(reasons), snippet
            )
        else:
            detail = "疑似标题被标成正文（%s）：%s" % (
                "、".join(reasons), snippet
            )
        locator: Dict[str, Any] = {
            "kind": "paragraph",
            "part": "document",
            "in_table": False,
            "index": paragraph.index,
            "text_hash": hash_paragraph_text(paragraph.raw_text),
        }
        para_id = paragraph.element.get(
            "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
        )
        if para_id:
            locator["para_id"] = para_id
        locator["source"] = "toc_target" if toc_pending else "heading_cue"
        locator["reasons"] = list(reasons)
        if toc_level is not None:
            locator["toc_level"] = toc_level
        if toc_anchor:
            locator["toc_anchor"] = toc_anchor
        if toc_level_source:
            locator["toc_level_source"] = toc_level_source
        if toc_pending and paragraph.heading_level is not None:
            locator["current_level"] = paragraph.heading_level
        issue = Issue(
            category="heading_as_body",
            location="第 %d 段" % (paragraph.index + 1),
            detail=detail,
            locator=locator,
        )
        if toc_detected and not toc_pending:
            issue.severity = "info"
            issue.role = "info"
        candidates.append(
            {
                "issue": issue,
                "index": paragraph.index,
            }
        )
        issues.append(candidates[-1]["issue"])

    if structure.toc_kind != "none" and structure.toc_entries:
        issues.append(Issue(
            category="toc",
            severity="info",
            location="目录",
            detail=(
                ("自动目录" if structure.toc_kind == "auto" else "手动目录")
                + "，共 %d 条" % len(structure.toc_entries)
            ),
            locator={
                "kind": "toc",
                "toc_kind": structure.toc_kind,
                "entries": [
                    {
                        "text": entry.get("text", ""),
                        "level": entry.get("level"),
                        "anchor": entry.get("anchor"),
                        "bookmark": entry.get("bookmark"),
                        "target_paragraph": entry.get("target_paragraph"),
                        "manual_indent": entry.get("manual_indent"),
                        "level_source": entry.get("level_source"),
                    }
                    for entry in structure.toc_entries
                ],
                "region_paragraphs": list(structure.toc_region),
            },
        ))
    return issues


def _resolve_docx_media_part(doc: Any, rel_id: str) -> str:
    if not rel_id:
        return ""
    try:
        rel = doc.part.rels.get(rel_id)
    except Exception:
        rel = None
    if rel is None:
        return ""
    if getattr(rel, "is_external", False):
        return ""
    try:
        part = rel.target_part
        partname = str(getattr(part, "partname", "") or "")
    except Exception:
        return ""
    return partname.lstrip("/")


def _docx_image_items(doc: Any) -> List[Dict[str, Any]]:
    """扫描正文流图片（含表格/嵌套表格单元），排除文本框/图表/SmartArt/OLE。"""
    from file_parser.docx.image_scan import scan_body_images

    occurrences = scan_body_images(
        doc.element.body,
        media_lookup=lambda rel_id: _resolve_docx_media_part(doc, rel_id),
    )
    return [item.to_locator_item() for item in occurrences]


def _docx_image_count(doc: Any) -> int:
    """统计正文中的图片：内嵌、浮动图片以及 VML 图片。"""
    return len(_docx_image_items(doc))


def _docx_image_issues(doc: Any) -> List[Issue]:
    items = _docx_image_items(doc)
    count = len(items)
    if not count:
        return []
    whole_page = sum(1 for item in items if item.get("whole_page"))
    detail = "文档包含 %d 张图片（含内嵌/浮动图片，未做内容检测）" % count
    if whole_page:
        detail += "，其中整页扫描图 %d 张" % whole_page
    return [Issue(
        category="word_images",
        location="文档正文",
        detail=detail,
        locator={"kind": "images", "items": items},
    )]


def _compact_table_digest(text: str) -> str:
    compact = "".join(
        ch for ch in str(text or "")
        if not ch.isspace() and ord(ch) >= 32
    )
    if not compact:
        return ""
    return "sha1:" + hashlib.sha1(compact.encode("utf-8")).hexdigest()


def _docx_table_fingerprint(table: Any) -> str:
    try:
        chunks = [
            node.text or "" for node in table._tbl.iter(qn("w:t"))
        ]
    except Exception:
        return ""
    return _compact_table_digest("".join(chunks))


def _on_off_enabled(node: Any) -> bool:
    raw = node.get(qn("w:val"))
    if raw is None or not str(raw).strip():
        return True
    return str(raw).strip().lower() not in ("0", "false", "off")


def _table_first_row_repeated_header(table: Any) -> bool:
    rows = table._tbl.findall(qn("w:tr"))
    if not rows:
        return False
    tr_pr = rows[0].find(qn("w:trPr"))
    if tr_pr is None:
        return False
    header = tr_pr.find(qn("w:tblHeader"))
    return header is not None and _on_off_enabled(header)


def _table_has_page_break_after_content(table: Any) -> bool:
    """启发式跨页判断：表内出现分页标记且此前已有表格内容。"""
    content_tags = {
        qn("w:t"),
        qn("w:drawing"),
        qn("w:pict"),
        qn("w:object"),
        qn("w:oMath"),
        qn("w:oMathPara"),
    }
    break_tags = {qn("w:lastRenderedPageBreak"), qn("w:pageBreakBefore")}
    has_content = False
    for node in table._tbl.iter():
        tag = getattr(node, "tag", None)
        if tag in break_tags:
            if tag == qn("w:pageBreakBefore") and not _on_off_enabled(node):
                continue
            if has_content:
                return True
            continue
        if tag in content_tags:
            if tag == qn("w:t"):
                if (node.text or "").strip():
                    has_content = True
            else:
                has_content = True
    return False


def _docx_cross_page_issues(doc: Any) -> List[Issue]:
    """无 Word COM 时的启发式跨页表格检测。"""
    issues: List[Issue] = []
    for index, table in enumerate(doc.tables, 1):
        if not _table_has_page_break_after_content(table):
            continue
        if _table_first_row_repeated_header(table):
            continue
        locator: Dict[str, Any] = {
            "kind": "table",
            "part": "document",
            "table_index": index - 1,
            "cell_path": [],
            "nested_table_index": None,
            "nested_table_path": [],
        }
        fingerprint = _docx_table_fingerprint(table)
        if fingerprint:
            locator["table_fingerprint"] = fingerprint
        issues.append(Issue(
            category="cross_page_table",
            location="表格 %d" % index,
            detail="表格疑似跨页（检测到 lastRenderedPageBreak/pageBreakBefore），"
                   "表头未设置重复标题行",
            locator=locator,
        ))
    return issues


def _docx_table_exists_issues(doc: Any) -> List[Issue]:
    """table_exists 检测项：每个顶层表格都标记为问题。"""
    issues: List[Issue] = []
    for index, table in enumerate(doc.tables, 1):
        locator: Dict[str, Any] = {
            "kind": "table",
            "part": "document",
            "table_index": index - 1,
            "cell_path": [],
            "nested_table_index": None,
            "nested_table_path": [],
        }
        fingerprint = _docx_table_fingerprint(table)
        if fingerprint:
            locator["table_fingerprint"] = fingerprint
        issues.append(Issue(
            category="table_exists",
            location="表格 %d" % index,
            detail="文档包含顶层表格（table_exists 存在即标记）",
            locator=locator,
        ))
    return issues


def _nested_table_issues(doc: Any) -> List[Issue]:
    issues: List[Issue] = []

    def walk(table: Any, parent_label: str, cell_label: str,
             found: List[str]) -> None:
        for row_index, row in enumerate(table.rows, 1):
            seen = set()
            for col_index, cell in enumerate(row.cells, 1):
                key = id(cell._tc)
                if key in seen:
                    continue
                seen.add(key)
                for child in cell.tables:
                    child_key = id(child._tbl)
                    if child_key in found:
                        continue
                    found.append(child_key)
                    here = "%s 第%d行第%d列" % (cell_label, row_index, col_index)
                    walk(child, parent_label, here, found)

    for index, table in enumerate(doc.tables, 1):
        found: List[str] = []
        walk(table, "表格 %d" % index, "表格 %d" % index, found)
        if found:
            locator: Dict[str, Any] = {
                "kind": "table",
                "part": "document",
                "table_index": index - 1,
                "cell_path": [],
                "nested_table_index": None,
                "nested_table_path": [],
            }
            fingerprint = _docx_table_fingerprint(table)
            if fingerprint:
                locator["table_fingerprint"] = fingerprint
            issues.append(Issue(
                category="nested_table",
                location="表格 %d" % index,
                detail="表格内包含 %d 个嵌套表格（仅统计直接/间接嵌套）" % len(found),
                locator=locator,
            ))
    return issues


# ---------------------------------------------------------------------------
# Word COM：直接在原始文档（含 .doc/.wps）上读取大纲级别与分页，避免转换损失
# ---------------------------------------------------------------------------
def _com_flag(value: Any) -> Optional[bool]:
    try:
        number = int(value)
    except (TypeError, ValueError):
        return None
    if number == WD_UNDEFINED:
        return None
    return number != 0


def _com_font_size(font: Any) -> Optional[float]:
    try:
        value = float(font.Size)
    except (TypeError, ValueError, AttributeError):
        return None
    if value == WD_UNDEFINED or value <= 0 or value >= 1000:
        return None
    return value


def _com_style_kind(style_name: str, outline: Optional[int]) -> str:
    if outline is not None and 1 <= outline <= 9:
        return "heading"
    if HEADING_STYLE_RE.search(style_name or ""):
        return "heading"
    key = _norm_name(style_name)
    if key in TITLE_STYLE_KEYS:
        return "title"
    if key in BODY_STYLE_KEYS or key.startswith("正文"):
        return "body"
    return "other"


def _com_paragraph_records(doc: Any) -> List[Dict[str, Any]]:
    """读取正文段落的大纲级别、样式、字号、加粗、居中。"""
    records: List[Dict[str, Any]] = []
    total = int(doc.Paragraphs.Count)
    for index in range(1, total + 1):
        try:
            paragraph = doc.Paragraphs.Item(index)
            rng = paragraph.Range
            text = (rng.Text or "")
        except Exception:
            continue
        text = (text.replace("\r", "").replace("\x07", "")
                .replace("\x0b", " ").strip())
        if not text:
            continue
        try:
            in_table = bool(rng.Information(WD_WITHIN_TABLE))
        except Exception:
            in_table = False
        if in_table:
            continue

        try:
            outline = int(paragraph.OutlineLevel)
        except Exception:
            outline = None
        try:
            style_name = paragraph.Style.NameLocal or ""
        except Exception:
            style_name = ""
        try:
            centered = int(paragraph.Alignment) == WD_ALIGN_CENTER
        except Exception:
            centered = False

        size = _com_font_size(rng.Font)
        bold = _com_flag(rng.Font.Bold)
        if size is None:
            try:
                size = _com_font_size(paragraph.Style.Font)
            except Exception:
                size = None
        if bold is None:
            try:
                bold = _com_flag(paragraph.Style.Font.Bold)
            except Exception:
                bold = None

        records.append({
            "index": index,
            "text": text,
            "kind": _com_style_kind(style_name, outline),
            "size": size,
            "bold": bool(bold),
            "centered": centered,
        })
    return records


def _com_heading_issues(doc: Any) -> List[Issue]:
    records = _com_paragraph_records(doc)
    counter: Counter = Counter()
    for record in records:
        if record["kind"] != "body" or not record["size"]:
            continue
        counter[round(record["size"] * 2) / 2] += len(record["text"])
    body_size = float(counter.most_common(1)[0][0]) if counter else DEFAULT_BODY_PT

    issues: List[Issue] = []
    for record in records:
        if record["kind"] != "body":
            continue
        size = record["size"] or body_size
        reasons = heading_text_cue(record["text"], bold=record["bold"],
                                   size=size, body_size=body_size,
                                   centered=record["centered"])
        if not reasons:
            continue
        text = record["text"]
        issues.append(Issue(
            category="heading_as_body",
            location="第 %d 段" % record["index"],
            detail="疑似标题被标成正文（%s）：%s" % (
                "、".join(reasons), text[:40] + ("…" if len(text) > 40 else "")
            ),
        ))
    return issues


def _com_image_count(doc: Any) -> int:
    count = 0
    for collection, types in (
            ("InlineShapes", _WD_INLINE_PICTURE_TYPES),
            ("Shapes", _MSO_PICTURE_TYPES)):
        try:
            shapes = getattr(doc, collection)
            total = int(shapes.Count)
        except Exception:
            continue
        for index in range(1, total + 1):
            try:
                if int(shapes.Item(index).Type) in types:
                    count += 1
            except Exception:
                continue
    return count


def _com_image_issues(doc: Any) -> List[Issue]:
    count = _com_image_count(doc)
    if not count:
        return []
    return [Issue(
        category="word_images",
        location="文档正文",
        detail="文档包含 %d 张图片（含内嵌/浮动图片，未做内容检测）" % count,
    )]


def _com_cross_page_issues(doc: Any) -> List[Issue]:
    issues: List[Issue] = []
    total = int(doc.Tables.Count)
    for index in range(1, total + 1):
        try:
            table = doc.Tables.Item(index)
            rows = int(table.Rows.Count)
            if rows < 1:
                continue
            first = int(table.Rows.Item(1).Range.Information(WD_ACTIVE_END_PAGE_NUMBER))
            last = int(table.Rows.Item(rows).Range.Information(WD_ACTIVE_END_PAGE_NUMBER))
        except Exception:
            continue
        if last <= first:
            continue
        header_repeated = False
        try:
            header_repeated = bool(int(table.Rows.Item(1).HeadingFormat))
        except Exception:
            pass
        if not header_repeated:
            locator: Dict[str, Any] = {
                "kind": "table",
                "part": "document",
                "table_index": index - 1,
                "cell_path": [],
                "nested_table_index": None,
                "nested_table_path": [],
            }
            try:
                fingerprint = _compact_table_digest(table.Range.Text)
            except Exception:
                fingerprint = ""
            if fingerprint:
                locator["table_fingerprint"] = fingerprint
            issues.append(Issue(
                category="cross_page_table",
                location="表格 %d" % index,
                detail="表格跨越第 %d 页至第 %d 页，表头未设置重复标题行" % (first, last),
                locator=locator,
            ))
    return issues


class WordSession:
    """复用 Word COM 进程；仅在需要时启动。"""

    def __init__(self) -> None:
        self.app = None
        self.wps = None
        self.pythoncom = None
        self.failed = False
        self.disabled = False
        self._keepalive = None
        self._wps_keepalive = None

    @property
    def available(self) -> bool:
        return not self.failed and not self.disabled and HAS_COM

    def ensure(self) -> Any:
        if self.app is not None:
            return self.app
        if self.disabled:
            raise CheckError("已通过 --no-word-com 禁用 Word/WPS COM")
        if self.failed or not HAS_COM:
            raise CheckError(
                "未安装 pywin32，无法调用 Word/WPS COM；请运行 "
                "pip install pywin32"
            )
        try:
            if pythoncom is not None:
                pythoncom.CoInitialize()
                self.pythoncom = pythoncom
            self.app = win32com.client.DispatchEx("Word.Application")
            self.app.Visible = False
            try:
                self.app.DisplayAlerts = 0
            except Exception:
                pass
            try:
                self.app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass
            # Word 隐藏模式下关闭最后一个文档后可能自行退出，保留一个空文档维持进程
            try:
                self._keepalive = self.app.Documents.Add()
            except Exception:
                self._keepalive = None
        except Exception as exc:
            self.failed = True
            raise CheckError("无法启动 Word COM：%s" % exc)
        return self.app

    def _close_doc(self, doc: Any) -> None:
        if doc is None:
            return
        try:
            doc.Close(0)
        except Exception:
            pass

    def _reset_word(self) -> None:
        app = self.app
        self.app = None
        self._keepalive = None
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    def ensure_wps(self) -> Any:
        if self.wps is not None:
            return self.wps
        if self.disabled:
            raise CheckError("已通过 --no-word-com 禁用 Word/WPS COM")
        if not HAS_COM:
            raise CheckError("未安装 pywin32，无法调用 WPS COM")
        try:
            self.wps = win32com.client.DispatchEx("KWps.Application")
            self.wps.Visible = False
            try:
                self.wps.DisplayAlerts = 0
            except Exception:
                pass
            try:
                self.wps.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass
            try:
                self._wps_keepalive = self.wps.Documents.Add()
            except Exception:
                self._wps_keepalive = None
        except Exception as exc:
            self.wps = None
            raise CheckError("无法启动 WPS COM：%s" % exc)
        return self.wps

    def _reset_wps(self) -> None:
        app = self.wps
        self.wps = None
        self._wps_keepalive = None
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    def _wps_convert(self, src: Path, dst: Path) -> None:
        app = self.ensure_wps()
        doc = None
        try:
            doc = app.Documents.Open(str(src), ReadOnly=True)
            try:
                doc.SaveAs2(str(dst), 12)  # wdFormatXMLDocument
            except Exception:
                doc.SaveAs(str(dst), 12)
        finally:
            self._close_doc(doc)
        if not dst.exists():
            raise CheckError("WPS 未能把文档转换为 .docx")

    def convert_to_docx(self, src: Path, workdir: Path) -> Path:
        dst = workdir / (src.stem + ".docx")
        doc = None
        try:
            app = self.ensure()
        except CheckError:
            app = None
        if app is None:
            self._wps_convert(src, dst)
            if not dst.exists() or dst.stat().st_size == 0:
                raise CheckError("无法把 %s 转换为 .docx" % src.name)
            return dst
        try:
            doc = app.Documents.Open(str(src), ReadOnly=True,
                                     AddToRecentFiles=False)
            try:
                doc.SaveAs2(str(dst), 12)
            except Exception:
                doc.SaveAs(str(dst), 12)
        except Exception as word_exc:
            LOG.debug("%s 用 Word 转换失败，尝试 WPS：%s", src.name, word_exc)
            self._reset_word()
            try:
                self._wps_convert(src, dst)
            except Exception as wps_exc:
                raise CheckError(
                    "Word 转换失败：%s；WPS 转换失败：%s"
                    % (_error_reason(word_exc), _error_reason(wps_exc))
                ) from wps_exc
        finally:
            self._close_doc(doc)
        if not dst.exists() or dst.stat().st_size == 0:
            raise CheckError("无法把 %s 转换为 .docx" % src.name)
        return dst

    def _open_analyze(self, app: Any, path: Path,
                      headings: bool = True,
                      cross_page: bool = True,
                      images: bool = True) -> List[Issue]:
        """打开文档，读取段落大纲级别、表格分页与图片，返回问题列表。"""
        doc = None
        try:
            doc = app.Documents.Open(str(path), ReadOnly=True,
                                     AddToRecentFiles=False)
            try:
                doc.Repaginate()
            except Exception:
                pass
            issues: List[Issue] = []
            if headings:
                issues.extend(_com_heading_issues(doc))
            if cross_page:
                issues.extend(_com_cross_page_issues(doc))
            if images:
                issues.extend(_com_image_issues(doc))
            return issues
        finally:
            self._close_doc(doc)

    def analyze_original(self, path: Path, headings: bool = True,
                         cross_page: bool = True,
                         images: bool = True) -> List[Issue]:
        """直接在原始 .doc/.wps 上检测，避免转换造成的样式与分页损失。

        优先尝试与文件格式匹配的应用：.wps 先用 WPS，其余先用 Word；
        失败时再尝试另一个应用。
        """
        order = ("wps", "word") if path.suffix.lower() == ".wps" else ("word", "wps")
        errors: List[str] = []
        for kind in order:
            try:
                if kind == "wps":
                    app = self.ensure_wps()
                else:
                    app = self.ensure()
            except CheckError as exc:
                errors.append("%s：%s" % (kind, exc))
                continue
            try:
                return self._open_analyze(app, path, headings=headings,
                                          cross_page=cross_page,
                                          images=images)
            except Exception as exc:  # noqa: BLE001
                LOG.debug("%s 直接读取失败 %s: %s", kind, path, exc)
                errors.append("%s：%s" % (kind, exc))
                if kind == "wps":
                    self._reset_wps()
                else:
                    self._reset_word()
        raise CheckError("无法直接读取 %s（%s）" % (path.name, "；".join(errors)))

    def cross_page_tables(self, path: Path) -> List[Issue]:
        app = self.ensure()
        doc = None
        try:
            doc = app.Documents.Open(str(path), ReadOnly=True,
                                     AddToRecentFiles=False)
            try:
                doc.Repaginate()
            except Exception:
                pass
            return _com_cross_page_issues(doc)
        except Exception:
            self._reset_word()
            raise
        finally:
            self._close_doc(doc)

    def close(self) -> None:
        for doc in (self._keepalive, self._wps_keepalive):
            if doc is not None:
                try:
                    doc.Close(0)
                except Exception:
                    pass
        self._keepalive = None
        self._wps_keepalive = None
        for app in (self.app, self.wps):
            if app is None:
                continue
            try:
                app.Quit()
            except Exception:
                pass
        self.app = None
        self.wps = None
        if self.pythoncom is not None:
            try:
                self.pythoncom.CoUninitialize()
            except Exception:
                pass
            self.pythoncom = None


def inspect_word(path: Path, workdir: Path, word: WordSession,
                 checks: Optional[Checks] = None) -> Tuple[List[Issue], List[str]]:
    if not HAS_DOCX:
        raise CheckError("缺少 python-docx，请运行 pip install python-docx")
    if checks is None:
        checks = Checks()

    ext = path.suffix.lower()
    issues: List[Issue] = []
    notes: List[str] = []

    if ext == ".docx":
        doc = Document(str(path))
        if checks.headings:
            rule_inference = bool(
                getattr(checks, "heading_rule_inference", False)
            )
            numbering_root = (
                _load_numbering_root(path) if rule_inference else None
            )
            issues.extend(_docx_heading_issues(
                doc,
                rule_inference=rule_inference,
                numbering_root=numbering_root,
            ))
        if checks.nested_enabled():
            issues.extend(_nested_table_issues(doc))
        if checks.exists_enabled():
            issues.extend(_docx_table_exists_issues(doc))
        if checks.images:
            issues.extend(_docx_image_issues(doc))
        if checks.cross_page_enabled():
            if word.available:
                try:
                    issues.extend(word.cross_page_tables(path))
                except Exception as exc:
                    LOG.debug("跨页表格检测失败 %s: %s", path, exc)
                    notes.append("Word COM 跨页表格检测失败：%s" % exc)
                    issues.extend(_docx_cross_page_issues(doc))
                    notes.append(
                        "已使用启发式跨页表格检测"
                        "（lastRenderedPageBreak/pageBreakBefore）"
                    )
            else:
                issues.extend(_docx_cross_page_issues(doc))
                notes.append(
                    "Word COM 不可用，已使用启发式跨页表格检测"
                    "（lastRenderedPageBreak/pageBreakBefore）"
                )
        return issues, notes

    # .doc / .wps：标题、表格分页与图片直接在原文件上用 COM 读取，不做转换
    direct_needed = checks.headings or checks.cross_page_enabled() or checks.images
    direct_ok = False
    if direct_needed:
        if word.available:
            try:
                if (checks.headings and checks.cross_page_enabled()
                        and checks.images):
                    # 保持默认调用形式，兼容只实现 analyze_original(path) 的对象
                    issues.extend(word.analyze_original(path))
                else:
                    issues.extend(word.analyze_original(
                        path, headings=checks.headings,
                        cross_page=checks.cross_page_enabled(),
                        images=checks.images))
                direct_ok = True
            except Exception as exc:  # noqa: BLE001
                LOG.debug("直接读取失败 %s: %s", path, exc)
                notes.append("直接读取原始文档失败：%s" % exc)
        else:
            notes.append("Word/WPS COM 不可用，无法直接读取原始文档")

    # 嵌套/存在表格：python-docx 无法解析 .doc/.wps，仍需转换为 .docx
    nested_needed = checks.nested_enabled()
    exists_needed = checks.exists_enabled()
    nested_ok = False
    exists_ok = False
    image_fallback_ok = False
    need_convert = (
        nested_needed or exists_needed or (checks.images and not direct_ok)
    )
    if need_convert:
        try:
            inspect_path = word.convert_to_docx(path, workdir)
            doc = Document(str(inspect_path))
            if nested_needed:
                issues.extend(_nested_table_issues(doc))
                nested_ok = True
            if exists_needed:
                issues.extend(_docx_table_exists_issues(doc))
                exists_ok = True
            if checks.images and not direct_ok:
                # COM 不可用时，退回到转换后的 .docx 统计图片
                issues.extend(_docx_image_issues(doc))
                image_fallback_ok = True
        except Exception as exc:  # noqa: BLE001
            LOG.debug("转换检测失败 %s: %s", path, exc)
            if nested_needed:
                notes.append("嵌套表格检测失败（需转换为 .docx）：%s" % exc)
            elif exists_needed:
                notes.append("存在表格检测失败（需转换为 .docx）：%s" % exc)
            else:
                notes.append("图片检测失败（需转换为 .docx）：%s" % exc)

    requested_failed = (
        (direct_needed and not direct_ok and not image_fallback_ok)
        or (nested_needed and not nested_ok)
        or (exists_needed and not exists_ok))
    if (requested_failed and not direct_ok and not nested_ok
            and not exists_ok and not image_fallback_ok):
        reasons = notes or ["未获取到具体原因"]
        raise CheckError(
            "无法检测 %s：%s" % (path.name, "；".join(reasons))
        )
    return issues, notes
