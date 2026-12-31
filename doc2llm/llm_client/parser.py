from __future__ import annotations

import json
import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional

from pydantic import ValidationError

from doc2llm.exceptions import SchemaValidationError
from doc2llm.logger import get_logger
from doc2llm.schema import FigureBlock, PageResult, SourceRef, TableBlock

log = get_logger()

_FENCE_RE = re.compile(r"```(?:json)?\s*(.*?)```", re.DOTALL | re.IGNORECASE)
_ITEM_TEXT_KEYS = (
    "text",
    "content",
    "item",
    "value",
    "title",
    "label",
    "body",
    "items",
)


def _list_item_text(item: Any) -> str:
    if isinstance(item, str):
        return item
    if item is None or isinstance(item, bool):
        return ""
    if isinstance(item, (int, float)):
        return str(item)
    if isinstance(item, dict):
        for key in _ITEM_TEXT_KEYS:
            if key in item:
                text = _list_item_text(item[key])
                if text:
                    return text
        runs = item.get("runs")
        if isinstance(runs, list):
            text = "".join(_list_item_text(run) for run in runs)
            if text:
                return text
        if len(item) == 1:
            only = next(iter(item.values()))
            if isinstance(only, str):
                return only
        return ""
    if isinstance(item, (list, tuple)):
        return " ".join(
            text for text in (_list_item_text(child) for child in item) if text
        )
    return ""


def _normalize_list_items(data: Dict[str, Any]) -> bool:
    """Coerce model list items such as {"text": ...} into plain strings."""
    blocks = data.get("blocks")
    if not isinstance(blocks, list):
        return False
    changed = False
    for block in blocks:
        if not isinstance(block, dict) or block.get("type") != "list":
            continue
        items = block.get("items")
        if items is None:
            continue
        candidates = items if isinstance(items, list) else [items]
        normalized = []
        for item in candidates:
            text = _list_item_text(item)
            if text:
                normalized.append(text)
        if normalized != items:
            block["items"] = normalized
            changed = True
    return changed


_KNOWN_BLOCK_TYPES = frozenset(
    {"heading", "paragraph", "list", "table", "figure", "page_break"}
)


def _coerce_unknown_block_types(data: Dict[str, Any]) -> List[str]:
    """Rewrite block types the model invented, keeping their content.

    One unknown tag fails validation for the whole reply, and repairing it
    costs a full regeneration. The payload decides the replacement: items mean
    a list, table markup means a table, a level means a heading, an image
    reference means a figure, anything else is body text.
    """
    blocks = data.get("blocks")
    if not isinstance(blocks, list):
        return []
    coerced: List[str] = []
    for block in blocks:
        if not isinstance(block, dict):
            continue
        block_type = block.get("type")
        if block_type in _KNOWN_BLOCK_TYPES:
            continue
        if "items" in block:
            replacement = "list"
        elif "<table" in str(block.get("html") or "").lower():
            replacement = "table"
        elif "level" in block:
            replacement = "heading"
        elif block.get("image_id") or block.get("image_path"):
            replacement = "figure"
        else:
            replacement = "paragraph"
        block["type"] = replacement
        coerced.append(f"{block_type!r}->{replacement}")
    return coerced


@dataclass(frozen=True)
class FigureSummary:
    image_id: str
    caption: str
    summary: str
    ocr_text: str = ""


@dataclass(frozen=True)
class TableResult:
    table_id: str
    html: str
    header_rows: Optional[int] = None
    caption: str = ""
    ended_with_partial_row: Optional[bool] = None


def extract_json_text(raw: str) -> str:
    if not raw or not raw.strip():
        raise SchemaValidationError("模型返回为空")
    text = raw.strip()
    fence = _FENCE_RE.search(text)
    if fence:
        text = fence.group(1).strip()
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end <= start:
        raise SchemaValidationError("模型返回中未找到 JSON 对象")
    return text[start : end + 1]


def load_json(raw: str) -> Dict[str, Any]:
    text = extract_json_text(raw)
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise SchemaValidationError(f"JSON 解析失败: {exc}") from exc
    except RecursionError as exc:
        raise SchemaValidationError("JSON 嵌套过深，已拒绝解析") from exc
    if not isinstance(data, dict):
        raise SchemaValidationError("JSON 顶层必须是对象")
    return data


# 候选块编号形如 p7-11（layout 生成），模型偶尔会把它误写进正文或表格。
_BLOCK_ID_TOKEN_RE = re.compile(r"(?<![\w-])p\d{1,3}-\d{1,3}(?![\w-])")


def _strip_block_id_tokens(text: str) -> str:
    cleaned = _BLOCK_ID_TOKEN_RE.sub(" ", text or "")
    return " ".join(cleaned.split())


def _strip_leaked_block_ids(page: PageResult) -> None:
    """Remove candidate block-id tokens the model echoed into text content."""
    kept: List[Any] = []
    for block in page.blocks:
        if block.type in ("heading", "paragraph"):
            had_text = bool((block.text or "").strip() or block.runs)
            block.text = _strip_block_id_tokens(block.text)
            for run in block.runs:
                run.text = _BLOCK_ID_TOKEN_RE.sub(" ", run.text or "")
            if not block.text.strip() and not any(
                run.text.strip() for run in block.runs
            ):
                if (block.source and block.source.block_ids) or not had_text:
                    # 有 source 时 hybrid 模式会用 PDF 原文回填；
                    # 原本就无文本的块交给 _validate_blocks 报错。
                    kept.append(block)
                else:
                    log.debug("块 {} 仅含候选编号，已丢弃", block.id or "?")
                continue
        elif block.type == "list":
            had_text = bool(block.items)
            block.items = [
                item for item in (_strip_block_id_tokens(i) for i in block.items) if item
            ]
            if not block.items:
                if (block.source and block.source.block_ids) or not had_text:
                    # 有 source 时合法；原本就为空的列表交给校验报错。
                    kept.append(block)
                else:
                    log.debug("列表 {} 仅含候选编号，已丢弃", block.id or "?")
                continue
        kept.append(block)
    page.blocks = kept


_CONTENT_BLOCK_TYPES = ("heading", "paragraph", "list", "table", "figure")


def _drop_empty_blocks(page: PageResult) -> None:
    """Drop blocks that carry neither text nor a source reference.

    Such blocks render as nothing in Word, so spending a repair call on the
    whole reply only to delete them is pure latency.
    """
    kept: List[Any] = []
    dropped: List[str] = []
    for block in page.blocks:
        if block.type in ("heading", "paragraph"):
            empty = not (
                block.text.strip()
                or block.runs
                or (block.source and block.source.block_ids)
            )
        elif block.type == "list":
            empty = not (block.items or (block.source and block.source.block_ids))
        elif block.type == "figure":
            empty = not (block.image_id or (block.source and block.source.bbox))
        else:
            empty = False
        if empty:
            dropped.append(f"{block.id or '?'}（{block.type}）")
            continue
        kept.append(block)

    if not dropped:
        return
    if not any(block.type in _CONTENT_BLOCK_TYPES for block in kept):
        raise SchemaValidationError(
            "页面没有可用内容块，空块：" + "、".join(dropped)
        )
    log.warning(
        "第 {} 页丢弃 {} 个无内容块：{}",
        page.page,
        len(dropped),
        "、".join(dropped),
    )
    page.blocks = kept


def _validate_blocks(page: PageResult) -> None:
    for block in page.blocks:
        if block.type == "table":
            if not isinstance(block.html, str) or "<table" not in block.html.lower():
                raise SchemaValidationError(
                    f"块 {block.id or '?'}（table）的 html 非法"
                )


def normalize_page(page: PageResult, expected_page: int) -> PageResult:
    if page.page != expected_page:
        log.warning(
            "模型返回页码 {} 与请求页码 {} 不一致，已按请求页码修正",
            page.page,
            expected_page,
        )
        page.page = expected_page

    _strip_leaked_block_ids(page)

    used_ids = set()
    table_index = 0
    figure_index = 0
    for index, block in enumerate(page.blocks):
        base_id = block.id or f"p{expected_page}-b{index + 1}"
        block_id = base_id
        suffix = 2
        while block_id in used_ids:
            block_id = f"{base_id}-{suffix}"
            suffix += 1
        used_ids.add(block_id)
        block.id = block_id

        if block.source is None:
            block.source = SourceRef(page=expected_page)
        elif block.source.page is None:
            block.source.page = expected_page

        if isinstance(block, TableBlock):
            table_index += 1
            if not block.table_id:
                block.table_id = f"t-p{expected_page}-{table_index}"
            # Local image paths are assigned by the pipeline after cropping.
            block.images = {}

        if isinstance(block, FigureBlock):
            figure_index += 1
            # Local image paths are assigned by the pipeline after cropping.
            # Never let model output point the reader at an arbitrary file.
            block.image_path = None
            if not block.image_id and block.source and block.source.bbox:
                block.image_id = f"img-p{expected_page}-m{figure_index}"

    _drop_empty_blocks(page)
    _validate_blocks(page)
    return page


def parse_page_result(raw: str, expected_page: int) -> PageResult:
    data = load_json(raw)
    if "page" not in data:
        data["page"] = expected_page
    coerced = _coerce_unknown_block_types(data)
    if coerced:
        log.warning(
            "第 {} 页有 {} 个块类型非法，已按内容改写：{}",
            expected_page,
            len(coerced),
            "、".join(coerced),
        )
    if _normalize_list_items(data):
        log.warning(
            "第 {} 页的 list.items 不是字符串数组，已从对象/嵌套结构中提取文本",
            expected_page,
        )
    try:
        page = PageResult.model_validate(data)
    except ValidationError as exc:
        raise SchemaValidationError(_format_validation_error(exc)) from exc
    except RecursionError as exc:
        raise SchemaValidationError("页面 JSON 嵌套过深，已拒绝解析") from exc
    return normalize_page(page, expected_page)


def parse_pages_result(
    raw: str, expected_pages: List[int]
) -> Dict[int, PageResult]:
    """Parse a multi-page reply; every requested page must appear exactly once."""
    if not expected_pages:
        raise SchemaValidationError("未请求任何页面")
    data = load_json(raw)
    entries = data.get("pages")
    if entries is None:
        if "blocks" not in data:
            raise SchemaValidationError("多页返回缺少 pages 数组")
        entries = [data]
    if not isinstance(entries, list):
        raise SchemaValidationError("pages 必须是数组")
    if len(entries) != len(expected_pages):
        raise SchemaValidationError(
            f"pages 数量 {len(entries)} 与请求页数 {len(expected_pages)} 不一致"
        )

    expected = set(expected_pages)
    parsed: Dict[int, PageResult] = {}
    for index, entry in enumerate(entries):
        if not isinstance(entry, dict):
            raise SchemaValidationError(f"pages[{index}] 必须是对象")
        raw_page = entry.get("page")
        if raw_page is None:
            page_no = expected_pages[index]
        else:
            try:
                page_no = int(raw_page)
            except (TypeError, ValueError) as exc:
                raise SchemaValidationError(
                    f"pages[{index}].page 不是整数: {raw_page!r}"
                ) from exc
        if page_no not in expected:
            raise SchemaValidationError(f"返回了未请求的页码 {page_no}")
        if page_no in parsed:
            raise SchemaValidationError(f"页码 {page_no} 重复出现")
        entry = dict(entry)
        entry["page"] = page_no
        coerced = _coerce_unknown_block_types(entry)
        if coerced:
            log.warning(
                "第 {} 页有 {} 个块类型非法，已按内容改写：{}",
                page_no,
                len(coerced),
                "、".join(coerced),
            )
        if _normalize_list_items(entry):
            log.warning(
                "第 {} 页的 list.items 不是字符串数组，已从对象/嵌套结构中提取文本",
                page_no,
            )
        try:
            page = PageResult.model_validate(entry)
        except ValidationError as exc:
            raise SchemaValidationError(
                f"第 {page_no} 页" + _format_validation_error(exc)
            ) from exc
        except RecursionError as exc:
            raise SchemaValidationError(
                f"第 {page_no} 页 JSON 嵌套过深，已拒绝解析"
            ) from exc
        parsed[page_no] = normalize_page(page, page_no)

    missing = [page_no for page_no in expected_pages if page_no not in parsed]
    if missing:
        raise SchemaValidationError(
            "模型返回缺少页码: " + ", ".join(str(page_no) for page_no in missing)
        )
    return parsed


def parse_figure_summary(
    raw: str, expected_image_id: Optional[str] = None
) -> FigureSummary:
    data = load_json(raw)
    summary = str(data.get("summary") or "").strip()
    if not summary:
        raise SchemaValidationError("图片摘要 JSON 缺少非空 summary")
    image_id = str(data.get("image_id") or "").strip()
    if expected_image_id and image_id and image_id != expected_image_id:
        log.warning(
            "图片摘要返回的 image_id={} 与请求 {} 不一致，已使用请求编号",
            image_id,
            expected_image_id,
        )
    return FigureSummary(
        image_id=expected_image_id or image_id,
        caption=str(data.get("caption") or "").strip(),
        summary=summary,
        ocr_text=str(data.get("ocr_text") or "").strip(),
    )


def _optional_bool(value: Any) -> Optional[bool]:
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        if value == 1:
            return True
        if value == 0:
            return False
        return None
    text = str(value).strip().lower()
    if text in ("true", "yes", "1", "是", "有"):
        return True
    if text in ("false", "no", "0", "否", "无"):
        return False
    return None


def parse_table_result(
    raw: str, expected_table_id: Optional[str] = None
) -> TableResult:
    data = load_json(raw)
    html = str(data.get("html") or "").strip()
    if "<table" not in html.lower():
        raise SchemaValidationError("表格识别 JSON 的 html 必须包含 <table> 元素")
    table_id = str(data.get("table_id") or "").strip()
    if expected_table_id and table_id and table_id != expected_table_id:
        log.warning(
            "表格识别返回的 table_id={} 与请求 {} 不一致，已使用请求编号",
            table_id,
            expected_table_id,
        )
    header_rows: Optional[int] = None
    raw_rows = data.get("header_rows")
    if raw_rows is not None:
        try:
            parsed = int(raw_rows)
        except (TypeError, ValueError):
            parsed = None
        if parsed is not None and 0 <= parsed <= 10:
            header_rows = parsed
    ended_with_partial_row = _optional_bool(
        data.get("ended_with_partial_row")
    )
    return TableResult(
        table_id=expected_table_id or table_id,
        html=html,
        header_rows=header_rows,
        caption=str(data.get("caption") or "").strip(),
        ended_with_partial_row=ended_with_partial_row,
    )


def _format_validation_error(exc: ValidationError) -> str:
    parts = []
    for error in exc.errors()[:8]:
        loc = ".".join(str(item) for item in error.get("loc", ()))
        parts.append(f"{loc}: {error.get('msg')}")
    return "页面 JSON 校验失败: " + "; ".join(parts)


def dump_page_result(page: PageResult) -> str:
    return json.dumps(
        page.model_dump(mode="json", exclude_none=True),
        ensure_ascii=False,
        indent=2,
    )


def load_page_result(path_text: str, page_no: int) -> PageResult:
    try:
        page = PageResult.model_validate_json(path_text)
    except ValidationError as exc:
        raise SchemaValidationError(
            f"缓存页面 JSON 损坏（第 {page_no} 页）: {_format_validation_error(exc)}"
        ) from exc
    except RecursionError as exc:
        raise SchemaValidationError(
            f"缓存页面 JSON 嵌套过深（第 {page_no} 页），已拒绝解析"
        ) from exc
    return page