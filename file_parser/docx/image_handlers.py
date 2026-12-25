from __future__ import annotations

import copy
from functools import partial
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree

from ..models import PassResult, SkippedItem
from ..passes import PassContext
from ._common import ensure_ancestor_cell_trailing_paragraph
from .bookmarks import BookmarkAllocator
from .cache import JsonCache
from .image_content import (
    _SUMMARY_PREFIX,
    _SCAN_PREFIX,
    _collapse_text,
    _image_mutation,
    _insertion_anchor,
    _make_text_paragraph,
    _mark_first_element,
)
from .image_response import (
    _GENERAL_PROMPT,
    _WHOLE_PAGE_PROMPT,
    _ModelResponseError,
    _blocks_to_elements,
    _general_texts,
    _parse_general_response,
    _parse_page_response,
)
from .image_scan import BodyImage, paragraph_visible_text
from .image_target import _Target
from .table_rebuild import TableHtmlError, table_html_to_ooxml


class ImageRunState:
    """图片趟运行状态：共享缓存、书签、记录与模型调用预算。"""

    def __init__(
        self, ctx: PassContext, result: PassResult, cache: JsonCache,
        bookmarks: BookmarkAllocator,
        paragraph_image_counts: Dict[int, int],
    ) -> None:
        self.result = result
        self.cache = cache
        self.bookmarks = bookmarks
        self.paragraph_image_counts = paragraph_image_counts
        self.skipped_items: List[SkippedItem] = []
        self.unresolved_items: List[SkippedItem] = []
        self.image_records: List[Dict[str, Any]] = []
        self.last_inserted: Dict[int, etree._Element] = {}
        self.max_calls = int(
            getattr(ctx.config, "image_summary_max_calls", 50) or 0)
        self.model_client = ctx.model_client

    def call_model(
        self, *, sha: str, prompt_kind: str, image_path: Path
    ) -> Tuple[Optional[str], str]:
        cache_key = f"{sha}:{prompt_kind}"
        cached = self.cache.get(cache_key)
        if cached is not None:
            self.result.model_calls.cache_hits += 1
            return cached, ""
        if self.model_client is None:
            return None, "未配置模型客户端，保留原图"
        if self.result.model_calls.calls >= self.max_calls:
            return None, (
                f"图片模型调用预算已用尽（image_summary_max_calls={self.max_calls}）"
            )
        self.result.model_calls.calls += 1
        prompt = (
            _WHOLE_PAGE_PROMPT if prompt_kind == "whole_page" else _GENERAL_PROMPT
        )
        try:
            raw = self.model_client.analyze_image(image_path, prompt)
        except Exception as exc:
            self.result.model_calls.failures += 1
            return None, f"模型调用失败: {type(exc).__name__}: {exc}"
        text = str(raw) if raw is not None else ""
        if not text.strip():
            self.result.model_calls.failures += 1
            return None, "模型返回为空"
        return text, ""

    def store_cache(self, sha: str, prompt_kind: str, raw: str) -> None:
        self.cache.set(f"{sha}:{prompt_kind}", raw)

    def add_skipped(
        self, record: Dict[str, Any], target: _Target, status: str,
        reason: str, location: str, unresolved: bool = False,
    ) -> None:
        record.update(
            {"disposition": "unprocessed", "status": status, "reason": reason}
        )
        self.image_records.append(record)
        item = SkippedItem(
            reason=reason, category=target.issue.category, location=location,
            detail={"locator": copy.deepcopy(target.item)},
        )
        if unresolved:
            self.unresolved_items.append(item)
        else:
            self.skipped_items.append(item)
        self.result.notes.append(f"图片处理跳过：{reason}")


def _model_error_status(error: str) -> str:
    if "预算" in error:
        return "budget_exhausted"
    if "未配置模型" in error:
        return "no_model_client"
    return "model_failed"


class _ImageHandler:
    """图片处理策略基类：封装模型调用与响应解析的公共模板步骤。"""

    prompt_kind = ""
    whole_page = False

    def _parse(self, raw: str) -> Dict[str, Any]:
        raise NotImplementedError

    def _skip(
        self, state: ImageRunState, target: _Target, record: Dict[str, Any],
        location: str, status: str, reason: str, *,
        unresolved: bool = False,
    ) -> None:
        state.add_skipped(record, target, status, reason, location, unresolved)

    def _finish(
        self, state: ImageRunState, record: Dict[str, Any],
        locator_item: Dict[str, Any], mutation: str, location: str,
        occ: BodyImage, image_id: str, sha: str, info: Dict[str, Any],
        after: Dict[str, Any],
    ) -> None:
        state.image_records.append(record)
        state.result.mutations.append(_image_mutation(
            locator_item, mutation, location, occ, image_id, sha, info,
            whole_page=self.whole_page, after=after))

    def _request(
        self, state: ImageRunState, target: _Target, record: Dict[str, Any],
        location: str, sha: str, image_path: Path,
    ) -> Tuple[Optional[str], Optional[Dict[str, Any]]]:
        raw, error = state.call_model(
            sha=sha, prompt_kind=self.prompt_kind, image_path=image_path
        )
        if error or raw is None:
            self._skip(state, target, record, location,
                       _model_error_status(error), error or "模型调用失败")
            return None, None
        try:
            parsed = self._parse(raw)
        except _ModelResponseError as exc:
            state.result.model_calls.failures += 1
            self._skip(state, target, record, location,
                       "model_response_invalid", f"模型返回无法解析: {exc}")
            return None, None
        return raw, parsed


class WholePageImageHandler(_ImageHandler):
    """整页扫描图策略：照片追加摘要，其余内容按 blocks 原位重建。"""

    prompt_kind = "whole_page"
    whole_page = True

    def _parse(self, raw: str) -> Dict[str, Any]:
        return _parse_page_response(raw)

    def process(
        self, state: ImageRunState, target: _Target, record: Dict[str, Any],
        location: str, occ: BodyImage, locator_item: Dict[str, Any],
        info: Dict[str, Any], sha: str, image_id: str, token: str,
        image_path: Path,
    ) -> None:
        skip = partial(self._skip, state, target, record, location)

        if paragraph_visible_text(occ.paragraph).strip():
            skip("whole_page_has_text", "整页扫描图段落包含其他文字，未原位替换")
            return
        if state.paragraph_image_counts.get(id(occ.paragraph), 1) > 1:
            skip("whole_page_multiple_images", "整页扫描图段落包含多个图片，未原位替换")
            return

        raw, parsed = self._request(
            state, target, record, location, sha, image_path
        )
        if parsed is None:
            return
        page_kind = parsed["content_kind"]
        if page_kind == "photo":
            state.store_cache(sha, self.prompt_kind, raw)
            summary_text = "图片摘要：" + _collapse_text(parsed.get("summary"))
            marker_id, marker_name = state.bookmarks.allocate(
                f"{_SUMMARY_PREFIX}{token}")
            summary_paragraph = _make_text_paragraph(
                summary_text, bookmark_id=marker_id, bookmark_name=marker_name)
            parent = occ.paragraph.getparent()
            if parent is None:
                skip("not_found", "目标段落缺少父节点，无法追加摘要", unresolved=True)
                return
            anchor = _insertion_anchor(occ.paragraph)
            parent.insert(parent.index(anchor) + 1, summary_paragraph)
            state.last_inserted[id(occ.paragraph)] = summary_paragraph
            state.result.changed = True
            record.update(
                {
                    "disposition": "processed",
                    "status": "ok",
                    "reason": "",
                    "content_kind": "photo",
                    "summary": summary_text,
                    "marker": marker_name,
                    "mutation": "append_image_summary",
                }
            )
            self._finish(
                state, record, locator_item, "append_image_summary", location,
                occ, image_id, sha, info,
                {"content_kind": "photo", "summary": summary_text,
                 "marker": marker_name},
            )
            return

        try:
            elements, block_records = _blocks_to_elements(parsed["blocks"])
        except _ModelResponseError as exc:
            state.result.model_calls.failures += 1
            skip("model_response_invalid", f"模型返回无法还原: {exc}")
            return
        state.store_cache(sha, self.prompt_kind, raw)
        parent = occ.paragraph.getparent()
        if parent is None:
            skip("not_found", "目标段落缺少父节点，无法原位替换", unresolved=True)
            return
        marker_id, marker_name = state.bookmarks.allocate(f"{_SCAN_PREFIX}{token}")
        _mark_first_element(elements, marker_id, marker_name)
        position = parent.index(occ.paragraph)
        parent.remove(occ.paragraph)
        for offset, element in enumerate(elements):
            parent.insert(position + offset, element)
        if elements:
            ensure_ancestor_cell_trailing_paragraph(elements[-1])
        state.result.changed = True
        record.update(
            {
                "disposition": "processed",
                "status": "ok",
                "reason": "",
                "content_kind": page_kind,
                "summary": parsed.get("summary", ""),
                "marker": marker_name,
                "blocks": block_records,
                "mutation": "replace_whole_page_image",
            }
        )
        self._finish(
            state, record, locator_item, "replace_whole_page_image", location,
            occ, image_id, sha, info,
            {"content_kind": page_kind, "summary": parsed.get("summary", ""),
             "marker": marker_name, "blocks": block_records,
             "block_count": len(elements)},
        )


class GeneralImageHandler(_ImageHandler):
    """正文图片策略：摘要/OCR 追加，表格截图可选重建 HTML 表格。"""

    prompt_kind = "general"

    def _parse(self, raw: str) -> Dict[str, Any]:
        return _parse_general_response(raw)

    def process(
        self, state: ImageRunState, target: _Target, record: Dict[str, Any],
        location: str, occ: BodyImage, locator_item: Dict[str, Any],
        info: Dict[str, Any], sha: str, image_id: str, token: str,
        image_path: Path,
    ) -> None:
        skip = partial(self._skip, state, target, record, location)

        raw, parsed = self._request(
            state, target, record, location, sha, image_path
        )
        if parsed is None:
            return
        state.store_cache(sha, self.prompt_kind, raw)
        content_kind = parsed["content_kind"]
        ocr_text, summary_text = _general_texts(parsed)
        ocr_marker_id, ocr_marker_name = state.bookmarks.allocate(
            f"{_SUMMARY_PREFIX}{token}")
        ocr_paragraph = _make_text_paragraph(
            ocr_text, bookmark_id=ocr_marker_id, bookmark_name=ocr_marker_name)
        summary_marker_id, summary_marker_name = state.bookmarks.allocate(
            f"{_SUMMARY_PREFIX}{token}_sum")
        summary_paragraph = _make_text_paragraph(
            summary_text, bookmark_id=summary_marker_id,
            bookmark_name=summary_marker_name)
        appended_elements: List[etree._Element] = [
            ocr_paragraph, summary_paragraph]
        table_rebuilt = False
        if content_kind == "table" and parsed["table_html"]:
            try:
                table = table_html_to_ooxml(parsed["table_html"])
            except TableHtmlError as exc:
                state.result.notes.append(
                    f"图片 {image_id} 表格 HTML 无法转换，仅保留摘要/OCR: {exc}"
                )
                table = None
            if table is not None:
                table_marker_id, table_marker_name = state.bookmarks.allocate(
                    f"{_SUMMARY_PREFIX}{token}_tbl"
                )
                _mark_first_element([table], table_marker_id, table_marker_name)
                appended_elements.append(table)
                table_rebuilt = True
        parent = occ.paragraph.getparent()
        if parent is None:
            skip("not_found", "目标段落缺少父节点，无法追加摘要", unresolved=True)
            return
        anchor = state.last_inserted.get(id(occ.paragraph))
        if anchor is None or anchor.getparent() is None:
            anchor = _insertion_anchor(occ.paragraph)
        insert_at = parent.index(anchor) + 1
        for offset, element in enumerate(appended_elements):
            parent.insert(insert_at + offset, element)
        ensure_ancestor_cell_trailing_paragraph(appended_elements[-1])
        state.last_inserted[id(occ.paragraph)] = appended_elements[-1]
        state.result.changed = True
        record.update(
            {
                "disposition": "processed",
                "status": "ok",
                "reason": "",
                "content_kind": content_kind,
                "summary": summary_text,
                "ocr_text": ocr_text,
                "formula": parsed["formula"],
                "table_rebuilt": table_rebuilt,
                "marker": ocr_marker_name,
                "mutation": "append_image_summary",
            }
        )
        self._finish(
            state, record, locator_item, "append_image_summary", location,
            occ, image_id, sha, info,
            {"content_kind": content_kind, "summary": summary_text,
             "ocr_text": ocr_text, "marker": ocr_marker_name,
             "table_rebuilt": table_rebuilt,
             "table_html": parsed["table_html"] if table_rebuilt else ""},
        )
