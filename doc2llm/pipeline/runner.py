from __future__ import annotations

import time
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

from doc2llm.cache import PageCache, SummaryCache
from doc2llm.config import Config, parse_page_spec
from doc2llm.document import align_page, demote_body_like_headings
from doc2llm.document.assembly import build_document
from doc2llm.document.headings import promote_document_title
from doc2llm.document.image_headings import apply_image_heading_plan_b
from doc2llm.docx_writer import DocxWriter
from doc2llm.exceptions import (
    LLMCallError,
    PDFParseError,
    PageProcessError,
    SchemaValidationError,
)
from doc2llm.formats import open_input_documents
from doc2llm.fsutil import existing_file_within, prepare_dir
from doc2llm.llm_client.client import LLMClient
from doc2llm.llm_client.parser import FigureSummary
from doc2llm.logger import get_logger, setup_logging
from doc2llm.pdf2img.annotator import annotate_page
from doc2llm.pdf2img.layout import (
    _table_regions,
    decide_page_mode,
    extract_layout,
)
from doc2llm.pdf2img.renderer import PageRenderer, RenderedPage
from doc2llm.pdf2img.toc import TocEntry, detect_toc_pages, parse_toc
from doc2llm.pipeline.batching import (
    PagePlan,
    estimate_page_tokens,
    page_ends_with_table,
    plan_batches,
)
from doc2llm.pipeline.common import _write_json
from doc2llm.pipeline.code_tables import CodeTableWorkflowMixin
from doc2llm.pipeline.context import ContextWorkflowMixin
from doc2llm.pipeline.decompose import TableWorkflowMixin, table_html_is_placeholder
from doc2llm.pipeline.figures import FigureWorkflowMixin
from doc2llm.pipeline.pages import PageWorkflowMixin, fix_table_continuation_marks
from doc2llm.pipeline.reporting import ReportingWorkflowMixin
from doc2llm.pipeline.state import HeadingStack, PipelineResult, RunStats
from doc2llm.pipeline.timing import StageTimer
from doc2llm.schema import FigureBlock, HeadingBlock, PageResult, TableBlock, Warning
from doc2llm.split import split_docx_by_headings

log = get_logger()


@dataclass
class _PreparedPage:
    plan: PagePlan
    rendered: RenderedPage
    annotated_path: Path
    context: dict
    cache_key: Optional[str]
    page_json_path: Path


@dataclass
class _BatchOutcome:
    pages: Dict[int, PageResult]
    newly_extracted: Set[int]
    failed: Set[int]


class Pipeline(
    PageWorkflowMixin,
    TableWorkflowMixin,
    CodeTableWorkflowMixin,
    FigureWorkflowMixin,
    ContextWorkflowMixin,
    ReportingWorkflowMixin,
):
    """Orchestrates page extraction, enrichment and Word generation."""

    def __init__(self, cfg: Config) -> None:
        cfg.validate()
        cfg.require_runtime()
        self.cfg = cfg
        self.run_dir = cfg.safe_run_dir()
        self.pages_dir = prepare_dir(self.run_dir / "pages", self.run_dir)
        self.images_dir = prepare_dir(self.run_dir / "images", self.run_dir)
        self.annotated_dir = prepare_dir(self.run_dir / "annotated", self.run_dir)
        self.figures_dir = prepare_dir(self.run_dir / "figures", self.run_dir)

        setup_logging(self.run_dir, cfg.verbose)

        try:
            self.doc = open_input_documents(cfg.all_input_paths)
        except Exception as exc:
            raise PDFParseError(f"无法打开输入文件: {exc}") from exc
        if self.doc.needs_pass:
            raise PDFParseError("PDF 已加密，M1 暂不支持解密")
        if self.doc.page_count < 1:
            raise PDFParseError("输入文件没有可用页面")

        self.page_numbers = (
            parse_page_spec(cfg.pages, self.doc.page_count)
            if cfg.pages
            else list(range(1, self.doc.page_count + 1))
        )
        self.renderer = PageRenderer(
            self.doc, cfg.dpi, cfg.max_image_side, self.images_dir
        )
        self.client: Optional[LLMClient] = None if cfg.dry_run else LLMClient(cfg)
        self.warnings: List[Warning] = []
        self.figure_summaries: Dict[str, FigureSummary] = {}
        self.stats = RunStats()
        self.timer = StageTimer()
        self._figure_digests_seen = set()
        self._page_edges_cache: Dict[int, Tuple[str, str]] = {}
        self.page_cache = None
        self.summary_cache = None
        if cfg.cache:
            cache_root = prepare_dir(self.run_dir / ".cache", self.run_dir)
            self.page_cache = PageCache(
                prepare_dir(cache_root / "pages", cache_root)
            )
            self.summary_cache = SummaryCache(
                prepare_dir(cache_root / "summaries", cache_root)
            )

    def run(self) -> PipelineResult:
        try:
            return self._run()
        finally:
            self.doc.close()

    def _run(self) -> PipelineResult:
        started = time.perf_counter()
        total = len(self.page_numbers)
        log.info(
            "开始处理 {}：共 {} 页，本次处理 {} 页，模式={}{}{}",
            self.cfg.pdf_path.name,
            self.doc.page_count,
            total,
            self.cfg.mode,
            (
                "（表格拆分，区域=%s）" % self.cfg.table_region_source
                if self.cfg.decompose
                else ""
            ),
            "（dry-run）" if self.cfg.dry_run else "",
        )
        plans = self._build_plans(total)
        layouts = {plan.page_no: plan.layout for plan in plans}
        toc_pages: List[int] = []
        toc_entries: List[TocEntry] = []
        if self.cfg.toc_heading_levels:
            with self.timer.stage("toc"):
                toc_pages, toc_entries = parse_toc(layouts)
            if toc_entries:
                log.info(
                    "识别到目录页 {}：{} 个条目，标题层级按目录确定",
                    toc_pages,
                    len(toc_entries),
                )
            else:
                log.info("未识别到目录页，标题层级按原有方式处理")
        elif self.cfg.title_heading:
            with self.timer.stage("toc"):
                toc_pages = detect_toc_pages(layouts)
            if toc_pages:
                log.info("识别到目录页 {}，0 级标题顺延到其后第一个非目录页", toc_pages)
        if self.cfg.batch_pages:
            batches, boundary_pages = plan_batches(
                plans, self.cfg.max_input_tokens
            )
            for page_no in boundary_pages:
                self.warnings.append(
                    Warning(
                        page=page_no,
                        code="BATCH_ENDS_WITH_TABLE",
                        message=(
                            "该页最后一行疑似表格，但受页型或输入 token 预算限制"
                            "无法并入下一页，批次仍在此结束"
                        ),
                    )
                )
            log.info(
                "分批完成：{} 批，输入 token 预算 {}/批",
                len(batches),
                self.cfg.max_input_tokens,
            )
        else:
            batches = [[plan] for plan in plans]

        results: List[PageResult] = []
        heading_stack: HeadingStack = []
        open_table: Optional[dict] = None
        processed = 0

        for batch_index, batch in enumerate(batches, start=1):
            batch_started = time.perf_counter()
            prepared = self._prepare_batch(
                batch,
                results,
                heading_stack,
                open_table,
                first_position=processed + 1,
                total=total,
            )
            if len(batch) > 1:
                log.info(
                    "[批次 {}/{}] 第 {} 页，共 {} 页",
                    batch_index,
                    len(batches),
                    "-".join(str(plan.page_no) for plan in batch),
                    len(batch),
                )

            if self.cfg.dry_run:
                with self.timer.stage("annotate"):
                    for item in prepared:
                        annotate_page(
                            item.rendered,
                            item.plan.layout,
                            item.annotated_path,
                        )
                for item in prepared:
                    log.info(
                        "  [dry-run] 已生成标注图 {}，跳过模型调用",
                        item.annotated_path.name,
                    )
                    self.stats.pages_processed += 1
                processed += len(batch)
                continue

            outcome = self._extract_batch_pages(prepared)
            for item in prepared:
                page_no = item.plan.page_no
                page = outcome.pages[page_no]
                page.mode = item.plan.mode

                with self.timer.stage("post"):
                    if (
                        page_no in outcome.newly_extracted
                        and item.plan.mode != "vision"
                    ):
                        page = align_page(page, item.plan.layout)

                    needs_table_regions = self.cfg.decompose or any(
                        isinstance(block, HeadingBlock) for block in page.blocks
                    )
                    table_regions = None
                    if needs_table_regions:
                        with self.timer.stage("table_detect"):
                            table_regions = _table_regions(
                                self.doc[page_no - 1]
                            )
                    page = demote_body_like_headings(
                        page, item.plan.layout, self.warnings, table_regions
                    )

                    # 跨页表格标记修正：必须在 _update_context 和缓存写入之前，
                    # 避免幻觉标记污染跨页上下文并写入缓存页面 JSON。
                    fix_table_continuation_marks(page, self.warnings)

                    self._sanitize_page_image_paths(page)
                    self._sanitize_table_image_paths(page)

                if any(isinstance(block, FigureBlock) for block in page.blocks):
                    with self.timer.stage("figures"):
                        self._enrich_figures(
                            page,
                            item.plan.layout,
                            item.rendered,
                            heading_stack,
                        )

                with self.timer.stage("tables"):
                    if self.cfg.code_table_html:
                        self._apply_code_table_html(
                            page, self.doc[page_no - 1], item.plan.layout
                        )
                    if self.cfg.decompose:
                        # 页面模型偶尔把整张表拆成段落/标题。先用规则检测补占位
                        # 表，再进入第二段识别，避免 --decompose 完全失效。
                        self._ensure_table_placeholders(
                            page,
                            item.plan.layout,
                            table_regions,
                            region_source=self.cfg.table_region_source,
                        )

                    if self.cfg.decompose and any(
                        isinstance(block, TableBlock)
                        and table_html_is_placeholder(block.html)
                        for block in page.blocks
                    ):
                        self._decompose_tables(
                            page,
                            item.plan.layout,
                            item.rendered,
                            item.annotated_path,
                            heading_stack,
                            table_context=open_table,
                        )

                    if any(
                        isinstance(block, TableBlock) for block in page.blocks
                    ):
                        self._enrich_table_images(
                            page, item.plan.layout, item.rendered
                        )

                with self.timer.stage("write_json"):
                    cacheable = (
                        page_no not in outcome.failed
                        and item.cache_key is not None
                        and self.page_cache is not None
                    )
                    if cacheable:
                        self.page_cache.put(
                            item.cache_key,
                            page,
                            self._page_fingerprint(item.plan.mode, item.context),
                        )

                    payload = page.model_dump(mode="json", exclude_none=True)
                    if cacheable:
                        payload["_cache_key"] = item.cache_key
                    elif page_no in outcome.failed:
                        payload["_fallback"] = True
                    _write_json(item.page_json_path, payload, self.run_dir)
                log.debug("  页面 JSON: {}", item.page_json_path)

                results.append(page)
                heading_stack, open_table = self._update_context(
                    page, item.plan.layout, heading_stack, open_table
                )
                self.stats.pages_processed += 1
                processed += 1
                log.debug(
                    "  第 {} 页耗时 {:.2f}s",
                    page_no,
                    time.perf_counter() - batch_started,
                )

        if self.cfg.dry_run:
            summary_path = self._write_run_summary(Counter(), time.perf_counter() - started)
            log.info(
                "dry-run 完成：{} 页已渲染与标注，未调用模型。产物目录: {}",
                total,
                self.run_dir,
            )
            return PipelineResult(workdir=self.run_dir, summary_json=summary_path)

        plan_b_applied = False
        if self._image_transcribe_only():
            with self.timer.stage("headings"):
                apply_image_heading_plan_b(
                    results,
                    layouts,
                    warnings=self.warnings,
                    client=self.client,
                    stats=self.stats,
                )
            plan_b_applied = True

        with self.timer.stage("document"):
            document = build_document(
                results,
                self.cfg,
                self.warnings,
                self.doc.page_count,
                toc_entries=toc_entries,
                toc_pages=toc_pages,
                fuse_headings=not plan_b_applied,
            )
            if self.cfg.title_heading:
                promote_document_title(
                    document.blocks, layouts, toc_pages, self.warnings
                )
                # pydantic 校验时复制了 warnings 列表，补记的警告要同步回文档。
                document.warnings = list(self.warnings)
        document_path = self.run_dir / "document.json"
        docx_path = self._docx_output_path()
        document.meta.output = str(docx_path)
        with self.timer.stage("write_json"):
            _write_json(
                document_path,
                document.model_dump(mode="json", exclude_none=True),
                self.run_dir,
            )

        with self.timer.stage("docx"):
            DocxWriter(
                document,
                figure_text_mode=self.cfg.figure_text_mode,
                table_format=self.cfg.table_format,
                figure_ocr_text=self.cfg.figure_ocr_text,
            ).write(docx_path)

        split_docs: List[Path] = []
        if self.cfg.split_levels:
            split_dir = self.cfg.split_output_dir or (self.run_dir / "split")
            with self.timer.stage("split"):
                split_docs = split_docx_by_headings(
                docx_path,
                split_dir,
                self.cfg.split_levels,
                include_front_matter=self.cfg.split_include_front_matter,
            )
            log.info(
                "已按标题层级 {} 切分：{} 个文档，目录 {}",
                self.cfg.split_levels,
                len(split_docs),
                split_dir,
            )

        counts = Counter(block.type for block in document.blocks)
        log.info(
            "完成：{} 页，heading={}，paragraph={}，table={}，figure={}，list={}，warnings={}",
            len(results),
            counts.get("heading", 0),
            counts.get("paragraph", 0),
            counts.get("table", 0),
            counts.get("figure", 0),
            counts.get("list", 0),
            len(self.warnings),
        )
        summary_path = self._write_run_summary(
            counts, time.perf_counter() - started
        )
        log.info("文档 JSON: {}，Word: {}，运行汇总: {}", document_path, docx_path, summary_path)
        return PipelineResult(
            workdir=self.run_dir,
            document_json=document_path,
            docx=docx_path,
            summary_json=summary_path,
            split_docs=split_docs,
        )

    def _build_plans(self, total: int) -> List[PagePlan]:
        plans: List[PagePlan] = []
        for index, page_no in enumerate(self.page_numbers, start=1):
            with self.timer.stage("plan"):
                layout = extract_layout(self.doc, page_no)
                page_mode = decide_page_mode(self.cfg.mode, layout)
            log.info(
                "[{}/{}] 第 {} 页：{}，文字候选 {}，图片候选 {}，模式={}",
                index,
                total,
                page_no,
                (
                    "整页图片"
                    if layout.full_page_image
                    else "有文字层"
                    if layout.has_text_layer
                    else "无文字层"
                ),
                len(layout.text_candidates),
                len(layout.image_candidates),
                page_mode,
            )
            ends_with_table = False
            if self.cfg.batch_pages:
                with self.timer.stage("table_detect"):
                    ends_with_table = page_ends_with_table(
                        self.doc, page_no, layout
                    )
            plans.append(
                PagePlan(
                    page_no=page_no,
                    mode=page_mode,
                    layout=layout,
                    tokens=estimate_page_tokens(
                        layout, self.cfg.dpi, self.cfg.max_image_side
                    ),
                    ends_with_table=ends_with_table,
                )
            )
        return plans

    def _prepare_batch(
        self,
        batch: List[PagePlan],
        results: List[PageResult],
        heading_stack: HeadingStack,
        open_table: Optional[dict],
        *,
        first_position: int,
        total: int,
    ) -> List[_PreparedPage]:
        batch_pages = [plan.page_no for plan in batch]
        heading_path = [text for _, text in heading_stack]
        prepared: List[_PreparedPage] = []
        for offset, plan in enumerate(batch):
            context = {
                "heading_path": list(heading_path),
                "open_table": open_table,
                "previous_tail": self._previous_page_tail(plan.page_no, results),
                "next_head": self._next_page_head(plan.page_no),
                "batch_pages": batch_pages,
            }
            with self.timer.stage("render"):
                rendered = self.renderer.render(plan.page_no)
            with self.timer.stage("cache_key"):
                cache_key = self._page_cache_key(
                    plan.page_no, rendered, plan.mode, context
                )
            prepared.append(
                _PreparedPage(
                    plan=plan,
                    rendered=rendered,
                    annotated_path=self.annotated_dir
                    / f"page-{plan.page_no:04d}.png",
                    context=context,
                    cache_key=cache_key,
                    page_json_path=self.pages_dir
                    / f"page-{plan.page_no:04d}.json",
                )
            )
            log.debug(
                "[{}/{}] 第 {} 页产物就绪（批次第 {} 页）",
                first_position + offset,
                total,
                plan.page_no,
                offset + 1,
            )
        return prepared

    def _reuse_batch(
        self, prepared: List[_PreparedPage]
    ) -> Optional[Dict[int, PageResult]]:
        pages: Dict[int, PageResult] = {}
        sources: Dict[int, str] = {}
        for item in prepared:
            page_no = item.plan.page_no
            page: Optional[PageResult] = None
            if self.cfg.resume and item.page_json_path.exists():
                resume_path = existing_file_within(
                    item.page_json_path, self.pages_dir
                )
                if resume_path is None:
                    self.warnings.append(
                        Warning(
                            page=page_no,
                            code="PAGE_CACHE_UNSAFE",
                            message=(
                                "断点页面 JSON 不在本次运行目录内或不是普通文件，"
                                "已忽略"
                            ),
                        )
                    )
                    log.warning(
                        "  断点页面 JSON 路径不安全，已忽略: {}",
                        item.page_json_path,
                    )
                else:
                    page = self._load_resume_page(
                        resume_path, page_no, item.cache_key
                    )
                    if page is not None:
                        pages[page_no] = page
                        sources[page_no] = "resume"
                        continue

            if item.cache_key and self.page_cache is not None:
                page = self.page_cache.get(item.cache_key)
                if page is not None:
                    pages[page_no] = page
                    sources[page_no] = "cache"

        if len(pages) != len(prepared):
            return None

        for page_no, source in sources.items():
            if source == "resume":
                self.stats.resume_hits += 1
                log.info(
                    "  复用断点页面 JSON: page-{:04d}.json", page_no
                )
            else:
                self.stats.page_cache_hits += 1
                log.info("  复用页面磁盘缓存: page-{:04d}", page_no)
        return pages

    def _extract_batch_pages(
        self, prepared: List[_PreparedPage]
    ) -> _BatchOutcome:
        with self.timer.stage("reuse"):
            cached = self._reuse_batch(prepared)
        if cached is not None:
            return _BatchOutcome(cached, set(), set())

        with self.timer.stage("annotate"):
            for item in prepared:
                annotate_page(
                    item.rendered, item.plan.layout, item.annotated_path
                )

        pages: Dict[int, PageResult] = {}
        newly: Set[int] = set()
        failed: Set[int] = set()

        if len(prepared) == 1:
            item = prepared[0]
            page_no = item.plan.page_no
            self.stats.page_model_calls += 1
            try:
                with self.timer.stage("model"):
                    pages[page_no] = self._extract_page(
                        page_no,
                        item.plan.mode,
                        item.plan.layout,
                        item.annotated_path,
                        item.context,
                    )
                newly.add(page_no)
            except (LLMCallError, SchemaValidationError) as exc:
                pages[page_no] = self._handle_failure(item, exc)
                failed.add(page_no)
            return _BatchOutcome(pages, newly, failed)

        page_nos = [item.plan.page_no for item in prepared]
        self.stats.page_model_calls += 1
        try:
            with self.timer.stage("model"):
                pages = self._extract_batch(
                    [
                        {
                            "page_no": item.plan.page_no,
                            "mode": item.plan.mode,
                            "layout": item.plan.layout,
                            "image_path": item.annotated_path,
                            "context": item.context,
                        }
                        for item in prepared
                    ]
                )
            newly.update(page_nos)
        except (LLMCallError, SchemaValidationError) as exc:
            log.warning(
                "  批次第 {} 页提取失败，改为逐页重试：{}",
                "-".join(str(no) for no in page_nos),
                exc,
            )
            self.warnings.append(
                Warning(
                    page=page_nos[0],
                    code="BATCH_EXTRACTION_FAILED",
                    message=(
                        "批次 "
                        + "-".join(str(no) for no in page_nos)
                        + f" 提取失败，已改为逐页重试：{exc}"
                    ),
                )
            )
            for item in prepared:
                page_no = item.plan.page_no
                self.stats.page_model_calls += 1
                try:
                    with self.timer.stage("model"):
                        pages[page_no] = self._extract_page(
                            page_no,
                            item.plan.mode,
                            item.plan.layout,
                            item.annotated_path,
                            item.context,
                        )
                    newly.add(page_no)
                except (LLMCallError, SchemaValidationError) as page_exc:
                    pages[page_no] = self._handle_failure(item, page_exc)
                    failed.add(page_no)
        return _BatchOutcome(pages, newly, failed)

    def _handle_failure(
        self, item: _PreparedPage, exc: Exception
    ) -> PageResult:
        page_no = item.plan.page_no
        self.stats.page_failures += 1
        self.warnings.append(
            Warning(
                page=page_no,
                code="PAGE_EXTRACTION_FAILED",
                message=str(exc),
            )
        )
        if self.cfg.on_page_error == "abort":
            raise PageProcessError(
                f"第 {page_no} 页处理失败: {exc}"
            ) from exc
        if self.cfg.on_page_error == "code":
            page = self._code_fallback_page(item, exc)
            if page is not None:
                log.warning(
                    "  第 {} 页降级（code）：已按 PDF 文字层重建", page_no
                )
                page.page_notes = f"extraction failed (code fallback): {exc}"
                return page
            log.warning(
                "  第 {} 页代码识别不可用，降级为原页图：{}", page_no, exc
            )
        else:
            log.warning(
                "  第 {} 页降级（{}）：{}",
                page_no,
                self.cfg.on_page_error,
                exc,
            )
        return self._fallback_page(
            page_no, item.plan.mode, item.rendered, exc
        )

    def _docx_output_path(self) -> Path:
        if self.cfg.output_path:
            return self.cfg.output_path
        return self.run_dir / f"{self.cfg.pdf_path.stem}.docx"

    @staticmethod
    def _compact_text(text: str) -> str:
        return " ".join((text or "").split())

    def _last_page_text(self, page: PageResult) -> str:
        for block in reversed(page.blocks):
            if block.type in ("heading", "paragraph"):
                text = self._compact_text(block.text)
                if text:
                    return text
            elif block.type == "list":
                text = self._compact_text(" ".join(block.items))
                if text:
                    return text
        return ""

    def _previous_page_tail(self, page_no: int, results: List[PageResult]) -> str:
        if page_no <= 1:
            return ""
        if results and results[-1].page == page_no - 1:
            text = self._last_page_text(results[-1])
            if text:
                return text[-300:]
        return self._page_edges(page_no - 1)[1]

    def _next_page_head(self, page_no: int) -> str:
        if page_no >= self.doc.page_count:
            return ""
        return self._page_edges(page_no + 1)[0]

    def _page_edges(self, page_no: int) -> Tuple[str, str]:
        """Return ``(head, tail)`` for a page, extracting its text at most once."""
        cached = self._page_edges_cache.get(page_no)
        if cached is not None:
            return cached
        try:
            text = self._compact_text(self.doc[page_no - 1].get_text("text"))
        except Exception:
            text = ""
        edges = (text[:300], text[-300:])
        self._page_edges_cache[page_no] = edges
        return edges
