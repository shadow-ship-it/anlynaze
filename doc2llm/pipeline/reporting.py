from __future__ import annotations

from collections import Counter
from pathlib import Path

from doc2llm.logger import get_logger
from doc2llm.pipeline.common import _write_json

log = get_logger()


class ReportingWorkflowMixin:
    """Run summary and LLM usage reporting."""

    def _write_run_summary(self, counts: Counter, duration: float) -> Path:
        warning_codes = Counter(warning.code for warning in self.warnings)
        page_calls = self.stats.page_model_calls
        summary_calls = self.stats.figure_summary_calls
        pages = {
            "document_pages": self.doc.page_count,
            "processed": self.stats.pages_processed,
            "model_calls": page_calls,
            "cache_hits": self.stats.page_cache_hits,
            "resume_hits": self.stats.resume_hits,
            "failures": self.stats.page_failures,
            "code_fallbacks": self.stats.page_code_fallbacks,
        }
        figures = {
            "blocks": self.stats.figure_blocks,
            "unique_images": self.stats.figure_unique_images,
            "summary_calls": summary_calls,
            "cache_hits": self.stats.figure_cache_hits,
            "failures": self.stats.figure_failures,
        }
        tables = {
            "decompose": bool(self.cfg.decompose),
            "region_source": self.cfg.table_region_source,
            "calls": self.stats.table_decompose_calls,
            "failures": self.stats.table_decompose_failures,
        }
        headings = {
            "plan_b": bool(
                getattr(self.stats, "image_heading_plan_b_applied", False)
            ),
            "toc_headings": self.stats.heading_toc_headings,
            "rule_headings": self.stats.heading_rule_headings,
            "llm_headings": self.stats.heading_llm_headings,
            "gray_blocks": self.stats.heading_gray_blocks,
            "llm_calls": self.stats.heading_llm_calls,
        }
        page_reuse = self.stats.page_cache_hits + self.stats.resume_hits
        timing = self.timer.snapshot()
        payload = {
            "source": self.cfg.pdf_path.name,
            "dry_run": self.cfg.dry_run,
            "pages": pages,
            "figures": figures,
            "tables": tables,
            "headings": headings,
            "blocks": dict(sorted(counts.items())),
            "cache": {
                "enabled": self.cfg.cache,
                "page_reuse_rate": round(
                    page_reuse / max(1, self.stats.pages_processed), 4
                ),
                "figure_reuse_rate": round(
                    self.stats.figure_cache_hits
                    / max(1, self.stats.figure_cache_hits + summary_calls),
                    4,
                ),
            },
            "llm": (
                self.client.usage_snapshot()
                if self.client is not None
                else {
                    "calls": 0,
                    "attempts": 0,
                    "retries": 0,
                    "failures": 0,
                    "prompt_tokens": 0,
                    "completion_tokens": 0,
                    "total_tokens": 0,
                    "total_duration_seconds": 0.0,
                    "average_duration_seconds": 0.0,
                    "by_kind": {},
                    "by_page": {},
                    "by_image": {},
                }
            ),
            "warnings": {
                "total": len(self.warnings),
                "by_code": dict(sorted(warning_codes.items())),
                "items": [
                    warning.model_dump(mode="json", exclude_none=True)
                    for warning in self.warnings
                ],
            },
            "duration_seconds": round(duration, 2),
            "timing": timing,
        }
        path = self.run_dir / "run_summary.json"
        _write_json(path, payload, self.run_dir)
        log.info(
            "阶段耗时（合计 {:.2f}s）：{}",
            timing["total_seconds"],
            "，".join(
                "{} {:.2f}s {:.0%}".format(
                    item["stage"], item["seconds"], item["share"]
                )
                for item in timing["stages"]
            ),
        )
        log.info(
            "运行汇总：页复用 {}/{}，摘要复用 {}，页模型调用 {} 次（按批）/摘要 {} 次，"
            "表格拆分 {} 次（失败 {}），warnings={}",
            page_reuse,
            self.stats.pages_processed,
            self.stats.figure_cache_hits,
            page_calls,
            summary_calls,
            self.stats.table_decompose_calls,
            self.stats.table_decompose_failures,
            len(self.warnings),
        )
        return path
