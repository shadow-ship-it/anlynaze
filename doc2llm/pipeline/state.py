from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

HeadingStack = List[Tuple[int, str]]


@dataclass(frozen=True)
class PipelineResult:
    workdir: Path
    document_json: Optional[Path] = None
    docx: Optional[Path] = None
    summary_json: Optional[Path] = None
    split_docs: List[Path] = field(default_factory=list)


@dataclass
class RunStats:
    pages_processed: int = 0
    page_model_calls: int = 0
    page_cache_hits: int = 0
    resume_hits: int = 0
    page_failures: int = 0
    page_code_fallbacks: int = 0
    figure_blocks: int = 0
    figure_unique_images: int = 0
    figure_summary_calls: int = 0
    figure_cache_hits: int = 0
    figure_failures: int = 0
    table_decompose_calls: int = 0
    table_decompose_failures: int = 0
    heading_toc_headings: int = 0
    heading_rule_headings: int = 0
    heading_llm_headings: int = 0
    heading_gray_blocks: int = 0
    heading_llm_calls: int = 0
    image_heading_plan_b_applied: bool = False


