"""Document structure and assembly."""

from doc2llm.document.alignment import (
    align_page,
    build_runs,
    demote_body_like_headings,
)
from doc2llm.document.assembly import build_document, merge_cross_page_paragraphs
from doc2llm.document.headings import fuse_heading_levels

__all__ = [
    "align_page",
    "build_document",
    "build_runs",
    "demote_body_like_headings",
    "fuse_heading_levels",
    "merge_cross_page_paragraphs",
]