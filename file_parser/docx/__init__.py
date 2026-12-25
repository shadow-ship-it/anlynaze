from __future__ import annotations

from .addressing import (
    element_fingerprint,
    hash_text,
    locate_element,
    normalize_text,
    paragraph_text,
    resolve_path,
    scan_elements,
    scan_root,
    table_text,
)
from .capabilities import (
    CAPABILITY_CATEGORIES,
    CAPABILITY_HEADING,
    CAPABILITY_IMAGE,
    CAPABILITY_TABLE,
    CapabilitySet,
    derive_capabilities,
    has_capability,
)
from .codec import DocxCodec
from .config import (
    DocxSolverConfig,
    HeadingStyleSpec,
    load_config,
)
from .heading_pass import HeadingPass
from .html_images import HtmlImageResolver, strip_html_base64_images
from .image_pass import ImagePass
from .image_scan import BodyImage, scan_body_images
from .pipeline import default_passes, process_docx
from .toc import (
    HeadingParagraph,
    HeadingStructure,
    StyleCatalog,
    heading_profile,
    scan_heading_structure,
)
from .table_html import table_html_stats, table_to_html
from .table_pass import TablePass
from .table_rebuild import (
    TableHtmlError,
    parse_table_html,
    table_html_to_ooxml,
)

__all__ = [
    "BodyImage",
    "CAPABILITY_CATEGORIES",
    "CAPABILITY_HEADING",
    "CAPABILITY_IMAGE",
    "CAPABILITY_TABLE",
    "CapabilitySet",
    "DocxCodec",
    "DocxSolverConfig",
    "HeadingParagraph",
    "HeadingPass",
    "HeadingStructure",
    "HeadingStyleSpec",
    "HtmlImageResolver",
    "StyleCatalog",
    "heading_profile",
    "scan_heading_structure",
    "ImagePass",
    "TableHtmlError",
    "TablePass",
    "derive_capabilities",
    "default_passes",
    "element_fingerprint",
    "has_capability",
    "hash_text",
    "load_config",
    "locate_element",
    "normalize_text",
    "paragraph_text",
    "parse_table_html",
    "process_docx",
    "resolve_path",
    "scan_body_images",
    "scan_elements",
    "scan_root",
    "strip_html_base64_images",
    "table_html_stats",
    "table_html_to_ooxml",
    "table_text",
    "table_to_html",
]
