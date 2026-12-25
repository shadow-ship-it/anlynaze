from __future__ import annotations

from .addressing import assign_baseline_ids, inherit_element_ids
from .doc_check_adapter import DocCheckRechecker, load_check_report
from .engine import VersionChainEngine
from .errors import (
    ConfigError,
    EncryptedPackageError,
    FileParserError,
    InvalidPackageError,
    OutputExistsError,
    SignedPackageError,
    XmlValidationError,
)
from .layout import OutputLayout, read_json, write_json_atomic
from .manifest import MANIFEST_SCHEMA_VERSION, ManifestStore
from .model_client import (
    Doc2LLMModelClient,
    create_doc2llm_model_client,
)
from .models import (
    BaselineResult,
    CheckReport,
    ElementRecord,
    Issue,
    IssueSet,
    LocateOutcome,
    ModelCallStats,
    Mutation,
    PassResult,
    QualityGateResult,
    SkippedItem,
    VersionChainResult,
    VersionRecord,
)
from .ooxml import OoxmlPackage, rewrite_package
from .passes import BasePass, PassContext
from .protocols import (
    DocumentCodec,
    ModelClient,
    Rechecker,
    Renderer,
)
from .report import build_report, problem_stats
from .docx.pipeline import process_docx, default_passes
from .pdf import (
    PdfBaselineBuilder,
    PdfHeadingPass,
    PdfImagePass,
    PdfSolverConfig,
    PdfTablePass,
    build_pdf_facts,
    classify_document,
    classify_page,
    default_pdf_passes,
    load_pdf_config,
    process_pdf,
)

__all__ = [
    "BasePass",
    "BaselineResult",
    "CheckReport",
    "ConfigError",
    "DocCheckRechecker",
    "Doc2LLMModelClient",
    "DocumentCodec",
    "ElementRecord",
    "EncryptedPackageError",
    "FileParserError",
    "InvalidPackageError",
    "Issue",
    "IssueSet",
    "LocateOutcome",
    "MANIFEST_SCHEMA_VERSION",
    "ManifestStore",
    "ModelCallStats",
    "ModelClient",
    "Mutation",
    "OoxmlPackage",
    "OutputExistsError",
    "OutputLayout",
    "PassContext",
    "PassResult",
    "PdfBaselineBuilder",
    "PdfHeadingPass",
    "PdfImagePass",
    "PdfSolverConfig",
    "PdfTablePass",
    "QualityGateResult",
    "Rechecker",
    "Renderer",
    "SignedPackageError",
    "SkippedItem",
    "VersionChainEngine",
    "VersionChainResult",
    "VersionRecord",
    "XmlValidationError",
    "assign_baseline_ids",
    "build_pdf_facts",
    "build_report",
    "classify_document",
    "classify_page",
    "create_doc2llm_model_client",
    "default_passes",
    "default_pdf_passes",
    "inherit_element_ids",
    "load_check_report",
    "load_pdf_config",
    "process_docx",
    "process_pdf",
    "problem_stats",
    "read_json",
    "rewrite_package",
    "write_json_atomic",
]
