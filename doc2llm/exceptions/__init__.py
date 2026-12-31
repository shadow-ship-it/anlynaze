"""Project-wide exception types."""


class Doc2LLMError(Exception):
    """Base class for all expected errors raised by this package."""


class ConfigError(Doc2LLMError):
    """Invalid CLI/config value."""


class PDFParseError(Doc2LLMError):
    """PDF cannot be opened, decrypted or rendered."""


class LLMConfigError(Doc2LLMError):
    """Missing or rejected model credentials/endpoint."""


class LLMCallError(Doc2LLMError):
    """The model call failed after retries."""


class SchemaValidationError(Doc2LLMError):
    """Model output does not match the expected page schema."""


class PageProcessError(Doc2LLMError):
    """A single page failed and the on-page-error policy is ``abort``."""


class FigureCropError(Doc2LLMError):
    """A figure region could not be exported or cropped."""


class DocSplitError(Doc2LLMError):
    """A docx document could not be split by heading level."""


class PreflightError(Doc2LLMError):
    """A preflight scan path or document is invalid."""


class ExcelCleanError(Doc2LLMError):
    """An Excel workbook could not be cleaned (unmerge / header detection)."""


class WritePathError(Doc2LLMError, OSError):
    """An output path would escape its allowed root or follow a symlink."""