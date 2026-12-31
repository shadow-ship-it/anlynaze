"""Configuration model and .env-aware environment helpers."""

from doc2llm.config.env import (
    default_env_path,
    env_bool,
    env_float,
    env_int,
    env_optional_bool,
    env_optional_int,
    env_path,
    env_str,
    load_env_file,
)
from doc2llm.config.settings import (
    VALID_FIGURE_TEXT_MODES,
    VALID_HEADING_LEVEL_STRATEGIES,
    VALID_MODES,
    VALID_ON_PAGE_ERROR,
    VALID_TABLE_FORMATS,
    VALID_TABLE_REGION_SOURCES,
    Config,
    parse_page_spec,
)

__all__ = [
    "Config",
    "VALID_FIGURE_TEXT_MODES",
    "VALID_HEADING_LEVEL_STRATEGIES",
    "VALID_MODES",
    "VALID_ON_PAGE_ERROR",
    "VALID_TABLE_FORMATS",
    "VALID_TABLE_REGION_SOURCES",
    "default_env_path",
    "env_bool",
    "env_float",
    "env_int",
    "env_optional_bool",
    "env_optional_int",
    "env_path",
    "env_str",
    "load_env_file",
    "parse_page_spec",
]