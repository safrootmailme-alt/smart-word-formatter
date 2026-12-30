"""Core Word auto-formatting engine for Windows 11."""

from .config import (
    FormatConfig,
    TextStyleSpec,
    PageSpec,
    HeadingSpec,
    TableSpec,
    ImageSpec,
    HeaderFooterSpec,
    CleanerSpec,
    TocSpec,
    ExamBookletSpec,
)
from .formatter import format_document, format_batch, FormattingReport
from .template_extractor import extract_config_from_template, summarize_config
from .presets import get_presets, get_preset

__all__ = [
    "FormatConfig",
    "TextStyleSpec",
    "PageSpec",
    "HeadingSpec",
    "TableSpec",
    "ImageSpec",
    "HeaderFooterSpec",
    "CleanerSpec",
    "TocSpec",
    "ExamBookletSpec",
    "format_document",
    "format_batch",
    "FormattingReport",
    "extract_config_from_template",
    "summarize_config",
    "get_presets",
    "get_preset",
]
