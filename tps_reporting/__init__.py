"""Detailed TPS supplier/factory report generation."""

from .data import (
    build_report_context, comparison_rows, entity_options, load_comparison_dataset,
    load_dataset, load_entity_catalog,
)
from .excel import render_workbook
from .pdf import render_pdf

__all__ = [
    "build_report_context",
    "comparison_rows",
    "entity_options",
    "load_dataset",
    "load_comparison_dataset",
    "load_entity_catalog",
    "render_pdf",
    "render_workbook",
]
