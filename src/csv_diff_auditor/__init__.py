"""Deterministic CSV/XLSX diff and change-audit CLI."""

from csv_diff_auditor.differ import DiffResult, compare_tables, load_table

__all__ = ["DiffResult", "compare_tables", "load_table"]
__version__ = "0.1.0"
