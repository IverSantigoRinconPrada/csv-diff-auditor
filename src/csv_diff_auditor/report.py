"""Excel report writer for diff results."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from csv_diff_auditor.differ import DiffResult

__all__ = ["write_diff_report"]

_HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
_HEADER_FONT = Font(color="FFFFFF", bold=True)
_TITLE_FONT = Font(bold=True, size=12, color="1F4E79")


def _format_sheet(ws, min_width: int = 12, max_width: int = 42) -> None:
    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        width = min_width
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(max_width, len(value) + 2))
        ws.column_dimensions[letter].width = width


def _summary_frame(result: DiffResult) -> pd.DataFrame:
    rows = []
    for metric, value in result.summary.items():
        if isinstance(value, list):
            value = ", ".join(str(v) for v in value)
        rows.append({"Metric": metric, "Value": value})
    return pd.DataFrame(rows, columns=["Metric", "Value"])


def write_diff_report(result: DiffResult, output: str | Path) -> Path:
    """Write ``result`` to an XLSX workbook with five sheets.

    Sheets: Summary, Added_Rows, Removed_Rows, Changed_Rows, Cell_Diffs.
    Each sheet has frozen header panes, auto filters, a filled header row,
    and sized column widths. Parent directories are created as needed.
    """
    out = Path(output)
    if out.parent and str(out.parent) != "":
        out.parent.mkdir(parents=True, exist_ok=True)

    sheets = {
        "Summary": _summary_frame(result),
        "Added_Rows": result.added,
        "Removed_Rows": result.removed,
        "Changed_Rows": result.changed,
        "Cell_Diffs": result.cell_diffs,
    }
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False)
        for name in sheets:
            ws = writer.book[name]
            page_setup = ws.sheet_properties.pageSetUpPr
            if page_setup is not None:
                page_setup.fitToPage = True
            _format_sheet(ws)
            if name == "Summary":
                ws["A1"].font = _HEADER_FONT
    return out
