"""Offline tests for report writing and the CLI (all dates in 2026)."""

import json

import pandas as pd
import pytest
from openpyxl import load_workbook

from csv_diff_auditor.cli import main
from csv_diff_auditor.differ import compare_tables
from csv_diff_auditor.report import write_diff_report


def _result():
    old = pd.DataFrame([{"id": 1, "v": 10}, {"id": 2, "v": 20}])
    new = pd.DataFrame([{"id": 1, "v": 11}, {"id": 3, "v": 30}])
    return compare_tables(old, new, key_columns=["id"])


def test_write_report_sheets(tmp_path):
    out = tmp_path / "nested" / "report.xlsx"
    write_diff_report(_result(), out)
    assert out.exists()
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "Added_Rows", "Removed_Rows", "Changed_Rows", "Cell_Diffs"]
    ws = wb["Cell_Diffs"]
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref is not None
    # Header fill applied
    assert ws["A1"].fill.start_color.rgb.endswith("1F4E79")
    summary = pd.read_excel(out, sheet_name="Summary")
    metrics = dict(zip(summary["Metric"], summary["Value"]))
    assert metrics["added"] == 1
    assert metrics["cell_changes"] == 1


def test_cli_compare_prints_json(tmp_path, capsys):
    old = tmp_path / "old_2026.csv"
    new = tmp_path / "new_2026.csv"
    old.write_text("id,v\n1,10\n2,20\n", encoding="utf-8")
    new.write_text("id,v\n1,11\n3,30\n", encoding="utf-8")
    out = tmp_path / "report.xlsx"
    rc = main(["compare", str(old), str(new), "--key", "id", "--output", str(out)])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["added"] == 1
    assert payload["removed"] == 1
    assert payload["changed"] == 1
    assert out.exists()


def test_cli_compare_missing_key_returns_2(tmp_path, capsys):
    old = tmp_path / "old.csv"
    new = tmp_path / "new.csv"
    old.write_text("id,v\n1,10\n", encoding="utf-8")
    new.write_text("id,v\n1,10\n", encoding="utf-8")
    rc = main(["compare", str(old), str(new), "--key", "nope", "--output", str(tmp_path / "r.xlsx")])
    assert rc == 2
    assert "Error" in capsys.readouterr().err


def test_cli_demo(tmp_path, capsys):
    out = tmp_path / "demo_report.xlsx"
    rc = main(["demo", "--output", str(out)])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    # Demo: 5 -> 6 rows, 1 added (id 6, dup counted), 1 removed (id 4),
    # 2 changed (id 2, id 5), id 1 whitespace-only unchanged.
    assert payload["rows_in"] == 5
    assert payload["rows_out"] == 6
    assert payload["added"] == 1
    assert payload["removed"] == 1
    assert payload["changed"] == 2
    assert payload["unchanged"] == 2
    assert payload["duplicate_keys_new"] == 1
    assert out.exists()
    wb = load_workbook(out)
    assert "Cell_Diffs" in wb.sheetnames


def test_demo_sample_dates_are_2026():
    from csv_diff_auditor.cli import _demo_frames

    old, new = _demo_frames()
    for frame in (old, new):
        assert frame["updated_at"].str.startswith("2026-").all()
