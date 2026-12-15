"""Edge-case audit tests: empty/header-only files, blank keys, XLSX, duplicates.

All sample dates are in 2026. Offline only.
"""

import json

import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from csv_diff_auditor.cli import main
from csv_diff_auditor.differ import compare_tables, load_table
from csv_diff_auditor.report import write_diff_report


def _data_csv(tmp_path, name="data_2026.csv"):
    path = tmp_path / name
    path.write_text(
        "id,name,balance,updated_at\n"
        "1,Ana Torres,100,2026-01-15\n"
        "2,Luis Perez,200,2026-01-20\n",
        encoding="utf-8",
    )
    return path


# ---------------------------------------------------------------- empty files

def test_load_zero_byte_csv_is_graceful_empty(tmp_path):
    path = tmp_path / "empty.csv"
    path.write_bytes(b"")
    df = load_table(path)
    assert list(df.columns) == []
    assert len(df) == 0


def test_load_zero_byte_xlsx_is_graceful_empty(tmp_path):
    path = tmp_path / "empty.xlsx"
    path.write_bytes(b"")
    df = load_table(path)
    assert list(df.columns) == []
    assert len(df) == 0


@pytest.mark.parametrize("content", [b"  \n\n", b"\n", b"\xef\xbb\xbf"])
def test_load_blank_csv_is_graceful_empty(tmp_path, content):
    path = tmp_path / "blank.csv"
    path.write_bytes(content)
    df = load_table(path)
    assert list(df.columns) == []
    assert len(df) == 0


def test_empty_old_vs_data_all_added(tmp_path):
    empty = tmp_path / "empty.csv"
    empty.write_bytes(b"")
    result = compare_tables(load_table(empty), load_table(_data_csv(tmp_path)), key_columns=["id"])
    assert result.summary["rows_in"] == 0
    assert result.summary["rows_out"] == 2
    assert result.summary["added"] == 2
    assert result.summary["removed"] == 0
    assert result.summary["changed"] == 0
    assert list(result.added["id"]) == [1, 2]


def test_data_vs_empty_new_all_removed(tmp_path):
    empty = tmp_path / "empty.xlsx"
    empty.write_bytes(b"")
    result = compare_tables(load_table(_data_csv(tmp_path)), load_table(empty), key_columns=["id"])
    assert result.summary["removed"] == 2
    assert result.summary["added"] == 0
    assert list(result.removed["id"]) == [1, 2]


def test_both_empty_explicit_key_zero_summary(tmp_path):
    old = tmp_path / "a.csv"
    old.write_bytes(b"")
    new = tmp_path / "b.xlsx"
    new.write_bytes(b"")
    result = compare_tables(load_table(old), load_table(new), key_columns=["id"])
    assert result.summary == {
        "rows_in": 0, "rows_out": 0, "added": 0, "removed": 0, "changed": 0,
        "cell_changes": 0, "unchanged": 0, "duplicate_keys_old": 0,
        "duplicate_keys_new": 0, "duplicate_key_values_old": [],
        "duplicate_key_values_new": [], "key_columns": ["id"],
    }


def test_both_empty_inferred_key_zero_summary():
    result = compare_tables(pd.DataFrame(), pd.DataFrame())
    assert result.summary["key_columns"] == []
    assert result.summary["rows_in"] == 0
    assert result.summary["added"] == 0


def test_empty_old_inferred_key_uses_new():
    result = compare_tables(pd.DataFrame(), pd.DataFrame([{"id": 1, "v": "2026-01-15"}]))
    assert result.key_columns == ["id"]
    assert result.summary["added"] == 1


# --------------------------------------------------------------- header-only

def test_load_header_only_csv(tmp_path):
    path = tmp_path / "header.csv"
    path.write_text("id,name,updated_at\n", encoding="utf-8")
    df = load_table(path)
    assert list(df.columns) == ["id", "name", "updated_at"]
    assert len(df) == 0


def test_header_only_old_vs_data_all_added(tmp_path):
    header = tmp_path / "header.csv"
    header.write_text("id,name,balance,updated_at\n", encoding="utf-8")
    result = compare_tables(load_table(header), load_table(_data_csv(tmp_path)), key_columns=["id"])
    assert result.summary["rows_in"] == 0
    assert result.summary["added"] == 2


def test_both_header_only_zero_summary(tmp_path):
    a = tmp_path / "a.csv"
    a.write_text("id,name\n", encoding="utf-8")
    b = tmp_path / "b.csv"
    b.write_text("id,name\n", encoding="utf-8")
    result = compare_tables(load_table(a), load_table(b), key_columns=["id"])
    assert result.summary["added"] == 0
    assert result.summary["removed"] == 0
    assert result.summary["unchanged"] == 0


def test_header_only_inferred_key(tmp_path):
    header = tmp_path / "header.csv"
    header.write_text("id,name,balance,updated_at\n", encoding="utf-8")
    result = compare_tables(load_table(header), load_table(_data_csv(tmp_path)))
    assert result.key_columns == ["id"]
    assert result.summary["added"] == 2


def test_header_only_xlsx_vs_csv_data(tmp_path):
    path = tmp_path / "header.xlsx"
    pd.DataFrame(columns=["id", "name", "balance", "updated_at"]).to_excel(path, index=False)
    result = compare_tables(load_table(path), load_table(_data_csv(tmp_path)), key_columns=["id"])
    assert result.summary["added"] == 2
    assert result.summary["rows_in"] == 0


def test_empty_sheet_xlsx_vs_data(tmp_path):
    path = tmp_path / "sheet.xlsx"
    Workbook().save(path)
    df = load_table(path)
    assert list(df.columns) == []
    result = compare_tables(df, load_table(_data_csv(tmp_path)), key_columns=["id"])
    assert result.summary["added"] == 2


# ------------------------------------------------------------- missing key

def test_missing_key_error_lists_available_columns():
    old = pd.DataFrame([{"id": 1, "name": "Ana"}])
    with pytest.raises(ValueError) as excinfo:
        compare_tables(old, old, key_columns=["nope"])
    message = str(excinfo.value)
    assert "missing from old" in message
    assert "id" in message and "name" in message


def test_missing_key_in_new_lists_new_columns():
    old = pd.DataFrame([{"id": 1, "name": "Ana"}])
    new = pd.DataFrame([{"code": 1, "other": "x"}])
    with pytest.raises(ValueError) as excinfo:
        compare_tables(old, new, key_columns=["id"])
    message = str(excinfo.value)
    assert "missing from new" in message
    assert "code" in message and "other" in message


def test_inferred_key_absent_in_new_lists_columns():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"code": 1, "v": 10}])
    with pytest.raises(ValueError, match=r"missing from new.*\['code', 'v'\]"):
        compare_tables(old, new)


# ------------------------------------------------- extra / reordered columns

def test_reordered_columns_are_unchanged():
    old = pd.DataFrame([{"id": 1, "name": "Ana", "v": 10, "updated_at": "2026-01-15"}])
    new = pd.DataFrame([{"v": 10, "updated_at": "2026-01-15", "name": "Ana", "id": 1}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["unchanged"] == 1
    assert result.summary["cell_changes"] == 0


def test_extra_column_in_new_with_value_is_change():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"id": 1, "v": 10, "note": "2026-09-01"}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["changed"] == 1
    assert list(result.cell_diffs["column"]) == ["note"]


def test_extra_column_in_old_with_value_is_change():
    old = pd.DataFrame([{"id": 1, "v": 10, "note": "2026-09-01"}])
    new = pd.DataFrame([{"id": 1, "v": 10}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["changed"] == 1
    assert list(result.cell_diffs["column"]) == ["note"]


def test_extra_all_blank_column_in_new_is_unchanged():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"id": 1, "v": 10, "note": None}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["unchanged"] == 1
    assert result.summary["cell_changes"] == 0


# -------------------------------------------------------------- duplicate keys

def test_duplicate_keys_in_new_reported_first_wins():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"id": 1, "v": 10}, {"id": 1, "v": 999}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["duplicate_keys_new"] == 1
    assert result.summary["duplicate_key_values_new"] == [1]
    assert result.summary["unchanged"] == 1
    assert result.summary["changed"] == 0


def test_duplicate_keys_in_old_reported_first_wins():
    old = pd.DataFrame([{"id": 1, "v": 10}, {"id": 1, "v": 555}])
    new = pd.DataFrame([{"id": 1, "v": 10}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["duplicate_keys_old"] == 1
    assert result.summary["duplicate_key_values_old"] == [1]
    assert result.summary["unchanged"] == 1


def test_duplicate_first_row_wins_when_second_differs_from_old():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"id": 1, "v": 20}, {"id": 1, "v": 10}])
    result = compare_tables(old, new, key_columns=["id"])
    # First new row (v=20) is the one compared, so the row is changed.
    assert result.summary["changed"] == 1
    assert list(result.cell_diffs["new"]) == [20]


# ------------------------------------------------------------------ XLSX input

def test_xlsx_files_compare(tmp_path):
    old_path = tmp_path / "old_2026.xlsx"
    new_path = tmp_path / "new_2026.xlsx"
    pd.DataFrame([
        {"id": 1, "name": "Ana Torres", "updated_at": "2026-01-15"},
        {"id": 2, "name": "Luis Perez", "updated_at": "2026-01-20"},
    ]).to_excel(old_path, index=False)
    pd.DataFrame([
        {"id": 1, "name": "Ana Torres", "updated_at": "2026-01-15"},
        {"id": 2, "name": "Luis Diaz", "updated_at": "2026-06-18"},
    ]).to_excel(new_path, index=False)
    result = compare_tables(load_table(old_path), load_table(new_path), key_columns=["id"])
    assert result.summary["changed"] == 1
    assert result.summary["unchanged"] == 1
    assert set(result.cell_diffs["column"]) == {"name", "updated_at"}


def test_mixed_csv_old_xlsx_new_identical_is_unchanged(tmp_path):
    csv_path = _data_csv(tmp_path)
    xlsx_path = tmp_path / "same_2026.xlsx"
    pd.DataFrame([
        {"id": 1, "name": "Ana Torres", "balance": 100, "updated_at": "2026-01-15"},
        {"id": 2, "name": "Luis Perez", "balance": 200, "updated_at": "2026-01-20"},
    ]).to_excel(xlsx_path, index=False)
    result = compare_tables(load_table(csv_path), load_table(xlsx_path), key_columns=["id"])
    assert result.summary["unchanged"] == 2
    assert result.summary["cell_changes"] == 0


def test_corrupt_xlsx_raises_clear_value_error(tmp_path):
    path = tmp_path / "corrupt.xlsx"
    path.write_bytes(b"not a zip file at all (2026)")
    with pytest.raises(ValueError, match="Could not read Excel file"):
        load_table(path)


def test_directory_input_raises_value_error(tmp_path):
    path = tmp_path / "dir.csv"
    path.mkdir()
    with pytest.raises(ValueError, match="directory"):
        load_table(path)


# ------------------------------------------------------------ null/blank keys

def test_blank_csv_key_matches_blank_xlsx_key(tmp_path):
    old_path = tmp_path / "old.csv"
    old_path.write_text("id,v,updated_at\n,1,2026-01-15\n2,2,2026-01-20\n", encoding="utf-8")
    new_path = tmp_path / "new.xlsx"
    pd.DataFrame([
        {"id": None, "v": 9, "updated_at": "2026-06-18"},
        {"id": 2, "v": 2, "updated_at": "2026-01-20"},
    ]).to_excel(new_path, index=False)
    result = compare_tables(load_table(old_path), load_table(new_path), key_columns=["id"])
    assert result.summary["added"] == 0
    assert result.summary["removed"] == 0
    assert result.summary["changed"] == 1
    assert result.summary["unchanged"] == 1


def test_nan_and_blank_keys_match():
    old = pd.DataFrame([{"id": "", "v": 1}, {"id": 2, "v": 2}])
    new = pd.DataFrame([{"id": np.nan, "v": 9}, {"id": 2, "v": 2}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["changed"] == 1
    assert result.summary["added"] == 0
    assert result.summary["removed"] == 0
    assert list(result.cell_diffs["column"]) == ["v"]


def test_two_blank_keys_dedupe_to_one():
    old = pd.DataFrame([{"id": "", "v": 1}, {"id": None, "v": 2}])
    new = pd.DataFrame([{"id": np.nan, "v": 1}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["duplicate_keys_old"] == 1
    assert result.summary["duplicate_key_values_old"] == [""]
    assert result.summary["unchanged"] == 1


def test_blank_key_rows_do_not_crash_report(tmp_path):
    old = pd.DataFrame([{"id": "", "v": 1}])
    new = pd.DataFrame([{"id": np.nan, "v": 2}])
    result = compare_tables(old, new, key_columns=["id"])
    out = tmp_path / "blank_report.xlsx"
    write_diff_report(result, out)
    assert out.exists()


# ------------------------------------------------------------ identical files

def test_identical_files_all_zero_change_summary(tmp_path):
    path = _data_csv(tmp_path)
    result = compare_tables(load_table(path), load_table(path), key_columns=["id"])
    assert result.summary["added"] == 0
    assert result.summary["removed"] == 0
    assert result.summary["changed"] == 0
    assert result.summary["cell_changes"] == 0
    assert result.summary["unchanged"] == 2
    assert result.added.empty and result.removed.empty and result.changed.empty
    assert result.cell_diffs.empty


def test_identical_empty_files_report_writes(tmp_path):
    empty = tmp_path / "empty.csv"
    empty.write_bytes(b"")
    result = compare_tables(load_table(empty), load_table(empty), key_columns=["id"])
    out = tmp_path / "report.xlsx"
    write_diff_report(result, out)
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "Added_Rows", "Removed_Rows", "Changed_Rows", "Cell_Diffs"]


# ------------------------------------------------------------------ CLI paths

def test_cli_zero_byte_compare_returns_zero(tmp_path, capsys):
    empty = tmp_path / "empty.csv"
    empty.write_bytes(b"")
    out = tmp_path / "report.xlsx"
    rc = main(["compare", str(empty), str(_data_csv(tmp_path)), "--key", "id", "--output", str(out)])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["added"] == 2
    assert out.exists()


def test_cli_header_only_compare_returns_zero(tmp_path, capsys):
    header = tmp_path / "header.csv"
    header.write_text("id,name,balance,updated_at\n", encoding="utf-8")
    out = tmp_path / "report.xlsx"
    rc = main(["compare", str(header), str(_data_csv(tmp_path)), "--key", "id", "--output", str(out)])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["rows_in"] == 0
    assert payload["added"] == 2


def test_cli_corrupt_xlsx_returns_2_without_traceback(tmp_path, capsys):
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"garbage bytes, not a zip (2026)")
    rc = main(["compare", str(bad), str(_data_csv(tmp_path)), "--key", "id",
               "--output", str(tmp_path / "r.xlsx")])
    assert rc == 2
    err = capsys.readouterr().err
    assert "Error" in err
    assert "Could not read Excel file" in err
    assert "Traceback" not in err


def test_cli_directory_input_returns_2(tmp_path, capsys):
    directory = tmp_path / "dir.csv"
    directory.mkdir()
    rc = main(["compare", str(directory), str(_data_csv(tmp_path)), "--key", "id",
               "--output", str(tmp_path / "r.xlsx")])
    assert rc == 2
    assert "directory" in capsys.readouterr().err


def test_cli_missing_key_message_lists_columns(tmp_path, capsys):
    path = _data_csv(tmp_path)
    rc = main(["compare", str(path), str(path), "--key", "nope",
               "--output", str(tmp_path / "r.xlsx")])
    assert rc == 2
    err = capsys.readouterr().err
    assert "missing from old" in err
    assert "id" in err and "name" in err
