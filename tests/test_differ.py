"""Offline tests for csv_diff_auditor.differ (all sample dates in 2026)."""

import numpy as np
import pandas as pd
import pytest

from csv_diff_auditor.differ import (
    compare_tables,
    infer_key_columns,
    load_table,
    normalize_column_name,
    normalize_columns,
)


def _old():
    return pd.DataFrame(
        [
            {"id": 1, "name": "Ana Torres", "city": "Bogota", "balance": 100.0, "updated_at": "2026-01-15"},
            {"id": 2, "name": "Luis Perez", "city": "Medellin", "balance": 200.0, "updated_at": "2026-01-20"},
            {"id": 3, "name": "Marta Diaz", "city": "Cali", "balance": 0.0, "updated_at": "2026-02-01"},
        ]
    )


def _new():
    return pd.DataFrame(
        [
            {"id": 1, "name": "Ana Torres", "city": "Bogota", "balance": 100.0, "updated_at": "2026-01-15"},
            {"id": 2, "name": "Luis Perez", "city": "Medellin", "balance": 250.0, "updated_at": "2026-06-18"},
            {"id": 4, "name": "Jorge Ruiz", "city": "Barranquilla", "balance": 50.0, "updated_at": "2026-08-11"},
        ]
    )


def test_normalize_column_name():
    assert normalize_column_name(" Customer Name ") == "customer_name"
    assert normalize_column_name("Updated-At") == "updated_at"
    assert normalize_column_name("ID") == "id"


def test_normalize_columns_strips_values():
    df = normalize_columns(pd.DataFrame([{" ID ": 1, "Name": "  Ana  "}]))
    assert list(df.columns) == ["id", "name"]
    assert df.iloc[0]["name"] == "Ana"


def test_load_csv_normalizes_and_coerces(tmp_path):
    path = tmp_path / "in_2026.csv"
    path.write_text(" ID ,Customer Name,Balance\n1,  Ana Torres ,1250.5\n", encoding="utf-8")
    df = load_table(path)
    assert list(df.columns) == ["id", "customer_name", "balance"]
    assert df.iloc[0]["customer_name"] == "Ana Torres"
    assert df.iloc[0]["balance"] == pytest.approx(1250.5)


def test_load_xlsx(tmp_path):
    path = tmp_path / "in_2026.xlsx"
    pd.DataFrame([{"ID": 1, "Name": "Ana Torres", "Date": "2026-03-01"}]).to_excel(path, index=False)
    df = load_table(path)
    assert list(df.columns) == ["id", "name", "date"]
    assert df.iloc[0]["name"] == "Ana Torres"


def test_load_unsupported_extension_raises(tmp_path):
    path = tmp_path / "data.json"
    path.write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="Unsupported"):
        load_table(path)


def test_load_missing_file_raises(tmp_path):
    with pytest.raises(FileNotFoundError):
        load_table(tmp_path / "nope.csv")


def test_compare_identical_is_all_unchanged():
    result = compare_tables(_old(), _old(), key_columns=["id"])
    assert result.summary["rows_in"] == 3
    assert result.summary["rows_out"] == 3
    assert result.summary["added"] == 0
    assert result.summary["removed"] == 0
    assert result.summary["changed"] == 0
    assert result.summary["cell_changes"] == 0
    assert result.summary["unchanged"] == 3
    assert result.cell_diffs.empty


def test_compare_added_removed_changed():
    result = compare_tables(_old(), _new(), key_columns=["id"])
    assert result.summary["added"] == 1
    assert result.summary["removed"] == 1
    assert result.summary["changed"] == 1
    assert result.summary["unchanged"] == 1
    assert list(result.added["id"]) == [4]
    assert list(result.removed["id"]) == [3]
    assert list(result.changed["id"]) == [2]


def test_cell_diffs_long_format():
    result = compare_tables(_old(), _new(), key_columns=["id"])
    assert list(result.cell_diffs.columns) == ["key", "column", "old", "new"]
    changed_cols = set(result.cell_diffs["column"])
    assert changed_cols == {"balance", "updated_at"}
    assert result.summary["cell_changes"] == 2
    assert set(result.cell_diffs["key"]) == {2}


def test_missing_key_column_raises():
    with pytest.raises(ValueError, match="missing"):
        compare_tables(_old(), _new(), key_columns=["nope"])


def test_missing_key_in_new_raises():
    new = _new().drop(columns=["id"])
    with pytest.raises(ValueError, match="missing from new"):
        compare_tables(_old(), new, key_columns=["id"])


def test_infer_key_prefers_id():
    assert infer_key_columns(_old()) == ["id"]


def test_infer_key_first_unique_column():
    df = pd.DataFrame([{"code_ref": "a-1", "val": 1}, {"code_ref": "a-2", "val": 1}])
    assert infer_key_columns(df) == ["code_ref"]


def test_compare_infers_key_when_none():
    result = compare_tables(_old(), _new())
    assert result.key_columns == ["id"]
    assert result.summary["changed"] == 1


def test_duplicate_keys_counted_keep_first():
    old = _old()
    new = pd.concat([_new(), _new().iloc[[2]]], ignore_index=True)  # dup id=4
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["duplicate_keys_new"] == 1
    assert result.summary["duplicate_key_values_new"] == [4]
    assert result.summary["added"] == 1
    assert result.summary["rows_out"] == 4


def test_duplicate_keys_in_old_counted():
    old = pd.concat([_old(), _old().iloc[[0]]], ignore_index=True)
    result = compare_tables(old, _old(), key_columns=["id"])
    assert result.summary["duplicate_keys_old"] == 1
    assert result.summary["unchanged"] == 3


def test_composite_key():
    old = pd.DataFrame([{"region": "n", "id": 1, "v": 10}, {"region": "s", "id": 1, "v": 20}])
    new = pd.DataFrame([{"region": "n", "id": 1, "v": 11}, {"region": "s", "id": 1, "v": 20}])
    result = compare_tables(old, new, key_columns=["region", "id"])
    assert result.summary["changed"] == 1
    assert result.summary["unchanged"] == 1
    assert list(result.cell_diffs["key"]) == ["n|1"]


def test_whitespace_and_nan_and_numeric_equality():
    old = pd.DataFrame([{"id": 1, "name": "  Ana ", "score": 1, "note": np.nan}])
    new = pd.DataFrame([{"id": 1, "name": "Ana", "score": 1.0, "note": ""}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["unchanged"] == 1
    assert result.summary["cell_changes"] == 0


def test_new_column_detected_as_change():
    old = pd.DataFrame([{"id": 1, "v": 10}])
    new = pd.DataFrame([{"id": 1, "v": 10, "extra": "2026-09-01"}])
    result = compare_tables(old, new, key_columns=["id"])
    assert result.summary["changed"] == 1
    assert list(result.cell_diffs["column"]) == ["extra"]
