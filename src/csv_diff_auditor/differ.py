"""Core deterministic diff logic for CSV/XLSX tables."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

__all__ = [
    "DiffResult",
    "load_table",
    "normalize_column_name",
    "normalize_columns",
    "infer_key_columns",
    "compare_tables",
]

_PREFERRED_KEYS = ("id", "sku", "code", "key", "customer_id", "product_id", "uuid")


@dataclass
class DiffResult:
    """Result of comparing two tables."""

    added: pd.DataFrame
    removed: pd.DataFrame
    changed: pd.DataFrame
    cell_diffs: pd.DataFrame
    summary: dict
    key_columns: list = field(default_factory=list)
    old: pd.DataFrame = field(default_factory=pd.DataFrame)
    new: pd.DataFrame = field(default_factory=pd.DataFrame)


def normalize_column_name(name: object) -> str:
    """Normalize a single column name to snake_case-ish form."""
    text = str(name).strip().lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def _clean_value(value):
    if isinstance(value, str):
        return value.strip()
    return value


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize column names, strip string cells, drop fully unnamed cols."""
    result = df.copy()
    seen: dict[str, int] = {}
    new_cols = []
    for col in result.columns:
        base = normalize_column_name(col) or "unnamed"
        if base in seen:
            seen[base] += 1
            base = f"{base}_{seen[base]}"
        else:
            seen[base] = 0
        new_cols.append(base)
    result.columns = new_cols
    # Strip whitespace from string cells for deterministic comparison.
    for col in result.columns:
        dtype = result[col].dtype
        if dtype == object or pd.api.types.is_string_dtype(dtype):
            result[col] = result[col].map(_clean_value)
    return result


def load_table(path: str | Path) -> pd.DataFrame:
    """Load a CSV or XLSX/XLS file into a normalized DataFrame.

    Raises:
        FileNotFoundError: if the path does not exist.
        ValueError: if the extension is unsupported.
    """
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"File not found: {p}")
    suffix = p.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(p, dtype=object, keep_default_na=False, encoding="utf-8-sig")
        # Empty strings read with keep_default_na=False stay ""; convert
        # only truly empty strings handling below, but try numeric coercion
        # per column where every non-empty value parses as a number.
        df = _coerce_numeric_columns(df)
    elif suffix in {".xlsx", ".xls"}:
        df = pd.read_excel(p, engine="openpyxl")
    else:
        raise ValueError(f"Unsupported file extension '{suffix}' for {p}; use .csv or .xlsx")
    return normalize_columns(df)


def _coerce_numeric_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Coerce CSV columns to numeric when all non-empty values are numeric.

    Empty strings become NaN in coerced columns so NaN equality applies.
    """
    result = df.copy()
    for col in result.columns:
        series = result[col]
        non_empty = series[series != ""]
        if len(non_empty) == 0:
            continue
        numeric = pd.to_numeric(non_empty, errors="coerce")
        if numeric.notna().all():
            result[col] = pd.to_numeric(series.replace("", pd.NA), errors="coerce")
    return result


def infer_key_columns(df: pd.DataFrame) -> list[str]:
    """Infer a key column: preferred names first, then first unique column."""
    if len(df.columns) == 0:
        raise ValueError("Cannot infer a key column from a table with no columns")
    for candidate in _PREFERRED_KEYS:
        if candidate in df.columns:
            return [candidate]
    for col in df.columns:
        if df[col].is_unique and df[col].notna().all():
            return [col]
    return [df.columns[0]]


def _values_equal(a, b) -> bool:
    try:
        a_missing = bool(pd.isna(a))
    except (TypeError, ValueError):
        a_missing = False
    try:
        b_missing = bool(pd.isna(b))
    except (TypeError, ValueError):
        b_missing = False
    if a_missing and b_missing:
        return True
    if a_missing or b_missing:
        # Empty string vs NaN treated as equal (dirty CSV/XLSX handling).
        other = b if a_missing else a
        return isinstance(other, str) and other.strip() == ""
    if isinstance(a, str) and isinstance(b, str):
        return a.strip() == b.strip()
    # Numeric comparison across int/float.
    try:
        fa, fb = float(a), float(b)
        if isinstance(a, (int, float)) or isinstance(b, (int, float)):
            return fa == fb
    except (TypeError, ValueError):
        pass
    return a == b


def _key_tuple(row: pd.Series, key_columns: list[str]) -> tuple:
    return tuple(row[c] for c in key_columns)


def _key_label(key: tuple, key_columns: list[str]):
    if len(key_columns) == 1:
        value = key[0]
        # Normalize float-like integral keys (1.0 from XLSX) to int label.
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    return "|".join(str(v) for v in key)


def _dedupe(df: pd.DataFrame, key_columns: list[str]) -> tuple[pd.DataFrame, int, list]:
    """Keep first row per key; return (deduped, duplicate_row_count, duplicate_keys)."""
    if len(df) == 0:
        return df.copy(), 0, []
    key_series = list(df[key_columns].itertuples(index=False, name=None))
    seen: set[tuple] = set()
    keep_idx = []
    dup_keys: list = []
    dup_count = 0
    for idx, key in zip(df.index, key_series):
        # NaN in keys is unhashable-ish (still hashable but nan != nan);
        # stringify NaN keys consistently.
        norm_key = tuple("<NA>" if pd.isna(v) else v for v in key)
        if norm_key in seen:
            dup_count += 1
            if _key_label(key, key_columns) not in dup_keys:
                dup_keys.append(_key_label(key, key_columns))
            continue
        seen.add(norm_key)
        keep_idx.append(idx)
    deduped = df.loc[keep_idx].copy()
    return deduped, dup_count, dup_keys


def compare_tables(
    old: pd.DataFrame,
    new: pd.DataFrame,
    key_columns: list[str] | str | None = None,
) -> DiffResult:
    """Compare two tables deterministically.

    Args:
        old: baseline DataFrame.
        new: updated DataFrame.
        key_columns: column name(s). Accepts a single name, a list, or a
            comma-separated string. If None, inferred from ``old``.

    Returns:
        DiffResult with added/removed/changed frames, long-format
        cell_diffs (key, column, old, new), and a summary dict with
        rows_in, rows_out, added, removed, changed, cell_changes,
        unchanged, plus duplicate-key counts.

    Raises:
        ValueError: if a key column is missing from either table or a
            table has no columns.
    """
    old_n = normalize_columns(old)
    new_n = normalize_columns(new)

    if key_columns is None:
        keys = infer_key_columns(old_n)
    elif isinstance(key_columns, str):
        keys = [normalize_column_name(k) for k in key_columns.split(",") if k.strip()]
    else:
        keys = [normalize_column_name(k) for k in key_columns]

    for key in keys:
        if key not in old_n.columns:
            raise ValueError(f"Key column '{key}' missing from old table (columns: {list(old_n.columns)})")
        if key not in new_n.columns:
            raise ValueError(f"Key column '{key}' missing from new table (columns: {list(new_n.columns)})")

    rows_in = int(len(old_n))
    rows_out = int(len(new_n))

    old_d, dup_old, dup_old_keys = _dedupe(old_n, keys) if len(old_n) else (old_n.copy(), 0, [])
    new_d, dup_new, dup_new_keys = _dedupe(new_n, keys) if len(new_n) else (new_n.copy(), 0, [])

    # Index by key tuple (stringify NaN consistently, as in _dedupe).
    def index_by_key(df: pd.DataFrame) -> dict[tuple, pd.Series]:
        out: dict[tuple, pd.Series] = {}
        for _, row in df.iterrows():
            k = tuple("<NA>" if pd.isna(row[c]) else row[c] for c in keys)
            out[k] = row
        return out

    old_index = index_by_key(old_d)
    new_index = index_by_key(new_d)

    added_keys = [k for k in new_index if k not in old_index]
    removed_keys = [k for k in old_index if k not in new_index]
    common_keys = [k for k in old_index if k in new_index]

    # Union of non-key columns, old order first then new-only columns.
    all_columns = list(old_d.columns) + [c for c in new_d.columns if c not in old_d.columns]
    value_columns = [c for c in all_columns if c not in keys]

    cell_rows = []
    changed_keys = []
    unchanged = 0
    for key in common_keys:
        old_row = old_index[key]
        new_row = new_index[key]
        row_changed = False
        for col in value_columns:
            old_val = old_row[col] if col in old_row.index else None
            new_val = new_row[col] if col in new_row.index else None
            if not _values_equal(old_val, new_val):
                row_changed = True
                cell_rows.append(
                    {
                        "key": _key_label(key, keys),
                        "column": col,
                        "old": old_val,
                        "new": new_val,
                    }
                )
        if row_changed:
            changed_keys.append(key)
        else:
            unchanged += 1

    def rows_for(index: dict, selected_keys: list[tuple]) -> pd.DataFrame:
        if not selected_keys:
            cols = all_columns
            return pd.DataFrame(columns=cols)
        frame = pd.DataFrame([index[k] for k in selected_keys])
        for col in all_columns:
            if col not in frame.columns:
                frame[col] = pd.NA
        return frame[all_columns].reset_index(drop=True)

    added = rows_for(new_index, added_keys)
    removed = rows_for(old_index, removed_keys)
    changed = rows_for(new_index, changed_keys)
    cell_diffs = pd.DataFrame(cell_rows, columns=["key", "column", "old", "new"])

    summary = {
        "rows_in": rows_in,
        "rows_out": rows_out,
        "added": int(len(added_keys)),
        "removed": int(len(removed_keys)),
        "changed": int(len(changed_keys)),
        "cell_changes": int(len(cell_diffs)),
        "unchanged": int(unchanged),
        "duplicate_keys_old": int(dup_old),
        "duplicate_keys_new": int(dup_new),
        "duplicate_key_values_old": dup_old_keys,
        "duplicate_key_values_new": dup_new_keys,
        "key_columns": keys,
    }
    return DiffResult(
        added=added,
        removed=removed,
        changed=changed,
        cell_diffs=cell_diffs,
        summary=summary,
        key_columns=keys,
        old=old_d,
        new=new_d,
    )
