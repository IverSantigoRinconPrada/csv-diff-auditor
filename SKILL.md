---
name: csv-diff-auditor
description: Deterministic CSV/XLSX diff and change-audit CLI. Use to compare two tabular files on a key column and produce a formatted Excel audit report (added/removed/changed rows and cell-level diffs).
---

# csv-diff-auditor

Compare OLD vs NEW tabular files (`.csv`/`.xlsx`) deterministically and
offline. Report sheets: `Summary`, `Added_Rows`, `Removed_Rows`,
`Changed_Rows`, `Cell_Diffs` (long format: `key, column, old, new`).

## Commands

```bash
csv-diff-auditor compare OLD NEW --key id --output report.xlsx
csv-diff-auditor demo --output examples/demo_report.xlsx
python examples/run_demo.py
pytest
```

- `--key` may be repeated or comma-separated for composite keys; when
  omitted, `id` (then `sku`, `code`, …) or the first unique column is used.
- Output JSON summary keys: `rows_in`, `rows_out`, `added`, `removed`,
  `changed`, `cell_changes`, `unchanged`, `duplicate_keys_old/new`.
- Exit code `2` if a file is missing or the key column is absent (`ValueError`).

## Python API

```python
from csv_diff_auditor import compare_tables, load_table
from csv_diff_auditor.report import write_diff_report

result = compare_tables(load_table("old.csv"), load_table("new.csv"), key_columns=["id"])
write_diff_report(result, "report.xlsx")
```

Notes: headers are normalized to snake_case and string cells trimmed;
`NaN` equals empty, `1` equals `1.0`; exact-duplicate keys are counted in
the summary and the first occurrence is used for matching.
