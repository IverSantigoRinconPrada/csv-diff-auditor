# csv-diff-auditor

[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)
[![Version 0.1.0](https://img.shields.io/badge/version-0.1.0-orange)](pyproject.toml)
[![CI](https://github.com/IverSantigoRinconPrada/csv-diff-auditor/actions/workflows/ci.yml/badge.svg)](https://github.com/IverSantigoRinconPrada/csv-diff-auditor/actions/workflows/ci.yml)

Deterministic CSV/XLSX diff and change-audit CLI. Compare two tabular files
row by row on a key column, see exactly which rows were added, removed, or
changed, and get a cell-level audit trail in a formatted Excel workbook.
Fully offline and deterministic: same input, same output, every run.

## Features

| Feature | Description |
|---|---|
| CSV & XLSX input | Load `.csv` and `.xlsx`/`.xls` files with pandas/openpyxl |
| Column normalization | Headers are normalized to snake_case; string cells are trimmed |
| Key inference | Uses `id`/`sku`/`code`/… or the first unique column when no key is given |
| Composite keys | `--key region,id` or repeat `--key` for multi-column keys |
| Row diff | Added / removed / changed rows reported separately |
| Cell diff | Long-format audit trail: `key, column, old, new` |
| Duplicate handling | Exact-duplicate keys are counted in the summary; first row wins for matching |
| Missing-key guard | A key column absent from either file raises a clear `ValueError` |
| Excel report | `Summary`, `Added_Rows`, `Removed_Rows`, `Changed_Rows`, `Cell_Diffs` sheets with frozen panes, filters, header fill, and sized columns |
| JSON summary | CLI prints the summary counts as JSON to stdout |
| Offline demo | Built-in generated 2026 sample data; no network needed |

## Quickstart

```bash
git clone https://github.com/IverSantigoRinconPrada/csv-diff-auditor.git
cd csv-diff-auditor
python -m venv .venv
# Windows:  .venv\Scripts\activate
# Unix:     source .venv/bin/activate
pip install -r requirements.txt pytest
pip install -e .
```

Run the tests (offline):

```bash
pytest
```

## Usage

### Compare two files

```bash
csv-diff-auditor compare OLD.csv NEW.csv --key id --output report.xlsx
```

`OLD`/`NEW` may each be `.csv` or `.xlsx` (mixing is fine). `--key` accepts a
single column, a comma-separated list (`--key region,id`), or repeated flags.
When omitted, the key is inferred (`id` preferred). The command prints a JSON
summary such as:

```json
{
  "rows_in": 5,
  "rows_out": 6,
  "added": 1,
  "removed": 1,
  "changed": 2,
  "cell_changes": 5,
  "unchanged": 2,
  "duplicate_keys_old": 0,
  "duplicate_keys_new": 1,
  "key_columns": ["id"]
}
```

Exit code is `2` with an error message on stderr if a file is missing, the
format is unsupported, or the key column is absent.

### Offline demo

```bash
csv-diff-auditor demo --output examples/demo_report.xlsx
```

This uses generated dirty 2026 samples (whitespace, a duplicate key, changed,
added, and removed rows — no network) and writes the same Excel report.

### Python API / examples

```bash
python examples/generate_sample_data.py   # writes examples/data/customers_v*_2026.csv
python examples/run_demo.py               # writes examples/demo_report.xlsx
```

```python
from csv_diff_auditor import compare_tables, load_table
from csv_diff_auditor.report import write_diff_report

result = compare_tables(load_table("old.csv"), load_table("new.csv"), key_columns=["id"])
print(result.summary)          # rows_in/out, added, removed, changed, cell_changes, unchanged
print(result.cell_diffs)       # long format: key, column, old, new
write_diff_report(result, "report.xlsx")
```

## How comparison works

- Headers are normalized (`"Customer Name"` → `customer_name`) and string
  cells are trimmed, so cosmetic whitespace is not flagged as a change.
- `NaN` equals `NaN` (and empty string), and `1` equals `1.0`, across
  CSV/XLSX round-trips.
- Columns present in only one file are compared against missing values.

## Project structure

```
src/csv_diff_auditor/   __init__.py, differ.py, report.py, cli.py
tests/                  offline pytest suite
examples/               generate_sample_data.py, run_demo.py, data/
```

## License

MIT © 2026 Iver Santiago Rincon Prada — see [LICENSE](LICENSE).

Author: Iver Santiago Rincon Prada &lt;iversantiagorinconprada@gmail.com&gt;
