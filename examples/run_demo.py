"""Run the offline demo: generate samples, compare, write Excel report.

Run from the repository root (after ``pip install -e .``):
    python examples/run_demo.py
Writes examples/demo_report.xlsx and prints the JSON summary.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "examples"))
sys.path.insert(0, str(ROOT / "src"))

from generate_sample_data import write_sample_data  # noqa: E402

from csv_diff_auditor.differ import compare_tables, load_table  # noqa: E402
from csv_diff_auditor.report import write_diff_report  # noqa: E402


def main() -> None:
    v1, v2 = write_sample_data()
    result = compare_tables(load_table(v1), load_table(v2), key_columns=["id"])
    output = ROOT / "examples" / "demo_report.xlsx"
    write_diff_report(result, output)
    print(json.dumps(result.summary, ensure_ascii=False, indent=2, default=str))
    print(f"Report written to {output}")


if __name__ == "__main__":
    main()
