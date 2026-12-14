"""Command-line interface: ``csv-diff-auditor compare`` and ``demo``."""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
from pathlib import Path

import pandas as pd

from csv_diff_auditor.differ import compare_tables, load_table
from csv_diff_auditor.report import write_diff_report

__all__ = ["main", "build_parser"]


def _parse_keys(raw: list[str] | None) -> list[str] | None:
    if not raw:
        return None
    keys: list[str] = []
    for item in raw:
        for part in str(item).split(","):
            part = part.strip()
            if part:
                keys.append(part)
    return keys or None


def _demo_frames() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Deterministic dirty 2026 sample frames (offline, no network)."""
    old = pd.DataFrame(
        [
            {"id": 1, "name": "  Ana Torres ", "city": "Bogota", "status": "active", "balance": 1250.50, "updated_at": "2026-01-15"},
            {"id": 2, "name": "Luis Perez", "city": "Medellin", "status": "active", "balance": 800.00, "updated_at": "2026-01-20"},
            {"id": 3, "name": "Marta Diaz", "city": "Cali", "status": "inactive", "balance": 0.00, "updated_at": "2026-02-01"},
            {"id": 4, "name": "Jorge Ruiz", "city": "Barranquilla", "status": "active", "balance": 430.25, "updated_at": "2026-02-10"},
            {"id": 5, "name": "Sofia Leon", "city": "Bogota", "status": "active", "balance": 2100.00, "updated_at": "2026-03-05"},
        ]
    )
    new = pd.DataFrame(
        [
            {"id": 1, "name": "Ana Torres", "city": "Bogota", "status": "active", "balance": 1250.50, "updated_at": "2026-01-15"},
            {"id": 2, "name": "Luis Perez", "city": "Medellin", "status": "suspended", "balance": 850.00, "updated_at": "2026-06-18"},
            {"id": 3, "name": "Marta Diaz", "city": "Cali", "status": "inactive", "balance": 0.00, "updated_at": "2026-02-01"},
            {"id": 5, "name": "Sofia Leon", "city": "Bucaramanga", "status": "active", "balance": 2100.00, "updated_at": "2026-07-02"},
            {"id": 6, "name": "Diego Castro", "city": "Cartagena", "status": "active", "balance": 560.00, "updated_at": "2026-08-11"},
            {"id": 6, "name": "Diego Castro", "city": "Cartagena", "status": "active", "balance": 560.00, "updated_at": "2026-08-11"},
        ]
    )
    return old, new


def _cmd_compare(args) -> int:
    old = load_table(args.old)
    new = load_table(args.new)
    keys = _parse_keys(args.key)
    result = compare_tables(old, new, key_columns=keys)
    output = args.output or "diff_report.xlsx"
    write_diff_report(result, output)
    print(json.dumps(result.summary, ensure_ascii=False, indent=2, default=str))
    return 0


def _cmd_demo(args) -> int:
    output = Path(args.output or "examples/demo_report.xlsx")
    old, new = _demo_frames()
    with tempfile.TemporaryDirectory(prefix="csv_diff_demo_") as tmp:
        old_path = Path(tmp) / "customers_v1_2026.csv"
        new_path = Path(tmp) / "customers_v2_2026.csv"
        old.to_csv(old_path, index=False)
        new.to_csv(new_path, index=False)
        result = compare_tables(load_table(old_path), load_table(new_path), key_columns=["id"])
    write_diff_report(result, output)
    print(json.dumps(result.summary, ensure_ascii=False, indent=2, default=str))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="csv-diff-auditor",
        description="Deterministic CSV/XLSX diff and change-audit CLI.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_compare = sub.add_parser("compare", help="Compare two CSV/XLSX files and write an Excel report.")
    p_compare.add_argument("old", help="Baseline (old) CSV/XLSX file")
    p_compare.add_argument("new", help="Updated (new) CSV/XLSX file")
    p_compare.add_argument("--key", action="append", default=None,
                           help="Key column (repeatable or comma-separated), e.g. --key id")
    p_compare.add_argument("--output", "-o", default="diff_report.xlsx",
                           help="Output report .xlsx path (default: diff_report.xlsx)")
    p_compare.set_defaults(func=_cmd_compare)

    p_demo = sub.add_parser("demo", help="Run an offline demo with generated 2026 sample data.")
    p_demo.add_argument("--output", "-o", default="examples/demo_report.xlsx",
                        help="Output report .xlsx path (default: examples/demo_report.xlsx)")
    p_demo.set_defaults(func=_cmd_demo)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
