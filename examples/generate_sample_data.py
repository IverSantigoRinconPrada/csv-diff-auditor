"""Generate dirty 2026 sample CSVs (offline, deterministic).

Run from the repository root:
    python examples/generate_sample_data.py
Writes:
    examples/data/customers_v1_2026.csv
    examples/data/customers_v2_2026.csv
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

V1 = [
    {"ID": 1, "Customer Name": "  Ana Torres ", "City": "Bogota", "Status": "active", "Balance": 1250.50, "Updated At": "2026-01-15"},
    {"ID": 2, "Customer Name": "Luis Perez", "City": "Medellin", "Status": "active", "Balance": 800.00, "Updated At": "2026-01-20"},
    {"ID": 3, "Customer Name": "Marta Diaz", "City": "Cali", "Status": "inactive", "Balance": 0.00, "Updated At": "2026-02-01"},
    {"ID": 4, "Customer Name": "Jorge Ruiz", "City": "Barranquilla", "Status": "active", "Balance": 430.25, "Updated At": "2026-02-10"},
    {"ID": 5, "Customer Name": "Sofia Leon", "City": "Bogota", "Status": "active", "Balance": 2100.00, "Updated At": "2026-03-05"},
]

V2 = [
    {"ID": 1, "Customer Name": "Ana Torres", "City": "Bogota", "Status": "active", "Balance": 1250.50, "Updated At": "2026-01-15"},
    {"ID": 2, "Customer Name": "Luis Perez", "City": "Medellin", "Status": "suspended", "Balance": 850.00, "Updated At": "2026-06-18"},
    {"ID": 3, "Customer Name": "Marta Diaz", "City": "Cali", "Status": "inactive", "Balance": 0.00, "Updated At": "2026-02-01"},
    {"ID": 5, "Customer Name": "Sofia Leon", "City": "Bucaramanga", "Status": "active", "Balance": 2100.00, "Updated At": "2026-07-02"},
    {"ID": 6, "Customer Name": "Diego Castro", "City": "Cartagena", "Status": "active", "Balance": 560.00, "Updated At": "2026-08-11"},
    # Exact duplicate of the row above on purpose (dirty data):
    {"ID": 6, "Customer Name": "Diego Castro", "City": "Cartagena", "Status": "active", "Balance": 560.00, "Updated At": "2026-08-11"},
]

DATA_DIR = Path(__file__).resolve().parent / "data"


def write_sample_data(data_dir: Path | None = None) -> tuple[Path, Path]:
    out_dir = Path(data_dir) if data_dir is not None else DATA_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    v1_path = out_dir / "customers_v1_2026.csv"
    v2_path = out_dir / "customers_v2_2026.csv"
    pd.DataFrame(V1).to_csv(v1_path, index=False)
    pd.DataFrame(V2).to_csv(v2_path, index=False)
    return v1_path, v2_path


def main() -> None:
    v1, v2 = write_sample_data()
    print(f"Wrote {v1} ({len(V1)} rows)")
    print(f"Wrote {v2} ({len(V2)} rows)")


if __name__ == "__main__":
    main()
