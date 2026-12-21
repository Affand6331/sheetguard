"""Quickstart CLI demo using 100% synthetic dummy Excel files."""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

from examples.generate_sample import generate_dummy_pair  # noqa: E402
from sheetguard import (  # noqa: E402
    SheetGuardEngine,
    compute_sha256,
    inspect_metadata_openpyxl,
    read_excel_raw,
)


def main() -> None:
    sample_dir = ROOT / "samples_generated"
    file_a, file_b = generate_dummy_pair(sample_dir)

    print("SHA-256 Source A:", compute_sha256(file_a))
    print("SHA-256 Source B:", compute_sha256(file_b))

    sheets_a = read_excel_raw(file_a)
    sheets_b = read_excel_raw(file_b)

    with SheetGuardEngine() as engine:
        rows_a = engine.register_raw("source_a", sheets_a["Ledger"])
        rows_b = engine.register_raw("source_b", sheets_b["Transactions"])
        recon = engine.reconcile_sources(
            table_a="source_a",
            table_b="source_b",
            key_col_a="C0001",
            key_col_b="C0001",
            amount_col_a="C0003",
            amount_col_b="C0003",
        )
        print(f"\nRegistered RAW rows -> A: {rows_a}, B: {rows_b}")
        print("\nReconciliation Summary (DuckDB :memory:):")
        print(json.dumps(recon, indent=2))

    # Optional metadata check on Source A
    meta = inspect_metadata_openpyxl(file_a)
    print("\nOptional Openpyxl Metadata Check:")
    print(json.dumps(meta, indent=2, default=str))


if __name__ == "__main__":
    main()
