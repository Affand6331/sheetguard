---
name: sheetguard
description: >-
  RAW-first Excel audit and reconciliation pipeline for .xlsx, .xlsm, .xlsb, .xls, and .ods files
  using Python + python-calamine + DuckDB (:memory:) + optional Openpyxl metadata validation.
  Use whenever reading, verifying, reconciling, or analyzing spreadsheets at any scale.
---

# SheetGuard — RAW-First Excel Audit & Reconciliation Skill

## Architecture

```text
EXCEL SOURCE (.xlsx / .xls / .xlsb / .xlsm / .ods)
   │
   ├─► 1. python-calamine (Rust fast-path, RAW-first, dtype=object, na_filter=False)
   │        └─ Preserves 100% rows, columns, duplicates, leading zeros, and cell types
   │
   ├─► 2. DuckDB :memory: (0 bytes on disk, closed after run)
   │        └─ SET pandas_analyze_sample = 10000000, DECIMAL(18,2), pre-aggregated JOINs
   │
   └─► 3. [OPTIONAL] Openpyxl Metadata Validator
            └─ read_only=True, data_only=False & data_only=True, reset_dimensions() if "A1" or "A1:A1"
```

## Quick Install

```bash
uv venv
uv pip install pandas python-calamine duckdb openpyxl
```

## Usage Pattern

```python
from pathlib import Path
from sheetguard import SheetGuardEngine, compute_sha256, inspect_metadata_openpyxl, read_excel_raw

file_a = Path("path/to/source_a.xlsx")
file_b = Path("path/to/source_b.xlsx")

print("SHA-256 A:", compute_sha256(file_a))
sheets_a = read_excel_raw(file_a)
sheets_b = read_excel_raw(file_b)

with SheetGuardEngine() as engine:
    engine.register_raw("source_a", sheets_a["Sheet1"])
    engine.register_raw("source_b", sheets_b["Sheet1"])
    summary = engine.reconcile_sources(
        table_a="source_a",
        table_b="source_b",
        key_col_a="C0001",
        key_col_b="C0001",
        amount_col_a="C0003",
        amount_col_b="C0003",
    )
    print(summary)

# Optional: run only when formula/format/error checks are needed
meta = inspect_metadata_openpyxl(file_a)
```

## Critical Guardrails
- Keep raw DataFrames untouched; perform `TRY_CAST` and filtering only inside SQL `TEMP VIEW`s.
- Use `(col IS NULL OR col = '')` instead of `col = ''` alone.
- Use `DECIMAL(18, 2)` for monetary amounts.
- Never commit real spreadsheets or exported audit CSVs to public repositories.
