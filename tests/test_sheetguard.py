"""Pytest verification suite for SheetGuard using 100% synthetic dummy data."""

from __future__ import annotations

from pathlib import Path

from examples.generate_sample import generate_dummy_pair
from sheetguard import SheetGuardEngine, inspect_metadata_openpyxl, read_excel_raw


def test_raw_preservation_and_reconciliation(tmp_path: Path) -> None:
    file_a, file_b = generate_dummy_pair(tmp_path)
    sheets_a = read_excel_raw(file_a)
    sheets_b = read_excel_raw(file_b)

    df_a = sheets_a["Ledger"]
    # Leading zero text preserved strictly
    assert df_a.iat[1, 0] == "00001001"
    assert isinstance(df_a.iat[1, 0], str)
    # Literal strings 'NA', 'NULL', 'None' are NOT turned into NaN
    assert df_a.iat[6, 4] == "NA"
    assert df_a.iat[7, 4] == "NULL"
    assert df_a.iat[8, 4] == "None"
    # Numeric ID stays int in raw DataFrame
    assert df_a.iat[9, 0] == 1008
    assert isinstance(df_a.iat[9, 0], int)
    # Hidden sheet is read cleanly
    assert "HiddenAudit" in sheets_a
    assert sheets_a["HiddenAudit"].iat[1, 0] == "00009999"

    with SheetGuardEngine() as engine:
        engine.register_raw("src_a", df_a)
        engine.register_raw("src_b", sheets_b["Transactions"])
        recon = engine.reconcile_sources(
            table_a="src_a",
            table_b="src_b",
            key_col_a="C0001",
            key_col_b="C0001",
            amount_col_a="C0003",
            amount_col_b="C0003",
        )

    assert recon["total_rows_a"] == 9
    assert recon["total_rows_b"] == 10
    assert recon["empty_keys_a"] == 1
    assert recon["empty_keys_b"] == 0
    assert recon["duplicate_keys_a"] == 1
    assert recon["duplicate_keys_b"] == 2
    assert recon["only_in_b_keys"] == 1
    assert recon["amount_diff_b_minus_a"] == "275000.00"

    # Verify zero permanent .duckdb files created on disk
    assert list(tmp_path.rglob("*.duckdb*")) == []


def test_optional_openpyxl_metadata_and_dimension_reset(tmp_path: Path) -> None:
    file_a, _ = generate_dummy_pair(tmp_path)
    meta = inspect_metadata_openpyxl(file_a)

    # Broken `<dimension ref="A1"/>` (reported as 'A1:A1' by Openpyxl) must trigger reset_dimensions()
    ledger = meta["Ledger"]
    assert ledger["declared_dimension"] in ("A1", "A1:A1")
    assert ledger["reset_dimensions_applied"] is True
    assert ledger["rows_scanned"] == 10
    assert ledger["zero_padded_numeric_count"] == 1

    # Formula & Excel error cells detected cleanly
    checks = meta["Checks"]
    assert checks["formula_count"] == 1
    assert checks["sample_formulas"][0]["formula"] == "=SUM(Ledger!C2:C10)"
    assert checks["error_count"] == 1
    assert checks["sample_errors"][0]["error_value"] == "#DIV/0!"

    # Hidden sheet visibility flag preserved
    assert meta["HiddenAudit"]["sheet_state"] == "hidden"
