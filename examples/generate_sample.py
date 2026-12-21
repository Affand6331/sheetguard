"""Generate 100% synthetic dummy Excel files for SheetGuard testing & demos.

All names, IDs, account numbers, and amounts are completely fictional.
No real personnel or business data is ever included.
"""

from __future__ import annotations

import io
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", MAIN_NS)


def _patch_dimension_to_a1(xlsx_path: Path) -> None:
    """Simulate a broken XML `<dimension ref="A1"/>` tag exported by some BI tools."""
    raw = xlsx_path.read_bytes()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(data)
                dim = root.find(f"{{{MAIN_NS}}}dimension")
                if dim is not None:
                    dim.attrib["ref"] = "A1"
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    xlsx_path.write_bytes(out.getvalue())


def generate_dummy_pair(out_dir: Path | str) -> tuple[Path, Path]:
    """Create dummy `source_a_dummy.xlsx` and `source_b_dummy.xlsx` covering key audit edge cases."""
    target = Path(out_dir)
    target.mkdir(parents=True, exist_ok=True)

    # Source A — Master Ledger (includes leading zeros, duplicate key, empty key, literal NA/NULL, formula, error, bogus A1 dimension)
    wb_a = openpyxl.Workbook()
    ws_a = wb_a.active
    ws_a.title = "Ledger"
    ws_a.append(["ID", "Name", "Amount", "Status", "Note"])

    rows_a = [
        ("00001001", "Alice Pratama", 150000, "PAID", "OK"),
        ("00001002", "Budi Santoso", 150000, "PAID", "OK"),
        ("00001003", "Citra Wijaya", 200000, "PAID", "Account 1"),
        ("00001003", "Citra Wijaya", 200000, "UNPAID", "Account 2 (valid duplicate)"),
        ("", "Unknown Entry", 50000, "ON GOING", "Empty ID preserved"),
        ("00001005", "Deni Kurniawan", 150000, "PAID", "NA"),
        ("00001006", "Eka Putri", 150000, "PAID", "NULL"),
        ("00001007", "Fajar Hidayat", 150000, "PAID", "None"),
        (1008, "Gina Lestari", 150000, "PAID", "Numeric ID with 00000000 format"),
    ]
    for r_idx, (emp_id, name, amt, status, note) in enumerate(rows_a, start=2):
        c_id = ws_a.cell(row=r_idx, column=1, value=emp_id)
        if isinstance(emp_id, str):
            c_id.data_type = "s"
            c_id.number_format = "@"
        else:
            c_id.number_format = "00000000"
        ws_a.cell(row=r_idx, column=2, value=name)
        ws_a.cell(row=r_idx, column=3, value=amt)
        ws_a.cell(row=r_idx, column=4, value=status)
        ws_a.cell(row=r_idx, column=5, value=note)

    # Add a formula & Excel error cell on a separate metadata test sheet
    ws_meta = wb_a.create_sheet("Checks")
    ws_meta["A1"] = "Metric"
    ws_meta["B1"] = "Value"
    ws_meta["A2"] = "SumFormula"
    ws_meta["B2"] = "=SUM(Ledger!C2:C10)"
    ws_meta["A3"] = "DivZeroError"
    err_cell = ws_meta["B3"]
    err_cell.value = "#DIV/0!"
    err_cell.data_type = "e"

    # Hidden audit sheet
    ws_hid = wb_a.create_sheet("HiddenAudit")
    ws_hid.sheet_state = "hidden"
    ws_hid.append(["ID", "Flag"])
    ws_hid.append(["00009999", "HIDDEN_ROW_CHECK"])

    path_a = target / "source_a_dummy.xlsx"
    wb_a.save(path_a)
    wb_a.close()
    _patch_dimension_to_a1(path_a)

    # Source B — Transactions (includes mixed string/int IDs, extra new row, history duplicate, empty middle row)
    wb_b = openpyxl.Workbook()
    ws_b = wb_b.active
    ws_b.title = "Transactions"
    ws_b.append(["ID", "Name", "Amount", "Status", "Period"])

    rows_b = [
        ("00001001", "Alice Pratama", 150000, "PAID", "2026-11"),
        ("00001002", "Budi Santoso", 150000, "PAID", "2026-11"),
        ("00001003", "Citra Wijaya", 200000, "PAID", "2026-11"),
        ("00001003", "Citra Wijaya", 200000, "UNPAID", "2026-11"),
        ("00001005", "Deni Kurniawan", 150000, "ON GOING", "2026-10"),
        ("00001005", "Deni Kurniawan", 150000, "PAID", "2026-11"),
        ("00001006", "Eka Putri", 150000, "PAID", "2026-11"),
        ("00001007", "Fajar Hidayat", 150000, "PAID", "2026-11"),
        (1008, "Gina Lestari", 150000, "PAID", "2026-11"),
        ("00001009", "Hadi Saputra", 175000, "ON GOING", "2026-11"),
    ]
    for r_idx, (emp_id, name, amt, status, period) in enumerate(rows_b, start=2):
        c_id = ws_b.cell(row=r_idx, column=1, value=emp_id)
        if isinstance(emp_id, str):
            c_id.data_type = "s"
            c_id.number_format = "@"
        ws_b.cell(row=r_idx, column=2, value=name)
        ws_b.cell(row=r_idx, column=3, value=amt)
        ws_b.cell(row=r_idx, column=4, value=status)
        ws_b.cell(row=r_idx, column=5, value=period)

    path_b = target / "source_b_dummy.xlsx"
    wb_b.save(path_b)
    wb_b.close()
    return path_a, path_b


if __name__ == "__main__":
    out = Path(__file__).resolve().parent.parent / "samples_generated"
    pa, pb = generate_dummy_pair(out)
    print(f"Generated dummy files:\n  - {pa}\n  - {pb}")
