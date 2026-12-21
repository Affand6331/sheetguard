"""Optional streaming Openpyxl metadata validator (formulas, cached values, errors, formats)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def inspect_metadata_openpyxl(
    file_path: Path | str,
    sheet_names: list[str] | None = None,
    sample_limit: int = 20,
) -> dict[str, dict[str, Any]]:
    """Inspect formulas, cached values, Excel error cells, and hidden state read-only.

    Applies `ws.reset_dimensions()` automatically whenever a worksheet declares a bogus
    `<dimension ref="A1"/>` tag so streaming iteration never silently truncates at row 1.
    """
    path = Path(file_path)
    wb_f = load_workbook(path, read_only=True, data_only=False)
    wb_v = load_workbook(path, read_only=True, data_only=True)
    report: dict[str, dict[str, Any]] = {}

    try:
        targets = sheet_names if sheet_names is not None else list(wb_f.sheetnames)
        for sname in targets:
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            declared_dim = ws_f.calculate_dimension()
            reset_applied = False
            if declared_dim in ("A1", "A1:A1"):
                ws_f.reset_dimensions()
                ws_v.reset_dimensions()
                reset_applied = True

            row_count = 0
            formulas: list[dict[str, Any]] = []
            errors: list[dict[str, Any]] = []
            custom_zero_formats: list[dict[str, Any]] = []

            for r_idx, (row_f, row_v) in enumerate(
                zip(ws_f.iter_rows(values_only=False), ws_v.iter_rows(values_only=False)),
                start=1,
            ):
                row_count += 1
                for c_idx, (cf, cv) in enumerate(zip(row_f, row_v), start=1):
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    dt_code = getattr(cf, "data_type", None)
                    nf = str(getattr(cf, "number_format", "") or "")
                    if dt_code == "f":
                        formulas.append({
                            "coord": coord,
                            "formula": cf.value,
                            "cached_value": cv.value,
                            "number_format": nf,
                        })
                    elif dt_code == "e":
                        errors.append({
                            "coord": coord,
                            "error_value": cf.value,
                        })
                    elif isinstance(cf.value, (int, float)) and nf and set(nf) == {"0"} and len(nf) >= 2:
                        custom_zero_formats.append({
                            "coord": coord,
                            "raw_value": cf.value,
                            "number_format": nf,
                        })

            report[sname] = {
                "sheet_state": ws_f.sheet_state,
                "declared_dimension": declared_dim,
                "reset_dimensions_applied": reset_applied,
                "rows_scanned": row_count,
                "formula_count": len(formulas),
                "error_count": len(errors),
                "zero_padded_numeric_count": len(custom_zero_formats),
                "sample_formulas": formulas[:sample_limit],
                "sample_errors": errors[:sample_limit],
                "sample_zero_padded_numeric": custom_zero_formats[:sample_limit],
            }
    finally:
        wb_f.close()
        wb_v.close()
    return report
