"""RAW-first Excel reader powered by python-calamine (Rust calamine engine)."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pandas as pd


def compute_sha256(file_path: Path | str) -> str:
    """Compute SHA-256 hex digest of a file without modifying it."""
    path = Path(file_path)
    digest = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def read_excel_raw(file_path: Path | str) -> dict[str, pd.DataFrame]:
    """Read every worksheet in an Excel/ODF file strictly RAW.

    Preserves:
      - Leading zeros in text identifiers
      - Original Python cell types per cell (`int` vs `str` vs `float` vs `datetime`)
      - Duplicates, empty rows, and empty columns
      - Leading/trailing whitespace
      - Literal strings such as 'NA', 'NULL', 'None', and 'N/A'
    """
    path = Path(file_path)
    sheets: dict[str, pd.DataFrame] = pd.read_excel(
        path,
        engine="calamine",
        dtype=object,
        header=None,
        na_filter=False,
        sheet_name=None,
    )
    for df in sheets.values():
        df.columns = [f"C{i:04d}" for i in range(1, df.shape[1] + 1)]
    return sheets
