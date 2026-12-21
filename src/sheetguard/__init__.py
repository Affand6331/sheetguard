"""SheetGuard — RAW-first Excel audit & reconciliation pipeline."""

from .reader import compute_sha256, read_excel_raw
from .engine import SheetGuardEngine
from .metadata_validator import inspect_metadata_openpyxl

__all__ = [
    "compute_sha256",
    "read_excel_raw",
    "SheetGuardEngine",
    "inspect_metadata_openpyxl",
]
__version__ = "0.1.0"
