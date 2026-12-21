<p align="center">
  <img alt="SheetGuard" src="./assets/banner.svg" width="100%">
</p>

<p align="center">
  <strong>Stop letting spreadsheets quietly break your numbers.</strong><br>
  A fast, RAW-first Excel audit &amp; reconciliation pipeline (plus AI Agent Skill) built with <code>python-calamine</code>, <code>DuckDB (:memory:)</code>, and optional <code>Openpyxl</code> metadata checks.
</p>

<p align="center">
  <a href="https://github.com/Affand6331/sheetguard/stargazers"><img alt="GitHub Stars" src="https://img.shields.io/github/stars/Affand6331/sheetguard?style=classic&color=10b981&labelColor=18181b"></a>
  <img alt="Python" src="https://img.shields.io/badge/Python-3.11%2B-10b981?style=classic&logo=python&logoColor=white&labelColor=18181b">
  <img alt="Parser" src="https://img.shields.io/badge/Parser-Rust%20Calamine-10b981?style=classic&logo=rust&logoColor=white&labelColor=18181b">
  <img alt="Query Engine" src="https://img.shields.io/badge/Query-DuckDB%20%3Amemory%3A-10b981?style=classic&logo=duckdb&logoColor=FFF000&labelColor=18181b">
  <img alt="Disk DB" src="https://img.shields.io/badge/Disk%20DB-0%20bytes-10b981?style=classic&labelColor=18181b">
  <img alt="License" src="https://img.shields.io/badge/License-MIT-10b981?style=classic&labelColor=18181b">
</p>

---

## Why SheetGuard?

Most Excel scripts look fine until you audit real financial or operational workbooks. Then the quiet bugs show up: leading zeros vanish, `"NA"` turns into `NaN`, duplicate keys multiply your JOIN totals, empty middle rows disappear after CSV export, or Openpyxl stops reading at row 1 because of a broken XML `<dimension ref="A1"/>` tag.

**SheetGuard** reads spreadsheets straight as they are (`RAW-first`), runs SQL reconciliation fully inside `DuckDB (:memory:)` (**0 bytes left on disk**), and keeps optional `Openpyxl` checks ready only when you actually need formulas, `number_format`, or Excel error cells.

### Before vs After

| Real-World Pain Point | Usual Script / Naive Export | With SheetGuard |
|---|---|---|
| **Leading-zero IDs (`"00001234"`)** | Stripped to `1234` by default type inference | Kept strictly as `"00001234"` (`dtype=object, na_filter=False`) |
| **Literal `"NA"`, `"NULL"`, `"None"`** | Quietly replaced with `NaN` / empty | Preserved as literal text strings |
| **Duplicate keys during A vs B JOIN** | Cartesian blow-up or silent row drops | Pre-aggregated per key before `FULL OUTER JOIN` |
| **Empty middle rows** | Silently skipped by `xlsx2csv` + CSV readers | 100% row parity preserved |
| **Broken XML `<dimension ref="A1"/>`** | Openpyxl `read_only=True` stops at row 1 | Auto-detects `"A1"` / `"A1:A1"` & calls `ws.reset_dimensions()` |
| **Money / currency math** | `FLOAT` / `DOUBLE` rounding drift | `TRY_CAST(... AS DECIMAL(18, 2))` in SQL views |
| **Database bloat on disk** | Growing `.duckdb` / `.sqlite` temp files | **0 bytes** — `:memory:` only, wiped on `con.close()` |

---

## Speed Snapshot (~15M Cells / 937K Rows)

Measured locally on Windows 11 (aggregate numbers only — zero real datasets are included in this repo):

| Method | Read Excel | End-to-End Total | Peak RAM | Disk DB | Speed vs `openpyxl` normal |
|---|---:|---:|---:|---:|---:|
| **Pure Rust + `calamine`** | ~9.89 s | ~14.56 s | ~1.84 GB | 0 B | **13.0× faster** |
| **Python + `python-calamine` + DuckDB (Appender)** | ~20.53 s | **~43.85 s** | **~1.29 GB** | **0 B** | **4.3× faster** |
| **Python + Pandas (`calamine`) + DuckDB (`register`)** | ~8.06 s *(+17.5 s DF)* | ~67.92 s | ~1.71 GB | **0 B** | **2.8× faster** |
| **Python + `openpyxl` (`read_only=True`)** | ~114.35 s | ~133.99 s | ~1.51 GB | 0 B | 1.4× faster |
| **Python + `openpyxl` (normal mode)** | ~176.10 s | ~189.49 s | ~6.67 GB | 0 B | 1.0× baseline |

> For everyday business sheets (5K–50K rows), SheetGuard finishes in **under 1–3 seconds**.

---

## How It Works

```mermaid
flowchart LR
    A["Excel File (.xlsx / .xls / .xlsb / .xlsm / .ods)"] --> B["python-calamine\nRAW Read (dtype=object, na_filter=False)"]
    B --> C["DuckDB (:memory:)\nSET pandas_analyze_sample=10M\nDECIMAL(18,2) & Pre-Aggregated JOIN"]
    C --> D["Verified Audit Summary\n& Reconciliation (0B Disk DB)"]
    A -. "Optional (formulas / errors / formats)" .-> E["Openpyxl read_only=True\ndata_only=False & True\nreset_dimensions() if A1 / A1:A1"]
    E -.-> D
```

---

## Install & Quickstart

### 1. Clone and install (recommended: `uv`)

```bash
git clone https://github.com/Affand6331/sheetguard.git
cd sheetguard

uv venv
uv pip install -e ".[dev]"
```

*(Using plain `pip`? Run `pip install -e ".[dev]"` inside your virtual environment.)*

### 2. Run the dummy demo & tests

No private files needed — `examples/generate_sample.py` builds 100% fictional spreadsheets covering leading zeros, duplicates, literal `"NA"`/`"NULL"`/`"None"`, formulas, `#DIV/0!`, hidden sheets, and a simulated broken `<dimension ref="A1"/>` tag:

```bash
python examples/quickstart.py
pytest -v
```

### 3. Use in your own Python script

```python
from pathlib import Path
from sheetguard import (
    SheetGuardEngine,
    compute_sha256,
    inspect_metadata_openpyxl,
    read_excel_raw,
)

file_a = Path("path/to/ledger_a.xlsx")
file_b = Path("path/to/ledger_b.xlsx")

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

# Optional: only when you need formulas, cached values, number_format, or Excel errors
meta = inspect_metadata_openpyxl(file_a)
```

---

## Use as an AI Agent Skill

Drop `AGENTS.md` and `skills/sheetguard/SKILL.md` into your project so coding agents (Claude Code, Cursor, Gemini CLI, Codex, Antigravity) stop writing fragile Excel scripts.

**Example prompt:**

> Use `skills/sheetguard/SKILL.md` to audit `source_a.xlsx` and `source_b.xlsx`. Keep everything RAW-first, verify SHA-256 before and after, flag duplicate keys and leading-zero IDs, reconcile amounts with `DECIMAL(18, 2)` in DuckDB `:memory:`, and check formulas only with Openpyxl `read_only=True`.

---

## What's Inside

| Path | Who reads it | What it defines |
|---|---|---|
| `AGENTS.md` | Coding agents | Non-negotiable RAW-first Excel guardrails |
| `skills/sheetguard/SKILL.md` | AI agents & engineers | Reusable audit & reconciliation workflow |
| `src/sheetguard/reader.py` | Python apps | `python-calamine` RAW reader + SHA-256 helper |
| `src/sheetguard/engine.py` | Python apps | `DuckDB (:memory:)` engine + safe reconciliation SQL |
| `src/sheetguard/metadata_validator.py` | Python apps | Optional `Openpyxl` streaming validator (`reset_dimensions()`) |
| `examples/` | Developers | 100% synthetic dummy generator & quickstart script |
| `tests/` | CI / pytest | Automated integrity test suite |
| `.github/workflows/ci.yml` | GitHub Actions | Auto-runs `pytest` on Python 3.11 / 3.12 / 3.13 |

---

## Privacy & Data Safety

Zero real datasets live in this repository. Sample workbooks are generated on the fly with fictional records, and `.gitignore` blocks `*.xlsx`, `*.xls`, `*.xlsb`, `*.ods`, `*.csv`, and `*.duckdb` so real spreadsheets never slip into a commit.

## Recommended GitHub Topics (SEO)

`excel` · `xlsx` · `excel-audit` · `reconciliation` · `python-calamine` · `duckdb` · `openpyxl` · `data-quality` · `raw-data` · `financial-audit` · `agent-skill` · `ai-agents`

## License

Released under the [MIT License](./LICENSE).
