# Global Agent Rules — SheetGuard Excel Standard

Whenever reading, auditing, reconciling, or analyzing Excel files (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`) — financial reports, ledgers, payroll, operations, or multi-million-cell datasets — follow the **SheetGuard** standard and activate `skills/sheetguard/SKILL.md`:

> **`Python + python-calamine + DuckDB (:memory:) + Openpyxl Metadata (optional)`**

## Non-Negotiable Guardrails

1. **RAW-First (Never Mutate Source Data):**
   - Never modify original Excel files.
   - Never auto-run `.strip()`, `.lower()`, `.upper()`, `.drop_duplicates()`, or `.dropna()` on RAW tables.
   - Read with `pd.read_excel(path, engine="calamine", dtype=object, header=None, na_filter=False, sheet_name=None)`.
2. **DuckDB In-Memory Only (`:memory:`):**
   - Always connect via `duckdb.connect(":memory:")` and close when finished (`0 bytes` permanent DB on disk).
   - Always run `con.execute("SET pandas_analyze_sample = 10000000").fetchall()` **before** `con.register()`.
   - Consume query results with `.fetchall()` (avoid leaving `.fetchone()` open before calling `con.register()`).
   - Cast currency/amounts to `DECIMAL(18, 2)` inside SQL views — never `FLOAT`/`DOUBLE`.
   - Use `(col IS NULL OR col = '')` for cross-reader empty checks.
   - Pre-aggregate keys before `FULL OUTER JOIN` to prevent Cartesian explosions on duplicate keys.
3. **Openpyxl Metadata Only (Optional):**
   - Never use Openpyxl as the primary reader for large workbooks.
   - Use Openpyxl (`read_only=True`, separate `data_only=False` and `data_only=True`) only when inspecting formulas, cached values, `number_format`, Excel error cells (`#DIV/0!`, `#N/A`), merged cells, or hidden sheets/rows.
   - Always apply `if ws.calculate_dimension() in ("A1", "A1:A1"): ws.reset_dimensions()` before iterating.
4. **Forbidden Anti-Pattern:**
   - Never use `xlsx2csv` as the primary reader for audits/reconciliations (empty middle rows can be silently skipped by CSV readers).
