"""In-memory DuckDB (:memory:) SQL engine with SheetGuard audit guardrails."""

from __future__ import annotations

from decimal import Decimal
from typing import Any

import duckdb
import pandas as pd


class SheetGuardEngine:
    """Context-managed DuckDB :memory: query engine (0 bytes written to disk)."""

    def __init__(self, analyze_sample: int = 10_000_000) -> None:
        self._analyze_sample = analyze_sample
        self.con: duckdb.DuckDBPyConnection | None = None

    def __enter__(self) -> "SheetGuardEngine":
        self.con = duckdb.connect(":memory:")
        # Must execute BEFORE con.register() on dtype=object DataFrames
        # so mixed types appearing after row 1000 are handled safely.
        self.con.execute(f"SET pandas_analyze_sample = {self._analyze_sample}").fetchall()
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        if self.con is not None:
            self.con.close()
            self.con = None

    def _require_con(self) -> duckdb.DuckDBPyConnection:
        if self.con is None:
            raise RuntimeError("SheetGuardEngine must be used inside a `with` context.")
        return self.con

    def register_raw(self, table_name: str, df_raw: pd.DataFrame) -> int:
        """Register an untouched RAW DataFrame and return its exact row count."""
        con = self._require_con()
        con.register(table_name, df_raw)
        rows = con.execute(f'SELECT COUNT(*) FROM "{table_name}"').fetchall()
        return int(rows[0][0])

    def query_all(self, sql: str) -> list[tuple[Any, ...]]:
        """Execute SQL and eagerly consume all rows with .fetchall()."""
        return self._require_con().execute(sql).fetchall()

    def reconcile_sources(
        self,
        *,
        table_a: str,
        table_b: str,
        key_col_a: str,
        key_col_b: str,
        amount_col_a: str | None = None,
        amount_col_b: str | None = None,
        header_rows_a: int = 1,
        header_rows_b: int = 1,
    ) -> dict[str, Any]:
        """Safely reconcile Source A vs Source B using pre-aggregated FULL OUTER JOIN.

        Prevents Cartesian row multiplication on duplicate keys and excludes empty keys
        from joins while reporting them explicitly. Uses DECIMAL(18, 2) for amounts.
        """
        con = self._require_con()
        amt_a_expr = f'TRY_CAST("{amount_col_a}" AS DECIMAL(18, 2))' if amount_col_a else "CAST(0 AS DECIMAL(18, 2))"
        amt_b_expr = f'TRY_CAST("{amount_col_b}" AS DECIMAL(18, 2))' if amount_col_b else "CAST(0 AS DECIMAL(18, 2))"

        sql = f"""
        WITH a_data AS (
            SELECT
                row_number() OVER () AS excel_row,
                CAST("{key_col_a}" AS VARCHAR) AS k,
                {amt_a_expr} AS amt
            FROM "{table_a}"
        ),
        b_data AS (
            SELECT
                row_number() OVER () AS excel_row,
                CAST("{key_col_b}" AS VARCHAR) AS k,
                {amt_b_expr} AS amt
            FROM "{table_b}"
        ),
        a_rows AS (SELECT * FROM a_data WHERE excel_row > {header_rows_a}),
        b_rows AS (SELECT * FROM b_data WHERE excel_row > {header_rows_b}),
        a_agg AS (
            SELECT k, COUNT(*) AS cnt_a, COALESCE(SUM(amt), 0) AS sum_a
            FROM a_rows
            WHERE k IS NOT NULL AND k <> ''
            GROUP BY k
        ),
        b_agg AS (
            SELECT k, COUNT(*) AS cnt_b, COALESCE(SUM(amt), 0) AS sum_b
            FROM b_rows
            WHERE k IS NOT NULL AND k <> ''
            GROUP BY k
        ),
        joined AS (
            SELECT
                COALESCE(a.k, b.k) AS k,
                COALESCE(a.cnt_a, 0) AS cnt_a,
                COALESCE(b.cnt_b, 0) AS cnt_b,
                COALESCE(a.sum_a, 0) AS sum_a,
                COALESCE(b.sum_b, 0) AS sum_b
            FROM a_agg a
            FULL OUTER JOIN b_agg b ON a.k = b.k
        )
        SELECT
            (SELECT COUNT(*) FROM a_rows) AS total_rows_a,
            (SELECT COUNT(*) FROM b_rows) AS total_rows_b,
            (SELECT COUNT(*) FROM a_rows WHERE k IS NULL OR k = '') AS empty_keys_a,
            (SELECT COUNT(*) FROM b_rows WHERE k IS NULL OR k = '') AS empty_keys_b,
            COUNT(*) FILTER (WHERE cnt_a > 1) AS duplicate_keys_a,
            COUNT(*) FILTER (WHERE cnt_b > 1) AS duplicate_keys_b,
            COUNT(*) FILTER (WHERE cnt_a > 0 AND cnt_b > 0) AS common_keys,
            COALESCE(SUM(LEAST(cnt_a, cnt_b)) FILTER (WHERE cnt_a > 0 AND cnt_b > 0), 0) AS matched_pairs,
            COUNT(*) FILTER (WHERE cnt_a > 0 AND cnt_b = 0) AS only_in_a_keys,
            COUNT(*) FILTER (WHERE cnt_a = 0 AND cnt_b > 0) AS only_in_b_keys,
            COALESCE(SUM(sum_a), 0) AS total_amount_a,
            COALESCE(SUM(sum_b), 0) AS total_amount_b,
            (SELECT COALESCE(SUM(amt), 0) FROM a_rows WHERE k IS NULL OR k = '') AS empty_key_amount_a,
            (SELECT COALESCE(SUM(amt), 0) FROM b_rows WHERE k IS NULL OR k = '') AS empty_key_amount_b
        FROM joined
        """
        r = con.execute(sql).fetchall()[0]
        amt_a = r[10] if isinstance(r[10], Decimal) else Decimal(str(r[10]))
        amt_b = r[11] if isinstance(r[11], Decimal) else Decimal(str(r[11]))
        emp_amt_a = r[12] if isinstance(r[12], Decimal) else Decimal(str(r[12]))
        emp_amt_b = r[13] if isinstance(r[13], Decimal) else Decimal(str(r[13]))
        grand_a = amt_a + emp_amt_a
        grand_b = amt_b + emp_amt_b
        return {
            "total_rows_a": int(r[0]),
            "total_rows_b": int(r[1]),
            "row_diff_b_minus_a": int(r[1]) - int(r[0]),
            "empty_keys_a": int(r[2]),
            "empty_keys_b": int(r[3]),
            "duplicate_keys_a": int(r[4]),
            "duplicate_keys_b": int(r[5]),
            "common_keys": int(r[6]),
            "matched_pairs": int(r[7]),
            "only_in_a_keys": int(r[8]),
            "only_in_b_keys": int(r[9]),
            "non_empty_amount_a": f"{amt_a:.2f}",
            "non_empty_amount_b": f"{amt_b:.2f}",
            "empty_key_amount_a": f"{emp_amt_a:.2f}",
            "empty_key_amount_b": f"{emp_amt_b:.2f}",
            "total_amount_a": f"{grand_a:.2f}",
            "total_amount_b": f"{grand_b:.2f}",
            "amount_diff_b_minus_a": f"{grand_b - grand_a:.2f}",
        }
