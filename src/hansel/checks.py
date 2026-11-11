"""Reusable data checks for wb.step(..., checks={...}).

Each returns a function df -> (passed, detail).
"""
from __future__ import annotations

import polars as pl


def unique(*cols: str):
    def f(df: pl.DataFrame):
        dups = df.height - df.select(cols).unique().height
        return dups == 0, f"{dups} duplicate rows on {', '.join(cols)}" if dups else ""
    return f


def not_null(*cols: str):
    def f(df: pl.DataFrame):
        nulls = {c: df[c].null_count() for c in cols if df[c].null_count()}
        return not nulls, ", ".join(f"{c}: {n} nulls" for c, n in nulls.items())
    return f


def rows_between(lo: int, hi: int | None = None):
    def f(df: pl.DataFrame):
        ok = df.height >= lo and (hi is None or df.height <= hi)
        return ok, "" if ok else f"{df.height} rows, expected {lo}..{hi if hi is not None else '∞'}"
    return f


def all_mapped(col: str, show: int = 5):
    """Every row got a value in `col` after a join with a mapping table."""
    def f(df: pl.DataFrame):
        n = df[col].null_count()
        return n == 0, f"{n} unmapped rows in {col}" if n else ""
    return f


def same_total(col: str, expected: float, tol: float = 0.005):
    """Sum of `col` equals an expected control total (e.g. from the source system) within tolerance."""
    def f(df: pl.DataFrame):
        total = df[col].sum() or 0
        ok = abs(total - expected) <= abs(expected) * tol
        return ok, f"sum({col})={total:,.2f} vs expected {expected:,.2f}"
    return f
