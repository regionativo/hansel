"""Named metrics: defined once in metrics.yaml, computed with DuckDB SQL over outputs/data/*.

metrics.yaml example:

  acv_top10_deals_2026:
    description: Sum of ACV for the 10 largest deals closing in 2026
    sql: |
      select sum(acv) from (
        select acv from deals where year(close_date) = 2026 order by acv desc limit 10)
    format: "${:,.1f}M"
    scale: 1000000

A metric returning one cell is a scalar; more rows/cols is a table (for table/chart bindings).
"""
from __future__ import annotations

from pathlib import Path
from typing import Any

import duckdb
import polars as pl
import yaml


def load_metrics(analysis_dir: Path) -> dict[str, dict]:
    p = analysis_dir / "metrics.yaml"
    return (yaml.safe_load(p.read_text(encoding="utf-8")) or {}) if p.exists() else {}


def connect(analysis_dir: Path) -> duckdb.DuckDBPyConnection:
    con = duckdb.connect()
    data = analysis_dir / "outputs" / "data"
    for f in sorted(data.glob("*.parquet")):
        con.execute(f"create or replace view \"{f.stem}\" as select * from read_parquet('{f}')")
    for f in sorted(data.glob("*.csv")):
        if not (data / f"{f.stem}.parquet").exists():
            con.execute(f"create or replace view \"{f.stem}\" as select * from read_csv_auto('{f}')")
    return con


def evaluate(con, name: str, metric: dict) -> Any:
    df = con.sql(metric["sql"]).pl()
    if df.shape == (1, 1):
        return df.item()
    return df


def fmt(value: Any, metric: dict, column: str | None = None) -> str:
    """Format a scalar using the metric's `format`/`scale` (or per-column `columns:` overrides)."""
    spec = metric
    if column and column in (metric.get("columns") or {}):
        spec = metric["columns"][column]
    if value is None:
        return spec.get("null", "–")
    if isinstance(value, (int, float)):
        value = value / spec.get("scale", 1)
        return spec.get("format", "{:,}").format(value)
    return str(value) if "format" not in spec else spec["format"].format(value)


def compute_all(analysis_dir: Path, only: list[str] | None = None) -> dict[str, Any]:
    metrics = load_metrics(analysis_dir)
    con = connect(analysis_dir)
    return {n: evaluate(con, n, m) for n, m in metrics.items() if not only or n in only}
