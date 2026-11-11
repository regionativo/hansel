"""Deliverables: outputs/data/*.parquet -> new Excel files (with Lineage sheet) / decks.

This builds NEW files. To update numbers inside EXISTING decks/workbooks, use
bindings.yaml + `hansel refresh <analysis>` instead.
"""
from datetime import date
from pathlib import Path

import polars as pl
from hansel import write_workbook

HERE = Path(__file__).resolve().parent
DATA = HERE / "outputs" / "data"

if __name__ == "__main__":
    tables = {p.stem: pl.read_parquet(p) for p in sorted(DATA.glob("*.parquet"))}
    if tables:
        out = write_workbook(HERE / "outputs" / "excel" / f"{HERE.name}_{date.today():%Y%m%d}.xlsx",
                             tables, lineage_from=DATA / "_lineage.json")
        print(f"  wrote  {out.relative_to(HERE)}")
