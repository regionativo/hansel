# Data pipeline: inputs/ + mappings/ + overrides/  ->  outputs/data/*.parquet
# Run headless:   hansel run <analysis>        (or: python pipeline.py)
# Inspect steps:  marimo edit pipeline.py  (click through each step's table)
#
# Rules: every transformation goes through wb.step()/wb.sql(); never edit inputs/;
# manual corrections live in overrides/ with a reason column.
import marimo

app = marimo.App(width="medium")


@app.cell
def _():
    import marimo as mo
    import polars as pl
    from hansel import Workbench, checks as c

    wb = Workbench(mo.notebook_dir())
    return c, mo, pl, wb


@app.cell
def _(c, pl, wb):
    # 1. Load inputs (example — replace)
    # raw = wb.read("inputs/source.xlsx", sheet_name="Data")
    raw = wb.step("example data", pl.DataFrame({"id": [1, 2, 3], "value": [10.0, 20.0, 30.0]}),
                  checks={"unique id": c.unique("id")})
    raw
    return (raw,)


@app.cell
def _(raw, wb):
    # 2. Transform — prefer SQL for readability; each wb.sql/wb.step is one logged step
    result = wb.sql("double values", "select id, value * 2 as value from raw", raw=raw)
    result
    return (result,)


@app.cell
def _(result, wb):
    # 3. Save clean tables (metrics.yaml and deliverables.py read these by name)
    wb.save(result, "result")
    wb.finish()
    return


if __name__ == "__main__":
    app.run()
