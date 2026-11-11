# Data pipeline: inputs/ + mappings/ + overrides/  ->  outputs/data/*.parquet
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
def _(c, wb):
    deals_raw = wb.read("inputs/deals.csv")
    regions = wb.mapping("mappings/regions.csv")
    return deals_raw, regions


@app.cell
def _(c, deals_raw, regions, wb):
    deals = wb.sql(
        "map region codes to names",
        "select d.*, r.region_name from deals_raw d left join regions r using (region)",
        deals_raw=deals_raw, regions=regions,
        checks={"every region mapped": c.all_mapped("region_name"),
                "deal_id unique": c.unique("deal_id")},
    )
    deals
    return (deals,)


@app.cell
def _(deals, wb):
    booked = wb.sql("keep Won + Commit", "select * from deals where stage in ('Won','Commit')", deals=deals)
    wb.save(booked, "deals")
    wb.finish()
    return


if __name__ == "__main__":
    app.run()
