"""Runnable example analyses (synthetic data only)."""
from __future__ import annotations

import datetime as dt
import random
import shutil
from pathlib import Path

import polars as pl

HERE = Path(__file__).parent


def qbr(d: Path) -> None:
    """Sales QBR: 200 synthetic deals, a region mapping, and a 4-slide deck to refresh."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches, Pt

    rnd = random.Random(7)
    regions = ["NA", "EMEA", "APAC", "LATAM"]
    rows = []
    for i in range(1, 201):
        y = rnd.choice([2025, 2026, 2026])
        rows.append({
            "deal_id": f"D{i:04d}", "customer": f"Cust {rnd.randint(1, 80)}", "region": rnd.choice(regions),
            "close_date": dt.date(y, rnd.randint(1, 12), rnd.randint(1, 28)),
            "acv": round(rnd.lognormvariate(12.3, 0.9), 0),
            "stage": rnd.choice(["Won", "Won", "Commit", "Pipeline"]),
        })
    pl.DataFrame(rows).write_csv(d / "inputs" / "deals.csv")
    pl.DataFrame({"region": regions,
                  "region_name": ["North America", "Europe & ME", "Asia Pacific", "Latin America"]}
                 ).write_csv(d / "mappings" / "regions.csv")

    shutil.copy(HERE / "qbr_pipeline.py", d / "pipeline.py")
    shutil.copy(HERE / "qbr_metrics.yaml", d / "metrics.yaml")

    prs = Presentation()
    blank = prs.slide_layouts[6]
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Q4 Business Review"
    s = prs.slides.add_slide(blank)
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text_frame.text = \
        "Agenda: pipeline, top deals, regions"
    s = prs.slides.add_slide(blank)
    p = s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text_frame.paragraphs[0]
    # number deliberately split across runs, as real decks often store it
    for txt, bold in [("Top 10 deals in 2026 represent ", False), ("$4", True), ("2.3M", True),
                      (" in ACV, up vs plan.", False)]:
        r = p.add_run(); r.text = txt; r.font.bold = bold; r.font.size = Pt(20)
    t = s.shapes.add_table(5, 2, Inches(1), Inches(2.5), Inches(5), Inches(2)).table
    t.cell(0, 0).text, t.cell(0, 1).text = "Region", "ACV 2026"
    for i, name in enumerate(["North America", "Europe & ME", "Asia Pacific", "Latin America"], 1):
        t.cell(i, 0).text, t.cell(i, 1).text = name, "$0.0M"
    s = prs.slides.add_slide(blank)
    cd = CategoryChartData(); cd.categories = ["Q1", "Q2", "Q3", "Q4"]; cd.add_series("ACV ($M)", [1, 1, 1, 1])
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(8), Inches(5), cd)
    prs.save(d / "decks" / "QBR_2026.pptx")


EXAMPLES = {"qbr": qbr}
