"""End-to-end: example -> run -> bind -> refresh -> data changes + hand edit -> refresh."""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import duckdb
import pytest
from openpyxl import Workbook, load_workbook
from pptx import Presentation


@pytest.fixture()
def hansel(tmp_path):
    env = {**os.environ, "HANSEL_HOME": str(tmp_path / "ws"), "PYTHONIOENCODING": "utf-8"}

    def run(*args, ok=(0,)):
        r = subprocess.run([sys.executable, "-m", "hansel.cli", *args], env=env,
                           capture_output=True, text=True, encoding="utf-8")
        assert r.returncode in ok, f"hansel {' '.join(args)} -> {r.returncode}\n{r.stdout}\n{r.stderr}"
        return r
    return run


def top10(d: Path) -> float:
    return duckdb.sql(f"""select sum(acv) from (select acv from read_parquet('{(d / 'outputs/data/deals.parquet').as_posix()}')
                          where year(close_date)=2026 order by acv desc limit 10)""").pl().item()


def slide3(d: Path):
    s = Presentation(d / "decks" / "QBR_2026.pptx").slides[2]
    tb = next(sh for sh in s.shapes if sh.name == "hansel:acv_top10_2026")
    tbl = next(sh for sh in s.shapes if sh.has_table).table
    return tb.text_frame, [[c.text for c in r.cells] for r in tbl.rows]


def test_full_story(hansel, tmp_path):
    d = Path(hansel("example", "qbr").stdout.splitlines()[0].strip())
    assert (d / "decks" / "QBR_2026.pptx").exists()

    # pipeline: logged steps, checks, outputs, Excel deliverable with Lineage sheet
    hansel("run", d.name)
    log = (d / "RUN_LOG.md").read_text(encoding="utf-8")
    assert "every region mapped" in log and "keep Won + Commit" in log
    xlsx = next((d / "outputs" / "excel").glob("*.xlsx"))
    assert "Lineage" in load_workbook(xlsx).sheetnames

    # bind three targets in the deck
    deck = str(d / "decks" / "QBR_2026.pptx")
    hansel("name-shape", deck, "3", "2", "hansel:acv_top10_2026")
    hansel("name-shape", deck, "3", "3", "hansel:acv_by_region")
    hansel("name-shape", deck, "4", "2", "hansel:acv_by_quarter")
    f = ["--file", "decks/QBR_2026.pptx"]
    hansel("bind", d.name, *f, "--metric", "acv_top10_deals_2026", "--shape", "hansel:acv_top10_2026", "--current", "$42.3M")
    hansel("bind", d.name, *f, "--metric", "acv_2026_by_region", "--shape", "hansel:acv_by_region", "--mode", "table")
    hansel("bind", d.name, *f, "--metric", "acv_2026_by_quarter", "--shape", "hansel:acv_by_quarter", "--mode", "chart")

    # first refresh
    hansel("refresh", d.name)
    v1 = f"${top10(d) / 1e6:,.1f}M"
    tf, table = slide3(d)
    assert v1 in tf.text and "$42.3M" not in tf.text
    bold_runs = [r.text for r in tf.paragraphs[0].runs if r.font.bold]
    assert v1 in "".join(bold_runs), "number formatting (bold) must be preserved"
    assert table[1][0] == "North America" and table[1][1].startswith("$")
    assert any((d / "outputs" / "archive").iterdir())

    # data changes + someone hand-edits one table cell
    with open(d / "inputs" / "deals.csv", "a", encoding="utf-8") as fh:
        fh.write("D9999,Cust 99,EMEA,2026-11-30,2500000.0,Won\n")
    prs = Presentation(deck)
    t = next(sh for sh in prs.slides[2].shapes if sh.name == "hansel:acv_by_region").table
    t.cell(4, 1).text_frame.paragraphs[0].runs[0].text = "$9.0M (adj.)"
    prs.save(deck)
    hansel("run", d.name, "--only", "pipeline")
    r = hansel("refresh", d.name, ok=(2,))  # exit 2 = something needs attention
    assert "SKIPPED" in r.stdout
    v2 = f"${top10(d) / 1e6:,.1f}M"
    assert v2 != v1
    tf, table = slide3(d)
    assert v2 in tf.text, "number updated from new data"
    assert table[4][1] == "$9.0M (adj.)", "hand edit must not be overwritten"

    # Excel cell binding
    wbk = Workbook(); ws = wbk.active; ws.title = "Summary"; ws["B4"] = 1; wbk.save(d / "excel" / "model.xlsx")
    hansel("bind", d.name, "--file", "excel/model.xlsx", "--metric", "acv_top10_deals_2026", "--cell", "Summary!B4")
    hansel("refresh", d.name, "acv_top10_deals_2026", "--file", "excel/model.xlsx")
    assert abs(load_workbook(d / "excel" / "model.xlsx")["Summary"]["B4"].value - top10(d)) < 1e-6


def test_excel_with_chart_is_refused(hansel):
    from openpyxl.chart import BarChart, Reference
    d = Path(hansel("example", "qbr").stdout.splitlines()[0].strip())
    hansel("run", d.name, "--only", "pipeline")
    wbk = Workbook(); ws = wbk.active; ws.title = "Summary"
    for i in range(1, 4):
        ws.append([i])
    ch = BarChart(); ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=3)); ws.add_chart(ch, "C1")
    wbk.save(d / "excel" / "charted.xlsx")
    hansel("bind", d.name, "--file", "excel/charted.xlsx", "--metric", "acv_top10_deals_2026", "--cell", "Summary!A1")
    r = hansel("refresh", d.name, "--file", "excel/charted.xlsx", ok=(2,))
    assert "would be lost" in r.stdout
