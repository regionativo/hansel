"""Surgical edits to existing PowerPoint / Excel files, plus inspection helpers."""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

import polars as pl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.shapes.group import GroupShape


# ======================= PowerPoint =======================

def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if isinstance(sh, GroupShape):
            yield from iter_shapes(sh.shapes)


def find_shape(prs, name: str):
    hits = [(i, sh) for i, slide in enumerate(prs.slides, 1)
            for sh in iter_shapes(slide.shapes) if sh.name == name]
    if not hits:
        raise LookupError(f"no shape named '{name}'")
    if len(hits) > 1:
        raise LookupError(f"shape name '{name}' is used {len(hits)} times (slides {[h[0] for h in hits]})")
    return hits[0]


def shape_kind(sh) -> str:
    if getattr(sh, "has_chart", False) and sh.has_chart:
        return "chart"
    if getattr(sh, "has_table", False) and sh.has_table:
        return "table"
    if isinstance(sh, GroupShape):
        return "group"
    if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
        return "text"
    return sh.shape_type and str(sh.shape_type).split(".")[-1].lower() or "other"


def inspect_pptx(path: Path, slide: int | None = None) -> list[dict]:
    prs = Presentation(path)
    rows = []
    for i, s in enumerate(prs.slides, 1):
        if slide and i != slide:
            continue
        for sh in iter_shapes(s.shapes):
            kind = shape_kind(sh)
            text = ""
            if kind == "text":
                text = sh.text_frame.text
            elif kind == "table":
                t = sh.table
                text = f"{len(t.rows)}x{len(t.columns)} | " + " / ".join(
                    c.text for c in t.rows[0].cells)
            elif kind == "chart":
                ch = sh.chart
                text = f"{ch.chart_type} | series: " + ", ".join(p.name for p in ch.plots[0].series) \
                    if ch.plots else str(ch.chart_type)
            rows.append({"slide": i, "id": sh.shape_id, "name": sh.name, "kind": kind,
                         "text": " ".join(text.split())})
    return rows


def rename_shape(path: Path, slide: int, shape_id: int, new_name: str) -> str:
    prs = Presentation(path)
    for sh in iter_shapes(prs.slides[slide - 1].shapes):
        if sh.shape_id == shape_id:
            old = sh.name
            sh.name = new_name
            prs.save(path)
            return old
    raise LookupError(f"no shape id {shape_id} on slide {slide}")


def replace_in_textframe(tf, old: str, new: str) -> int:
    """Replace `old` with `new` inside a text frame, even if `old` spans several runs.
    Formatting of the first affected run is kept. Returns number of replacements."""
    n = 0
    for p in tf.paragraphs:
        while True:
            runs = list(p.runs)
            full = "".join(r.text for r in runs)
            i = full.find(old)
            if i < 0:
                break
            end, pos, first = i + len(old), 0, True
            for r in runs:
                rs, re_ = pos, pos + len(r.text)
                pos = re_
                if re_ <= i or rs >= end:
                    continue
                a, b = max(i, rs) - rs, min(end, re_) - rs
                if first:
                    r.text = r.text[:a] + new + r.text[b:]
                    first = False
                else:
                    r.text = r.text[:a] + r.text[b:]
            n += 1
            if old in new:  # avoid infinite loop when new contains old
                break
    return n


def count_in_textframe(tf, s: str) -> int:
    return sum("".join(r.text for r in p.runs).count(s) for p in tf.paragraphs)


def set_whole_text(tf, new: str) -> str:
    """Replace all text in a frame, keeping the first run's formatting."""
    old = tf.text
    p0 = tf.paragraphs[0]
    runs = p0.runs
    if runs:
        runs[0].text = new
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p0.text = new
    for p in tf.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    return old


def write_table(table, df: pl.DataFrame, cells: list[list[str]], start_row: int = 1, start_col: int = 0):
    """Write pre-formatted strings into an existing pptx table (keeps cell formatting)."""
    need_r, need_c = start_row + len(cells), start_col + (len(cells[0]) if cells else 0)
    if need_r > len(table.rows) or need_c > len(table.columns):
        raise ValueError(f"table is {len(table.rows)}x{len(table.columns)}, data needs {need_r}x{need_c}")
    for r, row in enumerate(cells):
        for c, val in enumerate(row):
            cell = table.cell(start_row + r, start_col + c)
            tf = cell.text_frame
            set_whole_text(tf, val)


def write_chart(chart, df: pl.DataFrame):
    """First column = categories, remaining numeric columns = series."""
    cd = CategoryChartData()
    cd.categories = [str(v) for v in df[df.columns[0]].to_list()]
    for col in df.columns[1:]:
        cd.add_series(col, [None if v is None else float(v) for v in df[col].to_list()])
    chart.replace_data(cd)


# ======================= Excel =======================

def inspect_xlsx(path: Path, sheet: str | None = None, max_rows: int = 40) -> list[dict]:
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=False)
    rows = []
    for ws in wb.worksheets:
        if sheet and ws.title != sheet:
            continue
        for row in ws.iter_rows(max_row=max_rows):
            for c in row:
                if c.value is not None:
                    rows.append({"sheet": ws.title, "cell": c.coordinate, "value": c.value})
    return rows


def write_workbook(path: Path, sheets: dict[str, pl.DataFrame], lineage_from: Path | None = None,
                   formats: dict[str, dict[str, str]] | None = None) -> Path:
    """Create a new Excel deliverable from clean tables, plus a 'Lineage' sheet."""
    import xlsxwriter
    path.parent.mkdir(parents=True, exist_ok=True)
    with xlsxwriter.Workbook(path) as wb:
        for name, df in sheets.items():
            df.write_excel(workbook=wb, worksheet=name[:31], autofit=True,
                           column_formats=(formats or {}).get(name), table_style="Table Style Light 9")
        if lineage_from and lineage_from.exists():
            lin = json.loads(lineage_from.read_text(encoding="utf-8"))
            ws = wb.add_worksheet("Lineage")
            bold = wb.add_format({"bold": True})
            r = 0
            ws.write(r, 0, "Analysis", bold); ws.write(r, 1, lin["analysis"]); r += 1
            ws.write(r, 0, "Pipeline run", bold); ws.write(r, 1, lin["run_at"]); r += 1
            ws.write(r, 0, "File built", bold); ws.write(r, 1, datetime.now().isoformat(timespec="seconds")); r += 2
            ws.write(r, 0, "Inputs", bold); r += 1
            for i in lin["inputs"]:
                ws.write_row(r, 0, [i["path"], i["rows"], i["modified"]]); r += 1
            r += 1
            ws.write_row(r, 0, ["#", "Step", "Rows in", "Rows out", "Checks"], bold); r += 1
            for n, s in enumerate(lin["steps"], 1):
                checks = "; ".join(("OK " if c["passed"] else "FAIL ") + c["name"] for c in s["checks"])
                ws.write_row(r, 0, [n, s["name"], s["rows_in"] if s["rows_in"] is not None else "",
                                    s["rows_out"], checks]); r += 1
            ws.set_column(0, 0, 14); ws.set_column(1, 1, 50); ws.set_column(4, 4, 60)
    return path
