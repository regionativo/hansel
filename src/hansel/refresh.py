"""Refresh bound values in existing decks/workbooks from metrics.

bindings.yaml:

  files:
    - path: decks/QBR_2026.pptx
      bindings:
        - metric: acv_top10_deals_2026
          shape: "hansel:acv_top10_2026"      # PowerPoint shape name (stable even if slides move)
          mode: number_in_text             # number_in_text | text | table | chart
          last_written: "$42.3M"           # what the slide shows now; guards against hand edits
          request: "Update the ACV for the top 10 deals in 2026 on slide 15"
    - path: excel/model.xlsx
      bindings:
        - metric: acv_top10_deals_2026
          cell: "Summary!B4"
          last_written: 42300000

Rules: only bound elements change; previous file is archived to outputs/archive/ first;
a value that no longer matches `last_written` was edited by hand -> skipped and flagged.
"""
from __future__ import annotations

import shutil
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

import polars as pl
from pptx import Presentation
from ruamel.yaml import YAML

from . import metrics as M
from .office import (count_in_textframe, find_shape, replace_in_textframe, set_whole_text,
                     write_chart, write_table)

yaml = YAML()
yaml.preserve_quotes = True
yaml.width = 4096


def load_bindings(adir: Path):
    p = adir / "bindings.yaml"
    if not p.exists():
        return p, {"files": []}
    return p, (yaml.load(p.read_text(encoding="utf-8")) or {"files": []})


def save_bindings(p: Path, data) -> None:
    """Serialize fully first, then atomically replace — a failed dump never truncates the file."""
    import io, os
    buf = io.StringIO()
    yaml.dump(data, buf)
    tmp = p.with_suffix(".yaml.tmp")
    tmp.write_text(buf.getvalue(), encoding="utf-8")
    os.replace(tmp, p)


def _table_cells(df: pl.DataFrame, metric: dict) -> list[list[str]]:
    return [[M.fmt(v, metric, col) for col, v in zip(df.columns, row)] for row in df.iter_rows()]


def _chart_snapshot(chart) -> dict:
    plot = chart.plots[0]
    return {"categories": [str(c) for c in plot.categories],  # plain str for YAML
            "series": {str(s.name): [None if v is None else round(float(v), 6) for v in s.values] for s in plot.series}}


def _df_snapshot(df: pl.DataFrame) -> dict:
    return {"categories": [str(v) for v in df[df.columns[0]].to_list()],
            "series": {str(c): [None if v is None else round(float(v), 6) for v in df[c].to_list()] for c in df.columns[1:]}}


def _plain(x):
    """ruamel objects -> plain python for comparison."""
    if isinstance(x, dict):
        return {str(k): _plain(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [_plain(v) for v in x]
    return x


def refresh(adir: Path, only: list[str] | None = None, dry_run: bool = False,
            force: bool = False, files: list[str] | None = None) -> list[dict]:
    bpath, data = load_bindings(adir)
    metric_defs = M.load_metrics(adir)
    con = M.connect(adir)
    cache: dict[str, Any] = {}
    report: list[dict] = []
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")

    def value(name):
        if name not in cache:
            if name not in metric_defs:
                raise KeyError(f"metric '{name}' not defined in metrics.yaml")
            cache[name] = M.evaluate(con, name, metric_defs[name])
        return cache[name]

    for f in data.get("files", []):
        if files and f["path"] not in files:
            continue
        fpath = adir / f["path"]
        todo = [b for b in f.get("bindings", []) if not only or b["metric"] in only
                or str(b.get("shape", b.get("cell"))) in only]
        if not todo:
            continue
        if not fpath.exists():
            report += [_err(f["path"], b, "file not found") for b in todo]
            continue
        is_pptx = fpath.suffix.lower() == ".pptx"
        if is_pptx:
            doc = Presentation(fpath)
        else:
            from openpyxl import load_workbook
            with zipfile.ZipFile(fpath) as z:
                risky = [n for n in z.namelist() if n.startswith(("xl/charts/", "xl/drawings/", "xl/pivot"))]
            if risky and not force:
                report += [_err(f["path"], b, "workbook has charts/images/pivots that would be lost on save; "
                                "rerun with --force or move bound cells to a data sheet") for b in todo]
                continue
            doc = load_workbook(fpath, keep_vba=fpath.suffix.lower() == ".xlsm")

        changed = False
        for b in todo:
            mdef = metric_defs.get(b["metric"], {})
            row = {"file": f["path"], "metric": b["metric"],
                   "target": b.get("shape") or b.get("cell"), "status": "", "old": b.get("last_written"), "new": None, "detail": ""}
            report.append(row)
            try:
                v = value(b["metric"])
                if is_pptx:
                    slide_no, sh = find_shape(doc, b["shape"])
                    row["target"] = f"slide {slide_no} · {b['shape']}"
                    mode = b.get("mode", "number_in_text")
                    if mode in ("number_in_text", "text"):
                        if isinstance(v, pl.DataFrame):
                            raise ValueError(f"metric returns a {v.shape} table; use mode table/chart")
                        new = M.fmt(v, mdef)
                        if b.get("template"):
                            new = b["template"].format(value=new)
                        tf = sh.table.cell(*b["cell"]).text_frame if b.get("cell") else sh.text_frame
                        old = str(b["last_written"])
                        row["new"] = new
                        if mode == "text":
                            if tf.text != old and not force:
                                row.update(status="SKIPPED", detail=f"shape now reads '{tf.text}' (edited by hand?)"); continue
                            if tf.text == new:
                                row["status"] = "unchanged"; continue
                            set_whole_text(tf, new)
                        else:
                            n = count_in_textframe(tf, old)
                            if n == 0:
                                row.update(status="SKIPPED", detail=f"'{old}' not found; shape reads '{' '.join(tf.text.split())}' (edited by hand?)"); continue
                            if n > 1:
                                row.update(status="SKIPPED", detail=f"'{old}' appears {n} times in the shape; ambiguous"); continue
                            if new == old:
                                row["status"] = "unchanged"; continue
                            replace_in_textframe(tf, old, new)
                    elif mode == "table":
                        if not isinstance(v, pl.DataFrame):
                            raise ValueError("table mode needs a metric that returns a table")
                        cells = _table_cells(v, mdef)
                        sr, sc = b.get("start_row", 1), b.get("start_col", 0)
                        t = sh.table
                        current = [[t.cell(sr + r, sc + c).text for c in range(len(cells[0]))]
                                   for r in range(min(len(cells), len(t.rows) - sr))] if cells else []
                        prev = _plain(b.get("last_written"))
                        row.update(old=f"{len(prev or [])} rows", new=f"{len(cells)} rows")
                        if prev is not None and current != prev and not force:
                            row.update(status="SKIPPED", detail="table cells differ from last refresh (edited by hand?)"); continue
                        if current == cells:
                            row["status"] = "unchanged"; continue
                        write_table(t, v, cells, sr, sc)
                        b["last_written"] = cells
                    elif mode == "chart":
                        if not isinstance(v, pl.DataFrame):
                            raise ValueError("chart mode needs a metric that returns a table")
                        current, new_snap = _chart_snapshot(sh.chart), _df_snapshot(v)
                        prev = _plain(b.get("last_written"))
                        row.update(old=f"{len(current['categories'])} categories", new=f"{len(new_snap['categories'])} categories")
                        if prev is not None and current != prev and not force:
                            row.update(status="SKIPPED", detail="chart data differs from last refresh (edited by hand?)"); continue
                        if current == new_snap:
                            row["status"] = "unchanged"; continue
                        write_chart(sh.chart, v)
                        b["last_written"] = new_snap
                    else:
                        raise ValueError(f"unknown mode '{mode}'")
                    if mode in ("number_in_text", "text"):
                        b["last_written"] = row["new"]
                else:  # Excel cell
                    sheet, coord = b["cell"].split("!")
                    cell = doc[sheet.strip("'")][coord]
                    if isinstance(v, pl.DataFrame):
                        raise ValueError("Excel cell bindings need a scalar metric")
                    v = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else v
                    old = b.get("last_written")
                    row["new"] = v
                    same = (lambda a, c: a == c or (isinstance(a, (int, float)) and isinstance(c, (int, float))
                                                    and abs(a - c) <= 1e-9 * max(1, abs(c))))
                    if old is not None and not same(cell.value, old) and not force:
                        row.update(status="SKIPPED", detail=f"cell now holds {cell.value!r} (edited by hand?)"); continue
                    if same(cell.value, v):
                        row["status"] = "unchanged"; continue
                    cell.value = v
                    b["last_written"] = v
                row["status"] = "updated"
                changed = True
            except Exception as e:  # noqa: BLE001
                row.update(status="ERROR", detail=str(e))

        if changed and not dry_run:
            arch = adir / "outputs" / "archive"
            arch.mkdir(parents=True, exist_ok=True)
            shutil.copy2(fpath, arch / f"{fpath.stem}__before-{ts}{fpath.suffix}")
            doc.save(fpath)

    if not dry_run and any(r["status"] == "updated" for r in report):
        save_bindings(bpath, data)
    if report:
        _write_report(adir, report, ts, dry_run)
    return report


def _err(path: str, b, detail: str) -> dict:
    return {"file": path, "metric": b["metric"], "target": b.get("shape") or b.get("cell"),
            "status": "ERROR", "old": b.get("last_written"), "new": None, "detail": detail}


def _write_report(adir: Path, report: list[dict], ts: str, dry_run: bool):
    title = f"Refresh {'(dry run) ' if dry_run else ''}{datetime.now():%Y-%m-%d %H:%M:%S}"
    lines = [f"\n## {title}\n", "| File | Target | Metric | Old | New | Status |", "|---|---|---|---|---|---|"]
    for r in report:
        st = r["status"] + (f" — {r['detail']}" if r["detail"] else "")
        lines.append(f"| {r['file']} | {r['target']} | {r['metric']} | {_short(r['old'])} | {_short(r['new'])} | {st} |")
    with open(adir / "RUN_LOG.md", "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def _short(x) -> str:
    s = "" if x is None else str(x)
    return s if len(s) < 40 else s[:37] + "..."
