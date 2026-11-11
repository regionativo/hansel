"""hansel — replayable data analysis CLI.

  hansel where                              show the workspace folder where analyses live
  hansel new <slug>                         scaffold <workspace>/<date>_<slug>/
  hansel example [qbr]                      create a runnable example analysis (synthetic data + deck)
  hansel install-skill                      install the Claude Code skill to ~/.claude/skills/analysis
  hansel run <analysis>                     run pipeline.py then deliverables.py
  hansel inspect <file> [--slide N]         list shapes (pptx) or cells (xlsx) to find bind targets
  hansel name-shape <pptx> N ID NAME        give a shape a stable name (e.g. hansel:acv_top10)
  hansel bind <analysis> ...                register a binding (metric -> shape/cell)
  hansel metrics <analysis> [names...]      compute metrics and print them (no files touched)
  hansel refresh <analysis> [names...]      update bound values in decks/workbooks
  hansel list                               list analyses
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from datetime import date
from pathlib import Path

import polars as pl

from .pipeline import _utf8_console

PKG = Path(__file__).resolve().parent
TEMPLATE = PKG / "template"


def workspace() -> Path:
    """Where analyses live.
    1. $HANSEL_HOME, if set
    2. <repo>/analyses when running from a source checkout (git clone + editable install)
    3. ~/hansel-analyses otherwise
    """
    if os.environ.get("HANSEL_HOME"):
        return Path(os.environ["HANSEL_HOME"]).expanduser().resolve()
    repo = PKG.parents[1]
    if (repo / "pyproject.toml").exists() and (repo / "src" / "hansel").is_dir():
        return repo / "analyses"
    return Path.home() / "hansel-analyses"


ANALYSES = workspace()


def resolve(analysis: str) -> Path:
    p = Path(analysis).expanduser()
    if p.is_dir():
        return p.resolve()
    hits = sorted(d for d in ANALYSES.glob("*") if d.is_dir() and analysis in d.name)
    if len(hits) == 1:
        return hits[0]
    if not hits:
        sys.exit(f"no analysis matching '{analysis}' in {ANALYSES}")
    sys.exit(f"'{analysis}' is ambiguous: " + ", ".join(h.name for h in hits))


def scaffold(slug: str) -> Path:
    d = ANALYSES / f"{date.today():%Y-%m-%d}_{slug}"
    if d.exists():
        sys.exit(f"{d} already exists")
    ANALYSES.mkdir(parents=True, exist_ok=True)
    shutil.copytree(TEMPLATE, d)
    for sub in ("inputs", "mappings", "overrides", "decks", "excel", "templates", "outputs/data"):
        (d / sub).mkdir(parents=True, exist_ok=True)
    readme = d / "README.md"
    readme.write_text(readme.read_text(encoding="utf-8").replace("{{TITLE}}", slug.replace("-", " ").title())
                      .replace("{{DATE}}", f"{date.today():%Y-%m-%d}"), encoding="utf-8")
    return d


def cmd_new(a):
    print(scaffold(a.slug))


def cmd_where(a):
    print(ANALYSES)


def cmd_example(a):
    from .examples import EXAMPLES
    d = scaffold(f"example-{a.name}")
    EXAMPLES[a.name](d)
    print(d)
    print(f"""
Next:
  hansel run {d.name}
  hansel metrics {d.name}
  hansel inspect "{d / 'decks' / 'QBR_2026.pptx'}"
  marimo edit "{d / 'pipeline.py'}"
See the README walkthrough for binding + refresh.""")


def cmd_install_skill(a):
    src = PKG / "skill" / "SKILL.md"
    dest = Path(a.dest).expanduser() / "analysis"
    dest.mkdir(parents=True, exist_ok=True)
    target = dest / "SKILL.md"
    if target.exists() and target.read_text(encoding="utf-8") != src.read_text(encoding="utf-8") and not a.force:
        sys.exit(f"{target} exists and differs; rerun with --force to overwrite")
    shutil.copy2(src, target)
    print(f"installed Claude Code skill -> {target}")


def cmd_run(a):
    d = resolve(a.analysis)
    for script in ("pipeline.py", "deliverables.py"):
        if (d / script).exists() and not (a.only and a.only != script.split(".")[0]):
            print(f"▶ {script}")
            r = subprocess.run([sys.executable, script], cwd=d)
            if r.returncode:
                sys.exit(f"{script} failed (exit {r.returncode})")


def _print_table(rows: list[dict], width: int = 70):
    if not rows:
        print("(nothing)"); return
    cols = list(rows[0].keys())
    w = {c: min(width, max(len(c), *(len(str(r[c])) for r in rows))) for c in cols}
    print("  ".join(c.ljust(w[c]) for c in cols))
    for r in rows:
        print("  ".join(str(r[c])[: w[c]].ljust(w[c]) for c in cols))


def cmd_inspect(a):
    from .office import inspect_pptx, inspect_xlsx
    p = Path(a.file).expanduser()
    if p.suffix.lower() == ".pptx":
        _print_table(inspect_pptx(p, a.slide))
    else:
        _print_table(inspect_xlsx(p, a.sheet))


def cmd_name_shape(a):
    from .office import rename_shape
    old = rename_shape(Path(a.file).expanduser(), a.slide, a.shape_id, a.name)
    print(f"slide {a.slide}: '{old}' -> '{a.name}'")


def cmd_bind(a):
    from pptx import Presentation
    from . import metrics as M
    from .office import count_in_textframe, find_shape
    from .refresh import _chart_snapshot, load_bindings, save_bindings

    d = resolve(a.analysis)
    if a.metric not in M.load_metrics(d):
        sys.exit(f"metric '{a.metric}' is not in metrics.yaml — define it first")
    fpath = d / a.file
    if not fpath.exists():
        sys.exit(f"{fpath} not found (copy the deck/workbook into the analysis folder first)")
    b = {"metric": a.metric}
    if fpath.suffix.lower() == ".pptx":
        if not a.shape:
            sys.exit("--shape is required for pptx")
        slide_no, sh = find_shape(Presentation(fpath), a.shape)
        b.update(shape=a.shape, mode=a.mode)
        if a.cell:
            b["cell"] = [int(x) for x in a.cell.split(",")]
        if a.mode == "number_in_text":
            if not a.current:
                sys.exit("--current is required: the exact text currently shown, e.g. '$42.3M'")
            tf = sh.table.cell(*b["cell"]).text_frame if a.cell else sh.text_frame
            n = count_in_textframe(tf, a.current)
            if n != 1:
                sys.exit(f"'{a.current}' appears {n} times in shape (needs exactly 1). Shape text: {tf.text!r}")
            b["last_written"] = a.current
        elif a.mode == "text":
            b["last_written"] = (sh.table.cell(*b["cell"]).text_frame if a.cell else sh.text_frame).text
            if a.template:
                b["template"] = a.template
        elif a.mode == "table":
            t = sh.table
            b["start_row"], b["start_col"] = a.start_row, a.start_col
            b["last_written"] = None  # first refresh writes it
        elif a.mode == "chart":
            b["last_written"] = _chart_snapshot(sh.chart)
        where = f"slide {slide_no}"
    else:
        from openpyxl import load_workbook
        if not a.cell or "!" not in a.cell:
            sys.exit("--cell 'Sheet!B4' is required for Excel")
        sheet, coord = a.cell.split("!")
        b["cell"] = a.cell
        b["last_written"] = load_workbook(fpath)[sheet.strip("'")][coord].value
        where = a.cell
    if a.request:
        b["request"] = a.request
    bpath, data = load_bindings(d)
    entry = next((f for f in data["files"] if f["path"] == a.file), None)
    if entry is None:
        entry = {"path": a.file, "bindings": []}
        data["files"].append(entry)
    key = b.get("shape", b.get("cell"))
    entry["bindings"] = [x for x in entry["bindings"]
                         if not (x.get("shape", x.get("cell")) == key and x["metric"] == a.metric)] + [b]
    save_bindings(bpath, data)
    print(f"bound {a.metric} -> {a.file} ({where})")


def cmd_metrics(a):
    from . import metrics as M
    d = resolve(a.analysis)
    defs = M.load_metrics(d)
    for name, v in M.compute_all(d, a.names or None).items():
        if isinstance(v, pl.DataFrame):
            print(f"{name}:  [table {v.height}x{v.width}]")
            with pl.Config(tbl_rows=15, tbl_hide_dataframe_shape=True):
                print(v)
        else:
            print(f"{name}:  {M.fmt(v, defs[name])}   (raw: {v})")


def cmd_refresh(a):
    from .refresh import refresh
    d = resolve(a.analysis)
    rep = refresh(d, a.names or None, dry_run=a.dry_run, force=a.force, files=a.file)
    if not rep:
        print("nothing bound (or nothing matched)"); return
    _print_table([{"status": r["status"], "target": r["target"], "metric": r["metric"],
                   "old": r["old"] if not isinstance(r["old"], (list, dict)) else "…",
                   "new": r["new"], "detail": r["detail"]} for r in rep], width=60)
    flagged = [r for r in rep if r["status"] in ("SKIPPED", "ERROR")]
    print(("\n(dry run — no files changed)" if a.dry_run else "\nprevious versions archived in outputs/archive/")
          + (f"\n⚠ {len(flagged)} binding(s) need attention" if flagged else ""))
    if flagged:
        sys.exit(2)


def cmd_list(a):
    if not ANALYSES.exists():
        print(f"(no analyses yet in {ANALYSES})"); return
    for d in sorted(ANALYSES.glob("*")):
        if d.is_dir():
            print(d.name)


def main(argv=None):
    _utf8_console()
    p = argparse.ArgumentParser(prog="hansel", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)

    x = s.add_parser("where"); x.set_defaults(fn=cmd_where)
    x = s.add_parser("new"); x.add_argument("slug"); x.set_defaults(fn=cmd_new)
    x = s.add_parser("example"); x.add_argument("name", nargs="?", default="qbr", choices=["qbr"]); x.set_defaults(fn=cmd_example)
    x = s.add_parser("install-skill"); x.add_argument("--dest", default="~/.claude/skills"); x.add_argument("--force", action="store_true"); x.set_defaults(fn=cmd_install_skill)
    x = s.add_parser("run"); x.add_argument("analysis"); x.add_argument("--only", choices=["pipeline", "deliverables"]); x.set_defaults(fn=cmd_run)
    x = s.add_parser("inspect"); x.add_argument("file"); x.add_argument("--slide", type=int); x.add_argument("--sheet"); x.set_defaults(fn=cmd_inspect)
    x = s.add_parser("name-shape"); x.add_argument("file"); x.add_argument("slide", type=int); x.add_argument("shape_id", type=int); x.add_argument("name"); x.set_defaults(fn=cmd_name_shape)
    x = s.add_parser("bind")
    x.add_argument("analysis"); x.add_argument("--file", required=True, help="path relative to the analysis, e.g. decks/QBR.pptx")
    x.add_argument("--metric", required=True); x.add_argument("--shape"); x.add_argument("--cell", help="pptx table cell 'r,c' or Excel 'Sheet!B4'")
    x.add_argument("--mode", default="number_in_text", choices=["number_in_text", "text", "table", "chart"])
    x.add_argument("--current", help="exact text currently shown (number_in_text)"); x.add_argument("--template")
    x.add_argument("--start-row", type=int, default=1); x.add_argument("--start-col", type=int, default=0)
    x.add_argument("--request", help="the original plain-language ask, kept for traceability"); x.set_defaults(fn=cmd_bind)
    x = s.add_parser("metrics"); x.add_argument("analysis"); x.add_argument("names", nargs="*"); x.set_defaults(fn=cmd_metrics)
    x = s.add_parser("refresh"); x.add_argument("analysis"); x.add_argument("names", nargs="*", help="metric or shape names; default all")
    x.add_argument("--file", action="append"); x.add_argument("--dry-run", action="store_true"); x.add_argument("--force", action="store_true"); x.set_defaults(fn=cmd_refresh)
    x = s.add_parser("list"); x.set_defaults(fn=cmd_list)

    a = p.parse_args(argv)
    a.fn(a)


if __name__ == "__main__":
    main()
