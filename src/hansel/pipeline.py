"""Workbench: named, logged, checked transformation steps.

Every transformation in an analysis goes through `wb.step(...)` or `wb.sql(...)`,
so each run leaves a trace: rows in/out, checks passed/failed, outputs written.
"""
from __future__ import annotations

import json
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import duckdb
import polars as pl

Check = Callable[[pl.DataFrame], "bool | tuple[bool, str]"]


@dataclass
class StepRecord:
    name: str
    rows_in: int | None
    rows_out: int
    cols_out: int
    seconds: float
    checks: list[dict] = field(default_factory=list)
    note: str = ""


class CheckFailed(Exception):
    pass


class Workbench:
    def __init__(self, analysis_dir: str | Path | None = None, strict: bool = True):
        _utf8_console()
        self.dir = Path(analysis_dir or Path.cwd()).resolve()
        if self.dir.is_file():
            self.dir = self.dir.parent
        self.strict = strict
        self.steps: list[StepRecord] = []
        self.inputs: list[dict] = []
        self.saved: list[dict] = []
        self.started = datetime.now()
        self.con = duckdb.connect()
        (self.dir / "outputs" / "data").mkdir(parents=True, exist_ok=True)

    # ---------- inputs ----------
    def read(self, rel_path: str, name: str | None = None, **kw) -> pl.DataFrame:
        """Read an input file (csv/xlsx/parquet). Logged as an input and as a step."""
        p = self.dir / rel_path
        t = time.time()
        suf = p.suffix.lower()
        if suf == ".csv":
            df = pl.read_csv(p, try_parse_dates=True, **kw)
        elif suf in (".xlsx", ".xlsm", ".xls"):
            df = pl.read_excel(p, **kw)
        elif suf == ".parquet":
            df = pl.read_parquet(p, **kw)
        else:
            raise ValueError(f"Unsupported input type: {p}")
        st = p.stat()
        self.inputs.append({
            "path": rel_path,
            "rows": df.height,
            "modified": datetime.fromtimestamp(st.st_mtime).isoformat(timespec="seconds"),
            "bytes": st.st_size,
            **({"options": {k: str(v) for k, v in kw.items()}} if kw else {}),
        })
        self._record(name or f"read {rel_path}", None, df, time.time() - t, [])
        return df

    def mapping(self, rel_path: str, **kw) -> pl.DataFrame:
        """Read a mapping table (from mappings/). Same as read(), labelled as a mapping."""
        return self.read(rel_path, name=f"mapping {rel_path}", **kw)

    # ---------- transformations ----------
    def step(self, name: str, result: pl.DataFrame | Callable[[], pl.DataFrame],
             input: pl.DataFrame | None = None, checks: dict[str, Check] | None = None,
             note: str = "") -> pl.DataFrame:
        """Record a transformation. `result` may be a DataFrame or a zero-arg callable."""
        t = time.time()
        df = result() if callable(result) else result
        if not isinstance(df, pl.DataFrame):
            raise TypeError(f"step '{name}' must produce a polars DataFrame")
        self._record(name, input.height if input is not None else None, df,
                     time.time() - t, self._run_checks(name, df, checks or {}), note)
        return df

    def sql(self, name: str, query: str, checks: dict[str, Check] | None = None,
            note: str = "", **tables: pl.DataFrame) -> pl.DataFrame:
        """Run DuckDB SQL over the given DataFrames (passed as keyword args) and record it."""
        t = time.time()
        for tname, tdf in tables.items():
            self.con.register(tname, tdf)
        df = self.con.sql(query).pl()
        rows_in = max((d.height for d in tables.values()), default=None)
        self._record(name, rows_in, df, time.time() - t,
                     self._run_checks(name, df, checks or {}), note or _oneline(query))
        return df

    # ---------- outputs ----------
    def save(self, df: pl.DataFrame, name: str, csv: bool = False) -> Path:
        """Save a clean table to outputs/data/<name>.parquet (what metrics & deliverables read)."""
        out = self.dir / "outputs" / "data" / f"{name}.parquet"
        df.write_parquet(out)
        if csv:
            df.write_csv(out.with_suffix(".csv"))
        self.saved.append({"name": name, "path": str(out.relative_to(self.dir)),
                           "rows": df.height, "cols": df.width})
        print(f"  saved  {name}: {df.height:,} rows -> {out.relative_to(self.dir)}")
        return out

    def finish(self) -> None:
        """Write lineage JSON and append a run section to RUN_LOG.md."""
        lineage = {
            "analysis": self.dir.name,
            "run_at": self.started.isoformat(timespec="seconds"),
            "inputs": self.inputs,
            "steps": [s.__dict__ for s in self.steps],
            "outputs": self.saved,
        }
        (self.dir / "outputs" / "data" / "_lineage.json").write_text(json.dumps(lineage, indent=2, default=str), encoding="utf-8")
        lines = [f"\n## Pipeline run {self.started:%Y-%m-%d %H:%M:%S}\n",
                 "| # | Step | Rows in | Rows out | Checks |", "|---|---|---:|---:|---|"]
        for i, s in enumerate(self.steps, 1):
            ck = "; ".join(f"{'✅' if c['passed'] else '❌'} {c['name']}" + (f" ({c['detail']})" if c['detail'] else "")
                           for c in s.checks) or "—"
            rin = f"{s.rows_in:,}" if s.rows_in is not None else "—"
            lines.append(f"| {i} | {s.name} | {rin} | {s.rows_out:,} | {ck} |")
        if self.saved:
            lines.append("\nOutputs: " + ", ".join(f"`{o['name']}` ({o['rows']:,} rows)" for o in self.saved))
        with open(self.dir / "RUN_LOG.md", "a", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print(f"  logged run -> RUN_LOG.md ({len(self.steps)} steps)")

    # ---------- internals ----------
    def _run_checks(self, step: str, df: pl.DataFrame, checks: dict[str, Check]) -> list[dict]:
        out = []
        for cname, fn in checks.items():
            r = fn(df)
            passed, detail = (r if isinstance(r, tuple) else (bool(r), ""))
            out.append({"name": cname, "passed": bool(passed), "detail": detail})
        failed = [c for c in out if not c["passed"]]
        if failed and self.strict:
            self._record(step, None, df, 0, out)
            self.finish()
            msg = "; ".join(f"{c['name']}: {c['detail']}" for c in failed)
            raise CheckFailed(f"Step '{step}' failed checks -> {msg}")
        return out

    def _record(self, name, rows_in, df, secs, checks, note=""):
        rec = StepRecord(name, rows_in, df.height, df.width, round(secs, 3), checks, note)
        self.steps.append(rec)
        delta = "" if rows_in is None else f"  ({rows_in:,} -> {df.height:,})"
        flags = "".join(" ✅" if c["passed"] else " ❌" for c in checks)
        print(f"  step   {name}: {df.height:,} rows{delta}{flags}", file=sys.stderr)


def _utf8_console() -> None:
    """Avoid UnicodeEncodeError on non-UTF-8 consoles (e.g. older Windows terminals)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def _oneline(q: str) -> str:
    return " ".join(q.split())[:300]
