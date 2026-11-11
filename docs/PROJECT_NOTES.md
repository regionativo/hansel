# Project notes

Status, decisions and next steps, kept so work can resume in a new session.
_Last updated: 2026-11-11_

## Why this exists
Data consolidation done ad hoc by an LLM (or by hand) isn't replicable: you get an answer but not the steps. hansel makes every analysis a recipe you can rerun, in the spirit of KNIME/Alteryx. It goes from raw files to the numbers in Excel files and PowerPoint decks, which is where most results end up.

## Status (v0.1.0)
- Repo: `~/code/hansel` → https://github.com/regionativo/hansel (**private**), branch `main`, CI green on macOS/Linux/Windows
- Installed locally: `uv tool install --editable ~/code/hansel --with-executables-from marimo` (puts `hansel` + `marimo` on PATH)
- Claude Code skill: `src/hansel/skill/SKILL.md` → installed at `~/.claude/skills/analysis/SKILL.md` (`hansel install-skill --force` after editing)
- Workspace: `~/code/hansel/analyses/` (git-ignored). Contains `2026-11-11_demo-qbr-refresh` (synthetic data, uses old `pfx:` shape names; fine to delete)
- Tests: `uv run pytest` (5 tests, incl. the full example → bind → refresh → data change + hand-edit story)

## Architecture
```
inputs/ + mappings/ + overrides/ → pipeline.py (marimo; wb.read/sql/step/save, checks)
  → outputs/data/*.parquet (+ _lineage.json) → metrics.yaml (DuckDB SQL, named numbers)
     → deliverables.py (NEW Excel files with Lineage sheet)
     → bindings.yaml → `hansel refresh` (patch EXISTING pptx shapes / xlsx cells)
```
| Module | Role |
|---|---|
| `pipeline.py` | `Workbench`: logged steps, checks, save, RUN_LOG.md + `_lineage.json` |
| `checks.py` | unique, not_null, all_mapped, rows_between, same_total |
| `metrics.py` | load metrics.yaml, DuckDB views over outputs/data, formatting (`format`, `scale`, per-column `columns`) |
| `office.py` | pptx shape lookup by name, text replace across runs, table/chart writes, inspect; Excel deliverable writer |
| `refresh.py` | applies bindings; hand-edit guard via `last_written`; archive before save; atomic YAML save |
| `cli.py` | `where/new/example/list/run/metrics/inspect/name-shape/bind/refresh/install-skill` |
| `examples/` | `qbr` example (seeded synthetic data + deck) |

## Key decisions (and why)
- **Code-first, not a GUI app.** The value is in the recipe being code. marimo provides the visual inspection.
- **marimo over Jupyter.** No hidden state, plain `.py` files (git-friendly, runs headless).
- **DuckDB SQL for steps and metrics.** Familiar to Excel/KNIME users; Polars where SQL is awkward.
- **Metric (meaning) separate from binding (location).** A definition is changed once and every place using it follows.
- **Bind to shape *names*, not slide numbers.** Names survive slide reordering.
- **Refresh edits only bound elements, archives first, and skips hand-edited values** (exit code 2). `--force` only on purpose.
- **Refuse Excel files with charts/pivots/images.** openpyxl would drop them on save. The workaround is to bind to a plain data sheet.
- **Client data never goes in the repo.** `analyses/` is git-ignored; `HANSEL_HOME` points elsewhere (e.g. a separate private repo).
- **Private repo.** Built on a work machine, so check Pricefx IP policy before making it public.
- **Name:** "hansel" (Hansel & Gretel trail). Renamed from data-workbench/`wb` on 2026-11-11. Inside pipelines the Workbench variable is still called `wb`, on purpose.

## Gotchas found
- DuckDB 2.0: use `con.sql(q).pl()`; `execute(...).pl()` and relation `.fetchone()` no longer exist.
- python-pptx chart series names are lxml string subclasses → cast with `str()` before YAML dump.
- A failed YAML dump used to truncate bindings.yaml → now serialize first, then atomic replace.
- Windows: all file I/O is explicit UTF-8; console reconfigured so ✅/❌ can't crash.
- Moving the repo folder breaks `.venv` (absolute paths): `rm -rf .venv && uv sync`, then reinstall the tool.
- zsh doesn't word-split `$VAR` holding a command, so don't use `WB="uv run …"` style aliases.

## Next steps (ideas, in rough priority)
1. **Pilot on a real case**: a deck the user updates regularly + its source data. Expect gaps around grouped shapes, chart formatting and messy Excel inputs.
2. Per-cell hand-edit protection for tables (today the whole table is compared).
3. Deck generation from scratch in `deliverables.py`, reusing the Pricefx PPT template / pfx-ppt skill.
4. `hansel status <analysis>`: are inputs newer than the last run? Are bindings stale?
5. Overrides helper: `wb.apply_overrides("overrides/x.csv")`, logged with reasons.
6. Unmapped-items export helper (`mappings/todo_*.csv`) as a built-in check action.
7. Optional private "analyses" repo template for versioning recipes.
