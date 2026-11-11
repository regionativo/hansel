---
name: analysis
description: Traceable, replayable data work with hansel (the `hansel` CLI). Use whenever the user asks to consolidate, clean, map, join, reconcile or summarize data files; produce Excel/PowerPoint outputs from data; or update/refresh numbers, tables or charts inside an existing deck or workbook ("update the ACV on slide 15", "refresh the QBR deck", "same as last time with the new data"). Also /analysis.
---

# Analysis workbench

Every data task should be to be **replayable and traceable**, like a KNIME/Alteryx flow, not ad-hoc answers. Never transform data "in your head" or with throwaway scripts. Every step lives in the analysis folder and goes through the `hansel` tool.

`hansel` and `marimo` must be on PATH (see the hansel README: `uv tool install --editable <clone> --with-executables-from marimo`). If `hansel` is missing, tell the user and stop: don't fall back to ad-hoc analysis.

Analyses live in the workspace printed by `hansel where` (override with `$HANSEL_HOME`). Analysis names accept any unique substring, e.g. `hansel run qbr`.

## Folder per analysis — `<workspace>/<date>_<slug>/`
| Path | Rule |
|---|---|
| `inputs/` | raw files, copied in, **never modified** |
| `mappings/` | lookup tables (CSV/XLSX) the user may edit in Excel |
| `overrides/` | manual corrections, always with a `reason` column |
| `pipeline.py` | marimo notebook; every transform via `wb.read/mapping/step/sql`, ends with `wb.save(...)` + `wb.finish()` |
| `metrics.yaml` | named numbers/tables, defined once (DuckDB SQL over `outputs/data/<name>`) |
| `bindings.yaml` | metric → shape (pptx) or cell (xlsx) in existing files |
| `deliverables.py` | builds NEW Excel files (Lineage sheet included) / decks |
| `decks/`, `excel/` | working copies of existing user files that get refreshed |
| `README.md` | purpose + **Requests log** (every ask → what it became) |
| `RUN_LOG.md` | auto-appended: step row counts, checks, refresh old→new |

## Decide which path
1. **Existing analysis?** `hansel list`; match by topic. "Same as last time / refresh / new data" → reuse it. Never create a duplicate.
2. **New task** → `hansel new <slug>`, copy the user's files into `inputs/` (originals stay where they are).

## Building / changing the pipeline
- Read inputs with `wb.read()`; mapping tables with `wb.mapping()`.
- Prefer `wb.sql("<plain-English step name>", "<sql>", table=df, checks={...})`. Step names should read like a workflow node label (KNIME/Alteryx style).
- Add checks where errors hide: `c.unique`, `c.not_null`, `c.all_mapped` after every mapping join, `c.same_total` against a control total, `c.rows_between`.
- Unmapped items: don't guess silently. Export them to `mappings/todo_<name>.csv` and ask the user to fill them in, or propose mappings and get them confirmed. Then write them into `mappings/`.
- Run: `hansel run <analysis>` (or `--only pipeline`). If a check fails, report it. Don't loosen the check without the user agreeing.
- The user can inspect visually: `cd <analysis> && marimo edit pipeline.py`.

## "Update X on slide N" (first time)
1. Copy the deck into `decks/` if it isn't there already. Refreshes edit that working copy. Previous versions are archived automatically.
2. `hansel inspect <analysis>/decks/<deck>.pptx --slide N` to find the shape id and current text.
3. Define the metric in `metrics.yaml` (description + SQL + format/scale). Check it with `hansel metrics <analysis> <metric>`.
4. `hansel name-shape <analysis>/decks/<deck>.pptx N <id> hansel:<short_name>`. Names survive slide reordering.
5. `hansel bind <analysis> --file decks/<deck>.pptx --metric <m> --shape hansel:<name> --mode number_in_text --current '<exact text shown now>' --request "<user's words>"`
   - modes: `number_in_text` (one number inside a sentence), `text` (whole box; `--template "… {value} …"`), `table` (metric returns rows; `--start-row`), `chart` (first column = categories, others = series)
   - Excel: `--file excel/<workbook>.xlsx --cell 'Sheet!B4'` (writes raw value; cell keeps its number format)
6. Show the user the metric definition + binding and confirm the logic before refreshing, especially filters and definitions (e.g. "top 10 by what? including renewals?").
7. `hansel refresh <analysis>` → log the request in the README's Requests log.

## "Refresh / same as before with new data"
1. Put the new source files into `inputs/` (keep old ones by renaming them with a date, or replace them if the user says so) → `hansel run <analysis> --only pipeline`.
2. `hansel refresh <analysis> --dry-run` first, then show the old → new table.
3. `hansel refresh <analysis>` (optionally specific metric or shape names, `--file`).
4. **SKIPPED** = the target was edited by hand since the last refresh. Never use `--force` without asking. Show what's there now and let the user decide.
5. Excel workbooks with charts/pivots/images are refused, because openpyxl would drop them. Suggest binding to a plain data sheet that the charts read from.

## Changing a definition
"Top 10 should exclude renewals" → edit the metric in `metrics.yaml` once. Every binding using it follows on the next refresh. Note it in the Requests log.

## Always report back
- What changed (old → new), what was skipped/flagged, and which checks passed
- Paths to the updated files (absolute)
- Any assumption you made that the user should confirm
