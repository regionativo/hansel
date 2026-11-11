# hansel

**Replayable, traceable data analysis, from raw files to the numbers in your Excel files and PowerPoint decks.**

> Hansel left a trail so he could always find his way back. hansel leaves one from every number on your slide back to the raw file it came from.

Asking an LLM (or yourself, in a spreadsheet) to "consolidate these files" gets you an answer but not the steps. Next month, when the data changes, you start over. `hansel` turns every analysis into a recipe you can rerun. Think of a KNIME/Alteryx workflow written as plain Python + SQL, which you (or Claude Code) can build quickly.

- **Every step is logged.** Each transformation is a named step with row counts in and out, plus checks (unique keys, everything mapped, control totals).
- **Numbers are defined once.** A metric like "ACV of the top 10 deals in 2026" lives in one YAML file as SQL.
- **Existing decks get updated in place.** Bind a metric to a text box, table, chart or Excel cell. `hansel refresh` updates only those elements, leaves the rest of the deck alone, and **skips values someone edited by hand**.
- **You can inspect it visually.** Pipelines are [marimo](https://marimo.io) notebooks: click through each step's table in the browser, or run them headless.

```
inputs/ + mappings/ + overrides/ ──► pipeline.py ──► outputs/data/*.parquet ──► metrics.yaml
   (raw, never edited)            (logged steps        (clean tables)          (named numbers)
                                   + checks)                                        │
                                                         ┌──────────────────────────┴───────────┐
                                                   deliverables.py                       bindings.yaml
                                                 (NEW Excel w/ Lineage)          (metric → slide shape / cell)
                                                                                        │
                                                                                  hansel refresh
                                                                      (patch EXISTING decks & workbooks)
```

## Install

Requires [uv](https://docs.astral.sh/uv/getting-started/installation/) (it installs Python 3.12+ for you if needed). Works on macOS, Linux and Windows.

```bash
git clone https://github.com/regionativo/hansel.git
cd hansel
uv tool install --editable . --with-executables-from marimo   # puts `hansel` and `marimo` on your PATH
hansel --help
```

Editable install means `git pull` updates are live immediately. To uninstall: `uv tool uninstall hansel`.

## 5-minute tour

```bash
hansel example qbr            # synthetic sales data + a 4-slide deck
hansel run qbr                # pipeline: logged steps + checks -> outputs/data, plus an Excel file with a Lineage sheet
hansel metrics qbr            # the named numbers, computed
marimo edit "$(hansel where)"/*_example-qbr/pipeline.py   # click through each step in the browser
```

Now the part that saves the most time: **bind numbers to an existing deck once, then refresh forever.**

```bash
D="$(hansel where)/$(hansel list | grep example-qbr)"
hansel inspect "$D/decks/QBR_2026.pptx" --slide 3       # find the shape ids and current text

# give shapes stable names (they survive slide reordering)
hansel name-shape "$D/decks/QBR_2026.pptx" 3 2 hansel:acv_top10_2026
hansel name-shape "$D/decks/QBR_2026.pptx" 3 3 hansel:acv_by_region

# bind metrics to them
hansel bind qbr --file decks/QBR_2026.pptx --metric acv_top10_deals_2026 \
    --shape hansel:acv_top10_2026 --current '$42.3M' \
    --request "Update the ACV for the top 10 deals in 2026 on slide 3"
hansel bind qbr --file decks/QBR_2026.pptx --metric acv_2026_by_region \
    --shape hansel:acv_by_region --mode table

hansel refresh qbr --dry-run   # preview old -> new
hansel refresh qbr             # apply; the previous deck is archived to outputs/archive/
```

Next month: drop new files in `inputs/`, then `hansel run qbr && hansel refresh qbr`. Nothing needs re-explaining.

## Commands

| Command | What it does |
|---|---|
| `hansel where` | Show the workspace folder where analyses live |
| `hansel new <slug>` | Scaffold `<workspace>/<date>_<slug>/` |
| `hansel example [qbr]` | Create a runnable example analysis |
| `hansel list` | List analyses (any command accepts a unique substring of the name) |
| `hansel run <analysis> [--only pipeline\|deliverables]` | Run the pipeline, then the deliverables |
| `hansel metrics <analysis> [names…]` | Compute metrics; touches no files |
| `hansel inspect <file.pptx\|xlsx> [--slide N] [--sheet S]` | List shapes or cells, to find binding targets |
| `hansel name-shape <pptx> <slide> <shape-id> <name>` | Give a shape a stable name |
| `hansel bind <analysis> --file … --metric … (--shape … \| --cell …)` | Link a metric to a target |
| `hansel refresh <analysis> [names…] [--dry-run] [--file F] [--force]` | Update bound targets |
| `hansel install-skill` | Install the Claude Code skill (see below) |

### Binding modes (PowerPoint)
| Mode | Use for | Example |
|---|---|---|
| `number_in_text` (default) | A number inside a sentence. Only that number changes; wording and formatting stay. | "Top 10 deals represent **$42.3M** in ACV" |
| `text` | The whole text box, optionally with `--template "ACV: {value}"` | A KPI tile |
| `table` | A metric that returns rows, written into an existing table (`--start-row`, `--start-col`) | Region breakdown |
| `chart` | First column = categories, other columns = series | Quarterly bar chart |

Excel: `--cell 'Sheet!B4'` writes the raw value, and the cell keeps its number format.

## An analysis folder

```
<workspace>/2026-11-11_competitor-pricing/
  inputs/          raw files, never modified
  mappings/        lookup tables (edit them in Excel)
  overrides/       manual corrections, each with a reason column
  pipeline.py      marimo notebook: wb.read / wb.sql / wb.step / wb.save
  metrics.yaml     named numbers (DuckDB SQL over outputs/data/<table>)
  bindings.yaml    metric -> shape/cell links (managed by `hansel bind`)
  deliverables.py  builds NEW Excel files / decks from outputs/data
  decks/ excel/    working copies of existing files that get refreshed
  outputs/         data/ (parquet + _lineage.json), excel/, archive/
  README.md        purpose + requests log
  RUN_LOG.md       auto-appended: steps, row counts, checks, refresh old -> new
```

A pipeline step looks like this:

```python
deals = wb.sql(
    "map region codes to names",
    "select d.*, r.region_name from deals_raw d left join regions r using (region)",
    deals_raw=deals_raw, regions=regions,
    checks={"every region mapped": c.all_mapped("region_name"),
            "deal_id unique": c.unique("deal_id")},
)
```

Built-in checks: `unique`, `not_null`, `all_mapped`, `rows_between`, `same_total`. A failing check stops the run (and is written to the log) unless you create the workbench with `Workbench(..., strict=False)`.

## Where your analyses live, and keeping data private

`hansel where` prints the workspace:
1. `$HANSEL_HOME`, if set
2. `<clone>/analyses/` when installed from a clone (this folder is **git-ignored**, so client data never ends up in this repo)
3. `~/hansel-analyses` otherwise

To version your own analyses, point `HANSEL_HOME` at a **separate private repo** and commit the recipes (`pipeline.py`, `*.yaml`, `mappings/`, `README.md`), ignoring `inputs/`, `outputs/`, `decks/`, `excel/` as needed.

## Use with Claude Code

```bash
hansel install-skill      # -> ~/.claude/skills/analysis/SKILL.md
```

Then just ask in plain language: *"Consolidate these three price files and map SKUs to categories"*, *"Update the ACV for the top 10 deals on slide 15"*, or *"Refresh the QBR deck with the new export"*. The skill makes Claude do the work as hansel pipelines, metrics and bindings, so every answer can be replayed. Claude also confirms metric definitions before writing to your files and reports old → new values plus anything it skipped.

## Safety rules
- `inputs/` are never modified.
- Before a refresh writes a file, the previous version is copied to `outputs/archive/`.
- If a bound value no longer matches what was last written (someone edited it by hand), it is **skipped and flagged** (exit code 2). Use `--force` only on purpose.
- Excel workbooks containing charts, images or pivots are **refused** for in-place updates, because the underlying library (openpyxl) would drop them. Bind to a plain data sheet that your charts read from instead.

## Limitations (v0.1)
- Building brand-new decks from scratch is up to your `deliverables.py` (python-pptx). `hansel` focuses on refreshing existing ones.
- Hand-edit protection on tables and charts compares the whole element, not individual cells.
- Shapes inside grouped shapes are supported; SmartArt and embedded Excel objects are not.

## Development

```bash
uv sync
uv run pytest           # unit tests + the full example → bind → refresh → hand-edit story
```
CI runs the same on macOS, Linux and Windows.

## License
MIT
