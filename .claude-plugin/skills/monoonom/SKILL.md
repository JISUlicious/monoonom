---
name: monoonom
description: >
  Opens, inspects, edits, formats, charts, filters and saves Excel workbooks (.xlsx, .xlsm, .xls;
  .csv and .tsv open as one sheet) in the workspace through a local monoonom server, while the
  user watches and edits the same workbook live in the agent's preview pane at a localhost URL.
  Use when the user asks to read or change spreadsheet data, build formulas or charts, or wants
  to see or edit an Excel file together with the agent. Do not use for batch CSV processing,
  Google Sheets, or one-off conversions where no live view is wanted; a plain spreadsheet
  library is simpler there.
license: MIT
compatibility: >
  Claude Code on the user's machine with Python 3.9+; binds a port on 127.0.0.1. Optional
  Node.js 18+ computes formulas when no preview is open.
metadata:
  version: "0.4"
allowed-tools: Bash(python3 ${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/scripts/xl.py *) Bash(python ${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/scripts/xl.py *)
---

# MoNooNoM (Claude Code)

Server and open workbooks right now (the preview URL with its token comes from `xl.py url`):
!`python3 ${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/scripts/xl.py status --brief --overview || true`

A local web spreadsheet shared by the agent and the user. The bundled Python server owns every
open workbook: the agent edits it with `scripts/xl.py`, the user edits it in the preview pane, and
both see each other's changes immediately. All file reads and writes go through Python.

Run commands as `python3 ${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/scripts/xl.py <command>` (written `xl.py` below), **from the
user's workspace (project folder) as the current directory — never `cd` into the skill folder** (the
workspace holds the server state `.monoonom/` and is where relative paths resolve; or pass
`--root <workspace>`).

## Work in few calls

Every tool call is a model turn, so plan the whole request and send it at once:

1. **One look**: the overview above is what `xl.py describe` prints for each open workbook; if it
   lists the workbook, plan from it and skip `describe`. It shows every sheet's used range, header, column types, data rows,
   the values of short text columns (the keys for summaries) and two sample rows. Plan from it;
   `read` only cells it does not show.
2. **One `apply`** with every change, sent through stdin in a single shell call:
   `xl.py apply - <<'EOF'` … `EOF` (ops below). It runs in order; added sheets exist for later ops.
3. **Trust its report**: `apply` ends with `results:` — each formula range's cell count, errors
   (with the cells) and sample values. No errors: you are done, do not read back to check. Errors:
   fix them with one more `apply`.
4. **Answer briefly**: what was added where. Put several independent commands in one shell call
   (`a && b`) rather than one call each.

```json
[
  {"op": "addSheet", "name": "Summary"},
  {"op": "set", "range": "Summary!A1", "values": [["Region", "Revenue"], ["East"], ["West"]]},
  {"op": "set", "range": "Summary!B2:B3", "values": "=SUMIFS(Sales!$G:$G,Sales!$B:$B,A2)"},
  {"op": "format", "range": "Summary!B2:B3", "set": {"nf": "#,##0"}},
  {"op": "chart", "data": "Summary!A1:B3", "type": "bar", "title": "Revenue", "at": "Summary!D2"},
  {"op": "pivot", "source": "Sales!A1", "rows": "Region", "cols": "Product", "values": "Revenue:sum", "at": "Pivot!A3"},
  {"op": "chart", "pivot": true, "type": "bar", "at": "Pivot!J3"},
  {"op": "removeDuplicates", "range": "Customers!A1:D41", "columns": "B"},
  {"op": "freeze", "sheet": "Customers", "cell": "A2"},
  {"op": "filter", "range": "Customers!A1:D41"}
]
```

- `set` with one formula over a range fills it, shifting relative references per cell. `values` may
  also be a 2-D array (a block from its first cell) or one value.
- `pivot` makes a real pivot table (a missing sheet is created; `rows`/`values` take several fields,
  comma-separated; `"lang": "ko"` for Korean labels). `{"op": "chart", "pivot": true}`
  charts the pivot made just before (one row field). Prefer a pivot when the user asks for one; for a
  summary they will edit, use formulas.
- Charts: `type` bar, barH, barStacked, line, area, pie, doughnut, scatter (first column X), radar;
  options `title`, `xTitle`, `yTitle`, `legend`, `width`, `height`.
- `removeDuplicates` deletes whole rows of its range: add helper columns first and include them.
- More ops (sort, clear, merge, colWidth, autofit, insertRows, copy, replace, comment, name,
  chartUpdate, filterColumn, …): `${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/references/edits.md`. Single commands such as `xl.py write`,
  `fill`, `format`, `chart add` also exist (`${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/references/cli.md`).

## Analysis: in the workbook, with formulas

Calculate, summarize, look up, clean and reshape **with Excel formulas in the workbook**, so results
stay live, show in the preview and work in Excel. Do not compute in Python and paste values.

- Summaries: a column of keys (from `describe`'s values) with `SUMIFS`/`COUNTIFS`/`AVERAGEIFS`/
  `MAXIFS` next to it, or `SUMPRODUCT((YEAR(A2:A99)=2025)*(MONTH(A2:A99)=E2)*G2:G99)` for conditions
  on dates. Statistics: `AVERAGE`, `MEDIAN`, `STDEV.S`, `PERCENTILE.INC`, `CORREL`, `SLOPE`,
  `INTERCEPT`, `RSQ`. Per group, in forms Excel computes without array entry:
  `AGGREGATE(17,6,G2:G99/(B2:B99="East"),2)` (median; `16,6,…,0.9` = 90th percentile) and
  `SQRT(SUMPRODUCT((B2:B99="East")*(G2:G99-AVERAGEIFS(…))^2)/(COUNTIFS(…)-1))` (sample st. dev.).
- Lookups and top-N: `XLOOKUP` or `INDEX`/`MATCH`, `LARGE`/`SMALL`, `RANK.EQ`.
- No dynamic-array functions (`UNIQUE`, `SORT`, `SORTBY`, `FILTER`, `SEQUENCE`): they do not spill
  here (only the top-left value shows). Write unique keys as values instead.
- Cleaning: `TRIM`, `CLEAN`, `PROPER`/`UPPER`, `SUBSTITUTE`, `TEXTBEFORE`/`TEXTAFTER`, `VALUE`,
  `IFERROR`, in helper columns rather than over the source data.
- Constants the user may change (rates, thresholds) go in labelled input cells, referenced as `$B$1`.
- `describe` reports functions this engine cannot calculate; a new formula using one shows `#NAME?`.
- Python only when formulas cannot express it or the user asks for static values; then say so.

## Starting, opening, saving

1. **Start**: in Claude Code desktop run `xl.py launch-config`, then start the "monoonom" preview
   (the app owns the server and stops it with the session). In a terminal session run `xl.py serve`
   and give the user the URL it prints (see Preview
   URL below) to open in the preview pane. Exit code 6 means a Python package is missing: ask the
   user before running the printed `pip install -r scripts/requirements.txt`, then retry.
2. **Open**: `xl.py open report.xlsx` shows it in every preview window (again: brings it to the
   front). `xl.py ls` lists workbooks.
3. **Save only when the user asks**: `xl.py save` or `save --as new.xlsx` (the old file goes to
   `.monoonom/backups/`). `.xls` saves as `NAME.xlsx`; a `.csv`/`.tsv` file saves as `NAME.xlsx`
   unless saved `--as x.csv`, which writes the active sheet's values only.

Leave the server running when done (it stops after an hour without clients); `xl.py stop` only on
request.

**Preview URL**: give the user exactly the URL `xl.py serve` or `xl.py url` prints, including the
`#t=…` token. Never write `http://localhost:PORT/` yourself: without the token no workbook opens.

## The user edits the same workbook

- "This part" / "what I selected": `xl.py selection`. What the user changed: `xl.py changes --since
  VERSION --actor user`.
- Edit output may start with `note: since your last command the user changed …`, or `warning:` when
  your edit replaced cells the user had just changed: tell the user and offer `xl.py undo BATCH`.
- The user can undo your changes from the preview (View > Change History); it shows in that note as
  their `undo: …`. Do not redo it unasked. Every edit prints its batch id for `xl.py undo`.

## Good to know

- Values are read like typing into Excel: `=` formula, `2026-03-15` date, `15%`, `1,234`; `'007`
  stays text. `read` shows dates as `YYYY-MM-DD`; `--what text|formulas|all` for displayed text,
  formulas or styles; `read` stops at 200 rows (`--max N`).
- Tables need not start at A1: give sort/filter/chart/dedupe one cell or whole columns and they use
  the table there.
- Pivot output cells are read-only: change the source, then `xl.py pivot refresh [NAME]`.
- Chart ids change when the file is reopened: `xl.py chart ls` before `chart set`/`rm`.
- Formula results come from the open preview, else from Node.js; without both `read` marks them
  stale (ask the user to open the preview). Functions only Excel computes keep the file's last result.
- Several open workbooks: add `--doc NAME_OR_ID`. `--json` gives machine-readable output.
- Exit codes: 0 ok, 2 usage, 3 server not running, 4 conflict (file changed on disk, name exists,
  unsaved changes), 5 file/DRM/sheet not found, 6 Python package missing — `${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/references/troubleshooting.md`.
  All commands and options: `${CLAUDE_PLUGIN_ROOT}/.agents/skills/monoonom/references/cli.md`.
