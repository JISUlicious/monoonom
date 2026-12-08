# Batch edit format (`xl.py apply`)

A JSON array of edits, applied in order (`xl.py apply - <<'EOF'` … `EOF` sends it through stdin).
Consecutive edits form one batch (one undo); each `insertRows`/`deleteRows`/`insertCols`/
`deleteCols`/`sort` is its own batch because it moves the coordinates the following edits refer to
(write later edits in post-insert coordinates), and each sheet add/rename/copy/move/delete is its own
batch so the edits after it can use the sheet. `apply` ends with `results:` for every range a `set`
filled with formulas (cell count, errors with their cells, sample values); no errors means the
formulas computed. If an edit fails after earlier batches were applied, the message names the edits
already applied and the one to resend from.

```json
[
  {"op": "set", "range": "Sheet1!A1", "values": [["Month", "Sales"], ["Jan", 120], ["Feb", 135]]},
  {"op": "set", "range": "C2:C3", "values": [["=B2*1.1"]]},
  {"op": "format", "range": "A1:C1", "set": {"b": true, "bg": "#DDEBF7"}, "border": {"kind": "bottom", "style": "medium"}},
  {"op": "chart", "data": "A1:B3", "type": "bar", "title": "Sales", "at": "E2"}
]
```

| op | fields |
|---|---|
| `set` | `range`, `values` (2-D array, 1-D row, or one value to fill the range), `parse` (default true). A cell value may also be `{"f": "=..."}`, `{"text": "..."}`, `{"date": "2026-03-15"}` or `{"v": 1, "nf": "0.0%"}`. Filling one formula over a range shifts relative references. |
| `clear` | `range`, `what`: contents \| formats \| all |
| `format` | `range`, `set` (style keys), `unset` (list), `border` (`"outline"` or `{"kind","style","color"}`) |
| `merge` / `unmerge` | `range`, `center` (default true), `across` (merge each row) |
| `colWidth` | `range` (e.g. `"B:D"`), `width` in characters |
| `rowHeight` | `range` (e.g. `"1:3"`), `height` in points |
| `hide` / `unhide` | `range` of columns (`"B:C"`) or rows (`"3:5"`) |
| `freeze` | `sheet`, `cell` (`null` to unfreeze) |
| `filter` | `range` (`null` to remove), `sheet` |
| `chart` | `data`, `type`, `title`, `at`, `sheet`, `legend`, `width`, `height`, `xTitle`, `yTitle`, `byRows`. `data` may be separate columns `"Sales!F1:F601,Sales!E1:E601"`: the first gives the categories (scatter: X), each other one a series named by its header. `"pivot": NAME` (or `true` for the pivot made just before in the same apply) makes a pivot chart. |
| `pivot` | `source` (a cell or range of the data with its header), `rows`, `cols`, `values` (`"Revenue:sum"`, several comma-separated; fn sum/count/average/max/min/product), `filters`, `at` (`'Pivot!A3'`; a missing sheet is created), `name`, `lang` (`"ko"`: Korean labels). Same as `xl.py pivot add`. |
| `deleteChart` | `sheet`, `id` or `index` |
| `insertRows` / `deleteRows` | `sheet`, `at` (`"5"` or `"5:7"`), `count` |
| `insertCols` / `deleteCols` | `sheet`, `at` (`"C"` or `"C:D"`), `count` |
| `sort` | `range`, `by` (`["C:desc", "A"]` or `[{"col": "C", "asc": false}]`), `header` (true/false; detected if omitted) |
| `addSheet` | `name`, `at` |
| `renameSheet` | `sheet`, `name` |
| `deleteSheet` | `sheet` |
| `name` | `name`, `ref` (omit `ref` to delete a defined name) |
| `filterColumn` | `sheet`, `column`, `values` (displayed texts), `blank`, `custom` (`[{"op": ">", "val": "150"}]`; ops `= <> > >= < <=`, `contains`, `notContains`, `beginsWith`, `endsWith`), `and` |
| `filterClear` / `filterReapply` | `sheet` |
| `chartUpdate` | `sheet`, `id`, `set` (`type`, `data`, `title`, `legend`, `xTitle`, `yTitle`, `at`, `width`, `height`, `grouping`, `barDir`) |
| `moveSheet` / `duplicateSheet` | `sheet`, `to` (0-based index or sheet name) / `name` |
| `hideSheet` / `unhideSheet` / `tabColor` / `gridlines` | `sheet`, `color` / `show` |
| `fillSeries` | `source`, `target` |
| `copy` / `move` | `from`, `to`, `what` (all, values, formats, formulas), `transpose` |
| `insertCells` / `deleteCells` | `range`, `shift` (right/down, left/up) |
| `removeDuplicates` | `range`, `columns` (letters), `header` |
| `replace` | `find`, `with`, `in` (values/formulas), `matchCase`, `whole`, `all` |
| `comment` / `link` | `cell`, `text` / `url`, `text` |
| `autofit` | `range` (`"A:F"` or `"1:20"`) |
| `copyFormat` / `decimals` | `from`, `to` / `range`, `delta` |

Style keys: `b`, `i`, `u` (true or "double"), `st`, `fs`, `ff`, `fc`, `bg`, `ha`, `va`, `wrap`, `ind`,
`rot`, `nf`, and borders `bt`/`bb`/`bl`/`br` as `{"s": "thin", "c": "#000000"}`. A key set to `null`
or `false` removes it. Long names are accepted too: `bold`, `italic`, `underline`, `fontSize`,
`font`, `color`/`fontColor`, `fill`/`background`, `numberFormat`, `align`, `valign`, `wrapText`.

Ranges may include a sheet (`'My Sheet'!A1:B2`); without one, the workbook's active sheet is used
unless the edit has `"sheet"`.
