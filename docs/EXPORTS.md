# Report without Excel: HTML, CSV and compatibility (0.8.0, phase 7)

## What is created
Next to `result_….xlsx` (the main, "rich" format), unless switched off:

| File | Content |
|---|---|
| `result_….html` | one self-contained file: tabs Overview, Summary, Payments list, Purchase forecast, Prices, What changed, Problems, For accounting, Processing conditions; search, per-column filter, sorting (plain JavaScript); no network, no external files. Chinese report: the bundled Noto Sans SC subset (OFL 1.1) is embedded (~3 MB); uk / en use system fonts. |
| `result_…_csv/…_summary.csv` | Summary (one header row: `block / column`) |
| `result_…_csv/…_payments.csv` | Payments list |
| `result_…_csv/…_purchase_forecast.csv` | Purchase forecast |

CSV: UTF-8 with BOM, separator `;` (`exports.csv_delimiter`), dates ISO 8601, numbers with a dot and without thousands separators.

Settings (`settings.json`): `"exports": {"html": true, "csv": true, "csv_delimiter": ";"}`. CLI: `--export html,csv|none`,
`--export-from result.xlsx` (copies from an existing workbook), `--check-office result.xlsx` (LibreOffice check).

## Single source of values
HTML and CSV are read from the written `result.xlsx`. Formulas of the Summary (`SUBTOTAL(9/109, range)`, `N()`, `SUM`, sums of
cell references) are evaluated by `foilcast/engine/exports.py` the way Excel does it (nested `SUBTOTAL` are skipped, hidden rows
are included). A formula the evaluator does not know is left empty in the copies and reported (`unevaluated`, CLI line `! …`).
The interactive "Payment plan" (mode / days chosen in cells, `TODAY()`) and charts exist only in the workbook.

Automated test `tests/phase7_test.py` (synthetic data, uk / en / zh-CN): CSV and HTML values = workbook values; the evaluator =
LibreOffice recalculation (with expanded groups); HTML has no external resources.

## LibreOffice / WPS
| Feature | LibreOffice 25.2 (Linux, automated) | WPS |
|---|---|---|
| Formulas recalculated, no errors | PASS | not checked (manual) |
| Conditional formatting, grouping, charts, validation, freeze panes kept after re-save | PASS (presence) | not checked |
| `SUBTOTAL` over **collapsed batch rows** inside the AutoFilter range | **differs**: LibreOffice treats them as filtered and does not add them — the total of a code with batches shows 0 / less until the group is expanded | not checked |
| Dynamic print area of the Payment plan (`OFFSET` in `Print_Area`) | may be ignored | not checked |
| Colours of conditional formatting, look of charts | not checked visually | not checked |
| `_xlfn.*` functions | none are written by FoilCast; the check reports them if present | — |

These limitations are written to the "Processing conditions" sheet of every report (row "Opening without Excel").

Not promised and not tested: VBA, external links, Power Query, pivot caches — FoilCast does not create them, and keeping them in
files opened/re-saved by other programs is not checked.

## Opening a row
`foilcast/opener.py`: `Opener.open_at(path, sheet, row)`. Windows with PowerShell — Excel via COM (book, sheet and row are selected;
if PowerShell returns an error, e.g. no Excel, the fallback below is used). Other systems / fallback — the file opens in the default
program and the address `Sheet!A12` is copied to the clipboard.
