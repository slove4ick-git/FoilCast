# Importing data (phase 3)

FoilCast reads its four inputs — **stock**, **consumption (write-offs)**, **item reference** and, optionally,
**supplier orders** — from Excel, CSV/TSV, JSON, ODS or text pasted from the clipboard. Nothing is "fixed"
silently: everything the program had to decide on its own is listed on the *Problems* sheet.

| Input | Extensions | Notes |
|---|---|---|
| Excel | `.xlsx` `.xlsm` `.xls` | Cached values; formulas are not calculated (a formula without a cached value is reported, not read as 0). |
| CSV / TSV / text | `.csv` `.tsv` `.tab` `.txt` | Encoding and delimiter are detected (see below). One table per file. |
| JSON | `.json` | A list of records, `{"rows": [...]}`, or a **bundle** with several tables (see below). |
| ODS | `.ods` | OpenDocument spreadsheet, cached values; no extra dependency. |
| HTML table | `.html` `.htm` — and the **fake `.xls`** many ERP/CRM systems export | `<table>` with `colspan`/`rowspan`; `<meta charset>` is honoured; the largest table is taken unless a sheet (`table 2`, or the `<caption>`) is given. |
| Excel XML 2003 | `.xml` — and `.xls` with `<Workbook>` | SpreadsheetML: typed cells, `ss:Index`, merged cells. |
| Clipboard | `importers.paste_to_file(text, folder)` / `readers.load_pasted(text)` | Tab-separated text copied from Excel/Sheets; `paste_to_file` writes a `.tsv` the engine reads like any file. The GUI paste button comes in phase 4. |

**The format is detected by content, not by extension** (`foilcast/importers/sniff.py`). An `.xlsx` renamed to `.csv`,
or HTML / CSV / XML saved as `.xls`, is read correctly and reported (`ImportFormatMismatch`). Binary data, an empty file,
a ZIP that is not XLSX/ODS, or foreign XML give a clear error instead of garbage rows.

The folder scan in `input/` and drag-and-drop accept `.xlsx .xlsm .xls .csv .tsv .json .ods`
(not `.txt`, `.html`, `.xml`: random files live there); any extension above can be chosen explicitly.

### Look at a file before importing it

    python -m foilcast.cli --inspect FILE [--sheet NAME] [--encoding gb18030]

prints the detected format, sheets/tables, encoding, delimiter, the first rows and the likely header row (the same
`importers.describe(path)` the import wizard of phase 4 will use). It changes nothing.

## Two kinds of input profile

* **`example_ua_two_row`** (default): headers of the original accounting system (two-row headers like
  `Остаток на*|Кол-во`, header rows 1/5/4/2).
* **`foilcast_native`**: neutral format. The header is the **field name** (`item_code`, `qty`, `request_date` …),
  one header row, sheet/key names are the entity ids `items`, `stock`, `consumption`, `orders`.
  All fields, types and notes: [`SCHEMA.md`](SCHEMA.md). Select it with `input_profile` in `settings.json` or
  `--input-profile foilcast_native`. For your own system copy `foilcast/profiles/example_ua_two_row.json` to
  `<program folder>/profiles/<id>.json` ([`PROFILES.md`](PROFILES.md)).

Minimal native CSV files:

    # stock.csv                                  # consumption.csv                 # items.csv
    item_code,qty,unit,as_of                     item_code,date,qty                item_code,name,group_path
    00123,2,t,2026-11-10                         00123,2026-10-07,500              00123,Foil 9 um,Raw/Paper/Foil

`as_of` is the balance date (in the legacy format it is part of the header `Остаток на 10.11.2026`). Without it the
report date is the system date and a warning says so. A JSON bundle:

    { "as_of": "2026-11-10",
      "stock":       [ {"item_code": "00123", "qty": 2, "unit": "t"} ],
      "consumption": [ {"item_code": "00123", "date": "2026-10-07", "qty": 500} ],
      "items":       [ {"item_code": "00123", "name": "Foil 9 um", "group_path": "Raw/Paper/Foil"} ] }

Pass the **same bundle file for every role** (the table is chosen by the profile's `sheet`), or one JSON file per role.

## Text files: encoding and delimiter

* **Encoding** (`import.encoding`, `--encoding`; default `auto`): BOM (UTF-8/16/32) → strict UTF-8 → GB18030
  (GBK/GB2312) → Windows-1251 → Windows-1252. A guess is always reported (`ImportEncoding`); if names look wrong, set the
  encoding explicitly, e.g. `--encoding gb18030`.
* **Delimiter** (`import.delimiter`, `--delimiter`; default `auto`): comma, semicolon, tab, `|`. Preamble lines with a
  single field (report titles) do not confuse detection. An Excel `sep=;` first line is honoured.
* Quotes (`"a;b"`, `""`), embedded line breaks and empty lines are handled; row numbers in messages are physical lines.

## Numbers and dates

Everything in a text file starts as text and is typed per column by the schema.

**Numbers**: `1 234,56`, `1,234.56`, `1.234,56`, `1'234.5`, `１２３，４５６．７８` (full-width), `(1 234,50)` and `1234-` (negative),
`$`/`€`/`%` only in money/percent columns. Not numbers: `abc`, `12abc`, `1.2.3`, `NaN`, `inf`, `-`.

The decimal separator is decided in this order: explicit `import.decimal` (`,` or `.`) → unambiguous evidence in the
same column (`2,5`, `1,234.5`, `1.234.567`) → the profile default (`import.default_decimal`: `,` for
`example_ua_two_row`, `.` for `foilcast_native`). A value such as `1,234` with no evidence is *ambiguous*: it is read by
the default and reported (`ImportAmbiguous`) — it could be 1.234 or 1234.

**Dates**: `2026-12-25`, `25.12.2026`, `25.12.26`, `2026/12/25`, `20261225`, `2026年12月25日`, `25 Dec 2026`,
`December 25, 2026`, `25 грудня 2026`, with optional time. `05/06/2026` is ambiguous: order is decided by
`import.date_order` (`DMY`/`MDY`) → evidence in the column (`13/06/2026`) → `import.default_date_order`. Dotted dates
(`05.06.2026`) are always day-first. Pure numbers in a date column are read as Excel serials / `YYYYMMDD`.

A value that cannot be read stays text and is reported (`ImportBadValues`, with row numbers); the engine then also flags it
(`NotNumber`, `BadDate` …). Empty cells are empty, never 0.

**Missing-value markers.** In numeric and date columns of text files (CSV/JSON/HTML/clipboard) `-`, `--`, `—`, `N/A`, `NULL`,
`н/д`, `无`, `空` … (list `aliases.null_values` in the profile) are read as **empty** cells and reported once
(`ImportFormat`): an empty value is not 0. `-5` is a number, `abc` is still an error, and codes/names are never touched.

**Excel text wrapper.** `="00123"` (how Excel/ERP exports keep leading zeros in CSV) is unwrapped to `00123`, in codes,
numbers and dates, and reported.

**Text cells in Excel / ODS / XML 2003.** If a number or date is stored as *text* (`"1 234,5"`, `"2026年11月13日"`), the
same rules read it (`import.excel_text`: `coerce` (default) | `off`). Only non-empty text cells that read unambiguously
are touched; what cannot be read is left for the engine to flag; one `ImportFormat` message says how many cells of which
fields were converted. Typed Excel cells and empty formula results are never changed.

## Codes

Item codes are always **text**. `007` stays `007` and matches `007` in the other files. `12345.0` (a spreadsheet
export artefact) becomes `12345` and is reported (`ImportCode`). `1.23457E+14` means the digits were already lost by the
exporting program — critical (`ImportCodeScientific`): export the code column as text. Full-width characters and
zero-width spaces in codes are normalised. `7` and `007` are **different** items; the program warns
(`ImportCodeVariants`) instead of merging them.

## Units

Quantities are processed in **kg**. The unit column (stock, orders) is read through a table
(`aliases.units` in the profile): `kg`, `кг`, `公斤`, `千克` → kg; `t`, `т`, `吨`, `tonne` → ×1000; `g`, `克` → ×0.001;
`lb`, `磅` → ×0.45359237. A converted row gets quantities × factor and **price per unit ÷ factor** (amounts are
unchanged), and the report says so (`UnitConverted`). An empty unit means kg, as before.

* A file without a unit column but with a known unit: declare it —
  `"sources": {"spysano": {"unit_default": "t"}}` in `settings.json` or `--unit-default spysano=t`.
* An unknown unit (`ton`, `шт`, `斤` …) is **not** converted; text/JSON/ODS files report it (`UnitUnknown`), Excel keeps
  the existing `UnitNotKg` checks. `ton`/`tons` are unknown on purpose: short (US) and metric tons differ.
* Switch conversion off with `"import": {"convert_units": false}`. Add units to your profile (`aliases.units.units`).

## Import checks

Run on the canonical dataset after reading (`"import": {"validate": false}` switches them off). Each finding states the
effect on the result and nothing is changed:

| Problem | Meaning |
|---|---|
| `ImportCodeVariants` | codes differing only by leading zeros / case / spaces → treated as different items |
| `ImportGroupSpelling` | groups differing only by case/spaces → separate folders in the report |
| `ImportSimilarNames` | the same name under different item codes |
| `ImportDuplicateRows` | identical stock or consumption rows (possible double paste) with the extra quantity |
| `ImportAmountMismatch` | quantity × price ≠ amount in stock rows (tolerance 2 % or 1.00) |
| `ImportSuspicious` | negative stock, zero quantity with an amount, consumption after the report date or before 1990 |
| `ImportFormat` | info: how each text file was read (encoding, delimiter, number/date style) |

## Group hierarchy

The level separator and the root folder come from the profile (`hierarchy`: `separator`, `root`, `max_depth`) and can be
overridden in `settings.json` (`group_separator`, `group_root`, `max_outline_depth`). `example_ua_two_row` uses ` - `,
`foilcast_native` uses `/`. A wrong separator shows the whole path as one level.

## Command line

    python -m foilcast.cli --zalyshky stock.csv --spysano consumption.csv --dovidnyk items.csv \
        --input-profile foilcast_native --encoding gb18030 --delimiter ";" --decimal "." --date-order DMY \
        --unit-default spysano=t

## Templates, wizard, data entry, exchange (phase 4)

See [`USER_GUIDE.md`](USER_GUIDE.md) for the user view. Technical notes:

* **Templates** (`foilcast/model/templates.py`, GUI *Data ▸ Download template…*, CLI `--template`): CSV (UTF-8 with BOM; `;` and decimal
  comma for `uk`, `,` and dot for `en`/`zh-CN`), XLSX (required headers yellow, comments with descriptions, drop-down lists for currency and
  unit, text format for codes), ODS (own minimal writer, opens in LibreOffice), JSON (bundle with `fields` and `readme`). Headers use the
  chosen language; **all three languages and the canonical names are recognised** when reading (the neutral profile lists them as aliases;
  catalogs in `foilcast/locales/fields/`, glossary in [`GLOSSARY.md`](GLOSSARY.md)). Sheet / key names are the entity ids
  (`items`, `stock`, `consumption`, `orders`); a workbook or JSON bundle with such sheets fills all four roles at once.
* **Examples** have the codes `EX-001…`; if they remain in the data the report carries the critical `ImportExampleData`.
* **Import wizard** (`foilcast/importers/mapping.py`, GUI *Data ▸ Import wizard…*, CLI `--map … --save-profile ID`): open the table, guess the
  header (multi-row too), suggest field per column (names of all languages, synonyms in `locales/fields/synonyms.json`, headers of all
  profiles, and the data type of the column), check the mapping, trial-read with the engine reader, save a profile that *extends* the neutral
  one. A date inside a header (`Остаток на 10.11.2026`) becomes a wildcard (`Остаток на*`).
* **Data entry** (`foilcast/model/tablemodel.py`, `foilcast/gui/data_entry.py`): the same value rules as the import, live cell states,
  paste (TSV from any table, header in any language), undo/redo, atomic save to `data/*.csv` with `.bak`, examples block report creation.
* **Only stock and consumption**: setting `inputs.orders = "off"` (GUI checkbox, CLI `--no-orders`); the orders file is ignored.
* **Exchange**: `--convert ROLE=FILE --to DIR` and the GUI export write any readable source as neutral CSV/XLSX/ODS/JSON.

## Known limitations (0.4.0)

* The supplier-orders **CSV/JSON** carries the batch data only. Container cost allocation (`№ контейнера`, `Сума контейнера`),
  the *Suppliers* sheet and formula checks still need the Excel orders workbook.
* The engine supports USD, EUR and UAH for orders; CNY is recognised as a currency name but is reported as unsupported until
  the multi-currency work of phase 6.
* Numbers with Chinese magnitude words (`1.5万`) are not numbers; Excel's 1904 date system is not detected.
* Excel 1904 date system and password-protected / encrypted workbooks are not supported (reported as unreadable).
* A multi-sheet HTML/XML/XLSX file reads the first (HTML: the largest) table unless a sheet is named in the profile
  (`sources.<role>.sheet`); the wizard of phase 4 will let you choose.
* ODS: cached values only; a `content.xml` over 400 MB is refused.
* No cloud services are used; files are read locally.
