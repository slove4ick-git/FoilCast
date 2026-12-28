# User guide: from nothing to a report in 3 actions (no Excel needed)

**English** · [Українська](USER_GUIDE.uk.md) · [简体中文](USER_GUIDE.zh-CN.md)

FoilCast turns your **stock balances**, **consumption (write-offs)** and an **item reference** (optionally also your **supplier
orders**) into one planning workbook: stock coverage in days, a purchase forecast and, with orders, a payment plan.

You do **not** need Excel for any step below. Inputs can be typed in the program, pasted from any table, or filled in any editor
(Notepad, LibreOffice, WPS, Google Sheets). The report itself is an `.xlsx` file (any spreadsheet program); next to it the program writes a self-contained
`.html` copy (any browser) and CSV files (`docs/EXPORTS.md`).

## Language

The menu **Language** (top right) has two independent choices: the *interface* language (applies after a restart) and the *report and
templates* language (applies from the next report). *Auto* = the language of your system, English if it is not supported. The same
choice for the command line: `--language uk|en|zh-CN`; for the report only, `language.report` in `settings.json`.

## Path A — type or paste the data in the program

1. **Data ▸ Enter data manually…** — a window with four tables opens (Stock, Consumption, Items, Orders).
2. Type, or copy a table from anywhere and press **Ctrl+V** in a cell:
   * the first pasted row may be a header in Ukrainian, English or Chinese — columns are matched by name; without a header,
     columns are taken by position;
   * set **Balance as of** (the date of the stock balances, `YYYY-MM-DD`);
   * yellow = please check, red = fix it; hover a cell to see why. Codes are text: `0007` stays `0007`.
   Then press **Save and create report**.
3. **Open report**.

Your data is kept in the `data` folder next to the program (`stock.csv`, `consumption.csv`, `items.csv`, `orders.csv`; the previous
version of each file is kept as `.bak`). Open the window again later to continue.

## Path B — download a template, fill it anywhere

1. **Data ▸ Download template…** — choose language (Ukrainian / English / 中文), format (Excel, CSV, ODS, JSON), keep *With examples*
   for the first time. Files are created in the `input` folder; nothing existing is overwritten.
2. Open the file in any editor and replace the example rows (codes `EX-001…`) with your data. The sheet *Fields* (file `fields.csv`)
   explains every column. Then drag the file into the program window — all four roles are recognised automatically.
3. **Create report**.

If you forget to delete the examples, the program stops you and the report shows a critical warning (*Import: example rows left*).

## Only stock and consumption (no orders)

Tick **Only stock and consumption (no orders)** in the main window (or use `--no-orders` on the command line). The orders file is not
needed (and is ignored if chosen); the *Overview* sheet shows stock figures instead of payment tiles.

## Your accounting system exports its own format

**Data ▸ Import wizard…**: choose the file and what it is (stock, consumption, items, orders). The wizard shows the first rows,
suggests which column is which (by names in all three languages and common synonyms), lets you correct it, checks that the
required fields are mapped, does a trial read with the same code the program uses, and saves a *profile* in the `profiles` folder.
Choose it afterwards in **Data format** — no wizard needed next time. The wizard supports multi-row headers and a header that
does not start in row 1.

## Exchange with colleagues and suppliers

**Data ▸ Export orders…** writes the orders (from the chosen orders file) to Excel / CSV / ODS / JSON with headers in your
language. In the data-entry window every table has its own **Export…** and **Import from file…** buttons.

## Command line (for automation)

    python -m foilcast.cli --template DIR --lang uk|en|zh-CN --format csv|xlsx|ods|json [--blank] [--no-orders]
    python -m foilcast.cli --map stock=FILE [--map consumption=FILE ...] [--save-profile ID]
    python -m foilcast.cli --convert zayavky=FILE --to DIR --lang en --format xlsx
    python -m foilcast.cli --inspect FILE

## What is not covered yet

* The Chinese texts (program, report, templates) are a first draft that no native speaker has reviewed (`docs/GLOSSARY.md`,
  `foilcast/locales/GLOSSARY.md`). Column headers of the original system's input files stay Ukrainian.
* Container cost allocation and the *Suppliers* sheet exist only in the Excel orders workbook of the original system.
* Currency support is defined by the active profile. Unsupported currencies are reported and not counted; amounts in different currencies are never added and are not converted automatically (`BUSINESS.md`).
* The window layouts were checked automatically on Linux (offscreen); the check on Windows is yours — see `docs/NOVICE_TEST.md`.
