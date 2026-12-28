# Working with templates

A template is an empty (or example) set of the four input tables with the right headers, in one of three languages.

| How | Command / menu |
|---|---|
| Window | **Data ▸ Download template…** — language, format, with/without examples, with/without orders |
| Command line | `python run_foilcast.py --cli --template FOLDER --lang en --format xlsx` |
| Without examples | add `--blank` |
| Stock and consumption only | add `--no-orders` |

Formats: `xlsx` (one sheet per table + sheet *Fields*), `ods`, `csv` (one file per table + `fields.csv`), `json`
(one file, arrays `items`, `stock`, `consumption`, `orders`). Languages: `uk`, `en`, `zh-CN` — headers are the field
names of that language (`docs/GLOSSARY.md`); any of them is recognised on import, also mixed.

Rules when filling:

- Example rows have codes `EX-…`; delete them. If they remain, the window stops before the run; the command line builds the report with the critical problem *Import: example rows left* (`ImportExampleData`).
- Codes are text: `0007` stays `0007`. Dates `YYYY-MM-DD` are always safe; `05/06/2026` is ambiguous and reported.
- Units: `kg` by default; `t`, `g`, `lb` … are converted with an explicit factor (reported on *Problems*).
- Amounts in different currencies are kept apart; exchange rates are typed in the settings (offline).

Existing files are not overwritten.
Converting an existing export to the neutral format: `--convert stock=FILE --to FOLDER`.
Demo data in the neutral format: `demo/` (synthetic).
