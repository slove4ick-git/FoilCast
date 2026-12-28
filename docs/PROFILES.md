# Input profiles and identifiers (phase 2)

FoilCast's engine decides **by identifiers**, never by the text of a header or a label. The text lives in two places only:

| What | Where | Used for |
|---|---|---|
| Headers and markers of the **input files** of one accounting system | `foilcast/profiles/<id>.json` (built-in) or `<program folder>/profiles/<id>.json` (yours) | reading files, detecting a file's role, recognising foreign cell text (units, currencies, "no", routes) |
| Terms of the **program's own output** that carry an identifier (sheet names, batch states, payment parts, statuses) | `foilcast/locales/<lang>.json` | writing reports and reading previous reports |

Adding a language requires updating the localization catalogs; see [`I18N.md`](I18N.md). Tests check catalog keys and `{placeholders}`.
Adding a system = adding one profile; **no code changes**.

## Selecting a profile

## Private profile of your installation

The public `example_ua_two_row` uses neutral names (Intermediary, COMPANY, ERP). Keep the exact profile of your company
**outside the repository**: `<program folder>/profiles/<id>.json` with `"extends": "example_ua_two_row"` and only your
differences (names, extra aliases). Such files are excluded by `.gitignore`, by `tools/make_source_zip.py` and by
`tools/scan_public.py`. The old id `legacy_ua_1c` is kept for compatibility: if `settings.json` names it and there is no
private `profiles/legacy_ua_1c.json`, the public `example_ua_two_row` is used. A profile with
`"orders_workbook": "legacy"` (inherited through `extends`) works with the extended Excel orders workbook.

Priority: command line `--input-profile ID` → `settings.json` → default (`example_ua_two_row`).

    python -m foilcast.cli --list-profiles
    python -m foilcast.cli --zalyshky S.xlsx --spysano C.xlsx --dovidnyk I.xlsx --input-profile my_system

`settings.json`:

    { "input_profile": "my_system" }

An unknown or broken profile is never silent: the program warns and falls back to `example_ua_two_row`.
A profile id may contain only `[a-z0-9_]` (up to 40 characters). A built-in profile cannot be replaced by a file with the
same id in another folder - copy it under a new id.

## Profile file

Copy `foilcast/profiles/example_ua_two_row.json` to `<program folder>/profiles/my_system.json`, change `id`, `title` and the texts.

| Section | Meaning |
|---|---|
| `id`, `title`, `format_version` | `id` must equal the file name without `.json` |
| `sources.<role>` | one block per input: `zalyshky` (stock), `spysano` (consumption), `dovidnyk` (item reference), `zayavky` (orders) |
| `sources.<role>.fields` | `field id -> header text` (or a list of alternative texts). Two-row headers: `"Top*\|Sub"`, `*` = any ending |
| `sources.<role>.header_row`, `header_rows_count` | where the header is (1-based), how many rows it spans |
| `sources.<role>.optional_fields` | fields that may be absent |
| `detect` | markers that identify the role of a file (`order` = check order) |
| `aliases` | foreign cell text: `unit_kg`, `flag_false`, `currency` (ISO code -> spellings), `route`, `match_mode`, `footer_row_patterns` (regex with one group = the row count printed by the source system), `units` (mass units: factor to kg and spellings — see `IMPORT.md`) |
| `hierarchy` | `separator` between group levels (` - `, `/`, ` > ` …), `root` (folder prefix not shown in the report), `max_depth` (1–7) |
| `formats` | `decimal` (`auto`/`,`/`.`), `default_decimal`, `date_order` (`auto`/`DMY`/`MDY`), `default_date_order` — see `IMPORT.md` |

Minimum fields: stock `code`, `ost_qty`; consumption `code`, `date`, `qty`; item reference `code`; orders `code`.
The stock date is read from a date in the header of `ost_qty`/`ost_sum`/`ost_price` (legacy: `Остаток на 10.11.2026`) or, when
there is none, from the optional field `as_of` (one date per row; the latest is used). A whole file whose unit is not in a
column can declare it: `sources.<role>.unit_default` (e.g. `"t"`). Field ids are typed by `foilcast/model/schema.py`
(`docs/SCHEMA.md`); fields of your own that are not in the schema are read as text and not typed.

The neutral profile **`foilcast_native`** is generated from that schema (`python tools/gen_native_profile.py`); copy
`example_ua_two_row.json` rather than the generated file when you describe your own system.
`python tests/profile_test.py` validates the structure of the built-in and the test profile; for yours use
`python -m foilcast.cli --list-profiles` (a broken profile is marked).

User settings (`settings.json`) override the profile field by field, e.g. only the header row:

    { "input_profile": "my_system", "sources": { "spysano": { "header_row": 3 } } }

## Profiles made by the import wizard

`<program folder>/profiles/<id>.json` with `"extends": "foilcast_native"`: the profile lists only the roles you described; the other roles
are inherited from the neutral profile (and so are `aliases`, `hierarchy`, `formats` unless you override them). The loader resolves
`extends` (the inheritance chain is limited, self-inheritance is refused). Built-in profiles cannot be overwritten; your own profile is
overwritten only on request and the old copy is kept as `.bak_<time>`. In-memory profiles (`profile.register_memory`) serve the wizard's
trial read and never touch the disk.

## Create your own profile step by step

1. **Easiest:** *Data ▸ Import wizard…* (or `--map stock=FILE … --save-profile my_erp`) — choose the file, confirm the suggested
   column matches, save. The wizard writes `<program folder>/profiles/my_erp.json` with `"extends": "foilcast_native"`.
2. **By hand:** copy `foilcast/profiles/example_ua_two_row.json` (a two-row-header export) or `foilcast/profiles/foilcast_native.json`
   to `<program folder>/profiles/my_erp.json`; set `"id": "my_erp"` and a `title`; for each role change `fields` to your
   header texts, `header_row` to the header line.
3. Business rules (payment parts, currencies, intermediary, routes, lead times, materials): add a `business` section — start from
   `foilcast/profiles/example_eu_eur.json` (European supplier, EUR, 30/70) or `example_cn_cny_sea.json` (China, sea, CNY);
   see `docs/BUSINESS.md`.
4. Check: `python -m foilcast.cli --list-profiles` (a broken profile is marked), `--inspect FILE --input-profile my_erp`
   (how each column is read), then build a report with `--input-profile my_erp`.
5. Select it in the window (*Data format*) or put `"input_profile": "my_erp"` into `settings.json`.

Your own names (company, intermediary, ERP) and extra header spellings may also live only in your `settings.json`
(`business.names`, `zayavky.header_aliases`) — they then never leave your PC.
