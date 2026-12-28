# Business rules as a profile (phase 6)

FoilCast no longer carries the business rules of one company in its code. Everything that differs between companies lives in the
**input-format profile** (`foilcast/profiles/<id>.json`, or your own `<program>/profiles/<id>.json`) in the section **`business`**. The same
data processed with another profile gives another payment plan — without any change of the program.

| Section | What it sets | Default (neutral profile) |
|---|---|---|
| `payment.shares` | the payment scheme: 1–3 parts, % of the order cost, sum 100 — `[30, 70, 0]`, `[100]`, `[20, 60, 20]` | `[20, 60, 20]` |
| `currencies` | `supported` (ISO 4217 codes, the order = the order of columns and plans), `default`, `symbols`, `fx_rates` (**entered by you**, offline, no queries) | `USD, EUR, UAH, CNY` |
| `intermediary` | `enabled`, `default_pct` — a trading intermediary whose markup is added to each payment | **off** |
| `lead_times` | `production_days`, `transit_days`, `rest_days`, `rest_after_port_days` | 50 / 60 / 60 / 20 |
| `route` | `default`: `sea_europe` · `europe` · `ukraine` | `sea_europe` |
| `names` | the names shown in the report instead of the tokens `@@INT_SUPPLIER@@`, `@@INT_MARKUP@@`, `@@COMPANY@@`, `@@ERP@@` … | neutral words |
| `settings` | any other raw setting (for example `problems_visibility`, `profiles`, `exceptions_file`) laid over the defaults | — |

Priority (the last wins): program defaults → the profile (`business`) → your `settings.json` → the command line / window.
A profile may `extends` another one: `business` sections are merged (`payment.shares` is replaced as a whole).

## Two ready examples

* `example_eu_eur` — a European supplier, delivery by road, EUR, scheme 30/70, 14 + 7 days, no intermediary.
* `example_cn_cny_sea` — a supplier in China, by sea, CNY, 30/70, 30 + 35 days, no intermediary; the warnings of the Poland hub stage are switched off.

They inherit the neutral input format `foilcast_native`, so the files are the CSV / JSON / XLSX / ODS of `docs/SCHEMA.md`.

## Your own profile (no code changes)

1. Copy `foilcast/profiles/example_eu_eur.json` to `<program>/profiles/my_company.json`; change `id` to `my_company`.
2. Edit the `business` section (the validator tells you what is wrong: `python -m foilcast.cli --list-profiles`).
3. Choose it in the main window (*Data format*) or `--input-profile my_company`.

```json
{
 "id": "my_company", "title": "My company", "format_version": 1, "extends": "foilcast_native",
 "business": {
  "intermediary": {"enabled": true, "default_pct": 8},
  "names": {"INT_SUPPLIER": "Acme - factory", "INT_MARKUP": "Acme fee", "INT_PAY_TOTAL": "Total we pay Acme"},
  "payment": {"shares": [100, 0, 0]},
  "currencies": {"supported": ["GBP", "EUR"], "default": "GBP", "symbols": {"GBP": "£"}},
  "route": {"default": "europe"}, "lead_times": {"production_days": 10, "transit_days": 3}
 }
}
```

## Names (tokens `@@…@@`)

Texts of the program contain tokens, never a company name: `@@INT@@` (the intermediary), `@@INT_UP@@` (upper case), `@@INT_SUPPLIER@@`
(«intermediary – manufacturer» suffix of amount columns), `@@INT_PAIR@@`, `@@INT_MARKUP@@` (the markup column), `@@INT_TOTAL@@`,
`@@INT_PAY_TOTAL@@`, `@@COMPANY@@`, `@@ERP@@`. The scheme tokens `@@P1@@`, `@@P2@@`, `@@P3@@`, `@@SCHEME@@` (`30/70/0`), `@@SCHEME_SP@@`
(`30 / 70 / 0`) come from `payment.shares`. A token without a value stays as it is; a workbook is also swept for tokens just before saving.

## What changes when the intermediary is off

No markup columns in the summary, the payment plan, the purchase forecast and the "For accounting" sheet; the amount columns have no
"(intermediary – manufacturer)" suffix; the overview tiles show "payments: N" without "+ markup"; the settings window has no markup section; the
exclusions template sheet "Intermediary markup" is not read.

## Currencies

Every order carries its currency; amounts of different currencies are **never added** (separate columns, separate plans). A currency that is not in
`supported` is reported (`ZBadCurrency`) and its amounts are not counted. `fx_rates` are numbers you type — the program makes no network requests and
does not convert on its own (the rate on the "Parameters" sheet of the original orders workbook is informative only).

## Payment parts and triggers (`payment.parts`)

```json
"payment": {"shares": [30, 70, 0], "parts": [
  {"type": "advance", "trigger": {"event": "order", "days": 0}},
  {"type": "final",   "trigger": {"event": "production", "days": 5}}]}
```
Up to 3 parts (the columns of the orders file). `trigger.event`: `order`, `advance1_paid`, `production`, `shipment` (departure from the port),
`hub_arrival`, `dispatch` (dispatch from the hub), `delivery`; `days` may be negative. When the event date is not known yet, the standard planned date is used and
the payment is shown as a forecast. `type`: `advance`, `final`, `lc` (letter of credit — default title "Letter of credit", default trigger `shipment`).
`title` — a text or `{"uk": …, "en": …, "zh-CN": …}`. With a 2-part scheme (`[30, 70, 0]`) the 2nd part is the final payment; its trigger and title are
taken from `parts[1]`. Examples: `example_prepay_100` (100 % at order), `example_eu_eur` (30/70), `example_lc_usd` (letter of credit).
The payment-plan sheet and the planned-date columns of the summary use the triggers; the **purchase forecast** still plans new orders with the standard timing.

### Changing the event of a payment part without editing the profile (optional)

`settings.json → zayavky.payment_triggers` (also in *Settings*): for `adv1`, `adv2`, `rest` choose `event` and `days`.
`"default"` (the default for all three) keeps the rule of the profile or the standard planned date, so results do not
change until you choose another event. An unknown event or a non-integer `days` gives a warning and keeps the default.

```json
"zayavky": {"payment_triggers": {"adv2": {"event": "shipment", "days": -5}}}
```

## Routes and stages (`routes`, `route.default`)

```json
"routes": {"sea_direct": {"label": {"uk": "Морем напряму", "en": "By sea, direct"}, "stages": ["production", "sea"],
                          "aliases": ["sea", "морем"], "lead_times": {"transit_days": 35}}},
"route": {"default": "sea_direct"}
```
Stages: `production`, `sea`, `hub`, `road`. Built-in routes: `sea_europe` (production → sea → hub → road), `europe` and `ukraine` (production → road).
After the 2nd part is paid a batch is *In transit (by sea)* on a `sea` leg, *Awaiting transport across Europe* at the `hub`, *In transit (by road)* on the
`road` leg. A route without a `hub` never shows the hub status and ignores the hub dates (`ZPolandPlanIgnored`).

### Status "Awaiting transport across Europe" (0.7.0)

Route with a hub, 2nd part paid, **the planned delivery date to the hub (Poland) has come or the actual arrival date is filled**, and **the actual dispatch
date across Europe is empty**. A dispatch date ≤ today moves the batch to *In transit (across Europe)*. If the planned date has passed and the actual arrival
is still empty, the batch is shown as waiting and `ZPolandArrivalNotConfirmed` asks for the actual date. The orders workbook of the original setup
(column «Статус») uses the same rule. An old `settings.json` gets the column and the state rule automatically.

## Lead times (`lead_times`)

Priority, the last wins: program defaults → profile `lead_times` → the route (`routes.<id>.lead_times`) → `lead_times.by_group` (the longest matching folder of
the item group) → `lead_times.by_supplier` (exact supplier name) → the sheet «Постачальники» of the original orders file → per-folder / per-code rules of the
exclusions template.

## Materials (`materials`)

```json
"materials": {"film": {"title": {"uk": "Плівка", "en": "Film"}, "file_suffix": "_film",
  "unit": {"label": {"uk": "м²", "en": "m²", "zh-CN": "平方米"}, "aliases": ["м2", "m2", "m²"]},
  "consolidation": {"enabled": true, "thickness_regex": "(\\d+)\\s*µm", "width_regex": "(\\d{2,4})\\s*mm"},
  "containers": false, "forecast": true, "settings": {}}}
```
Each material is a set of settings laid over the profile (as the lacquers of the original setup). `unit.label` replaces the unit word in the report texts
(token `@@UNIT@@`), `unit.aliases` are the unit values accepted as that unit (others give `ZUnitNotKg`). Choose the material in the main window (*Material*) or
with `--material film`. The window lists the main material plus `materials`; "Both" exists only for foil + lacquers of the original setup.

## What is still tied to the original setup (known limitations)

* The profile `example_ua_two_row` keeps its names and settings (intermediary on, 20/60/20, USD/EUR/UAH, lacquers, exclusions template). Its result is the same as
  before **except the new status column "Очікує транспорту для перевезення Європою"** (requested in 0.7.0) and the overview line that counts it.
* The **legacy orders workbook** (`zayavky_file.py`) and the **exclusions template** are Ukrainian and describe the original workflow.
* Messages and column names about the hub say "Poland" (`hub_arrival_*`, «Польща»): the hub is a stage, but its name is not configurable yet.
* The state names "by sea" / "across Europe" are fixed words; a `road` leg outside Europe is still called "across Europe".
* The purchase forecast does not use payment triggers (standard timing); triggers cover up to 3 parts.
* "Both" (two reports and one combined payment plan) works only for foil + lacquers.
* The unit of a material changes the report words; **import conversions stay mass-based** (t / g / lb → kg) and do not apply to other units.
* The scanner still reports names in the golden fixtures and the tests of the original setup (planned for phase 9).
