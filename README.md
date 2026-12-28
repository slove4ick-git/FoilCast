# FoilCast

**English** · [Українська](README.uk.md) · [简体中文](README.zh-CN.md)

FoilCast turns four tables — **stock**, **consumption** (write-offs), an **item reference** and, optionally,
**supplier orders** — into one planning report: how many days the stock lasts, what to buy and when, and which
supplier payments are due. Report processing runs locally on Windows; it needs no Excel or server. By default, a
background update check contacts the public GitHub release feed; user files and reports are never uploaded.

**For whom:** purchasing, planning and finance people in companies that buy foil, film, paper or similar materials
from suppliers with long lead times (production + sea/road transport) and pay in parts (advance / balance).

> **Status: 0.1.0 release candidate; it has not been published on GitHub.** Check the results against your own data before
> you rely on them.
> The Chinese texts are a draft that has not yet been reviewed by a native speaker.

![Report overview (synthetic data)](docs/img/report_en.png)

## Quick start

The Windows portable ZIP for 0.1.0 has not been published, so it is not currently available to download. To try FoilCast now,
run it from source using the instructions below. A portable ZIP can be downloaded and verified after a release is published.

Try it without your own data: the folder `demo/` contains **synthetic** examples (foil, CNY and EUR) — see `demo/*/README.md`.

From the source code (Windows or Linux, Python 3.12/3.13): `pip install -r requirements.txt`, then

    python run_foilcast.py                      # window (needs PySide6)
    python run_foilcast.py --cli --input-profile example_eu_eur --today 2026-12-01 --language en ^
      --zalyshky demo/synthetic_eu_eur/stock.csv --spysano demo/synthetic_eu_eur/consumption.csv ^
      --dovidnyk demo/synthetic_eu_eur/items.csv --zayavky demo/synthetic_eu_eur/orders.csv --out output/demo

(`--zalyshky` = stock, `--spysano` = consumption, `--dovidnyk` = item reference, `--zayavky` = supplier orders; on Linux use `\` instead of `^`.)

## Video tutorials

- [简体中文: 视频教程](https://www.youtube.com/playlist?list=PLd5uvEow9FqA)
- [English: Video tutorials](https://www.youtube.com/playlist?list=PLYvrPc1MUn4A)
- [Українська: Відеоуроки](https://www.youtube.com/playlist?list=PLM0yZ0wYSu0o)

## Input data

Accepted: XLSX/XLSM/XLS, ODS, CSV/TSV/TXT (encoding and delimiter detected), JSON, HTML tables, Excel XML 2003,
text pasted into the program. Units are converted to kg with an explicit factor; every automatic decision is listed on the
*Problems* sheet. Templates in three languages: **Data ▸ Download template…** or `--template FOLDER --lang en --format xlsx`.

Minimum fields (neutral format, header = field name; full list: [`docs/SCHEMA.md`](docs/SCHEMA.md)):

| Table | Required fields | Useful optional fields |
|---|---|---|
| `items` — item reference | `item_code` | `name`, `group_path`, `price`, `currency` |
| `stock` — stock balances | `item_code`, `qty` | `unit`, `as_of`, `warehouse`, `last_receipt_date` |
| `consumption` — write-offs | `item_code`, `date`, `qty` | `name`, `group_path` |
| `orders` — supplier orders (optional) | `item_code`, `request_date`, `qty_planned`, `total_amount` | `currency`, `supplier`, `adv1_paid_date`, `production_date`, `delivery_date` |

Example (`demo/synthetic_eu_eur/stock.csv`, synthetic):

    item_code,name,group_path,unit,qty,as_of,warehouse
    SYN-F09,SYNTHETIC aluminium foil 9 µm x 1000 mm,Foil,kg,1850.0,2026-11-30,SYN main warehouse

Your accounting system exports its own headers? Use **Data ▸ Import wizard…** once; it saves an input profile
([`docs/PROFILES.md`](docs/PROFILES.md), [`docs/IMPORT.md`](docs/IMPORT.md)).

## What is in the report

Overview (what to do today), Summary by item group, Payment plan and payments list, For accounting, Purchase forecast
(seasonality, trend, safety stock), Prices, What changed since the previous report, Problems (each with a link to the cell),
Processing conditions. Payment parts, currencies, routes, lead times, an optional intermediary mark-up and materials are
**profiles**, not code ([`docs/BUSINESS.md`](docs/BUSINESS.md)): examples `example_cn_cny_sea` (China, by sea, CNY) and
`example_eu_eur` (European supplier, EUR).

![Summary (synthetic data)](docs/img/report_en_summary.png)

## Documentation

[`docs/README.md`](docs/README.md) — index: user guide, data model, profiles (China / EU), templates, adding a language,
creating a profile, updates and security.

## FAQ

**Do I need Excel?** No. The `.xlsx` opens in Excel or LibreOffice; the `.html` copy opens in any browser.
**Does it send data anywhere?** User files and reports are not uploaded. An unauthenticated background check for GitHub
release metadata is enabled by default and can be turned off in Settings (`docs/UPDATES.md`).
**Exchange rates?** You type them in the settings; nothing is downloaded. Amounts in different currencies are never added silently.
**The report says "Input file dates differ".** The files were exported on different days; export them again for one date.
**Can I use it for something other than foil?** Yes — any material; set its unit and names in a profile (`business.materials`).
**Linux / macOS?** The engine, command line and tests run there; the window and the portable build are made for Windows.

## Known limitations

- CI builds the Windows portable package and checks its contents and console version, but it has not been manually tested on
  Windows. GUI tests run offscreen on Linux; Windows GUI behaviour is not verified.
- WPS Office was not checked. In LibreOffice the total of a code with collapsed batch rows may show less until expanded.
- zh-CN texts are a draft awaiting native-speaker review (`tools/zh_review.py`).
- With the neutral profile some technical column headers (e.g. `days_since_receipt`) appear in the report as field names.
- The *Overview* "in transit" card always names the sea / hub / Europe stages, also for routes without a hub.
- The extended orders workbook (containers) exists in Ukrainian only; orders in CSV/JSON carry batch data only.
- Updates: checks run in the background by default; installation requires a trusted Ed25519 signature, matching SHA-256
  and explicit confirmation. An unavailable network or release is not reported as "up to date" (`docs/UPDATES.md`).

## Verify the download

Published signed releases include `SHA256SUMS` and `SHA256SUMS.sig` (Ed25519). Check the hash
(`certutil -hashfile FILE SHA256` on Windows, `sha256sum -c SHA256SUMS` elsewhere) and the signature:
`python tools/verify_release.py --dir <download folder>`.

## Development

Tests: `python tests/selftest.py`, `tests/demand_test.py`, `tests/update_test.py`, `tests/golden.py --check`,
`tests/release_test.py` and the others in `.github/workflows/ci.yml`. Rules: [`CONTRIBUTING.md`](CONTRIBUTING.md).
Security: [`SECURITY.md`](SECURITY.md).


## Support

Issues for bugs and proposals, Discussions for questions, no SLA; Ukrainian or English — see [`SUPPORT.md`](SUPPORT.md).
Project decisions: [`docs/DECISIONS.md`](docs/DECISIONS.md).

## License

Apache License 2.0 (`LICENSE`, `NOTICE`). Third-party components: `THIRD_PARTY_LICENSES.md`.
