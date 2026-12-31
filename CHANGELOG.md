# CHANGELOG

## 0.1.2 — 2026-12-31
- **0.1.2 maintenance release: sanitised exception-template data and workbook metadata.**
- Replaced organisation-specific folder, lead-time and intermediary values in `templates/exceptions.xlsx` with synthetic neutral examples.
- Updated the bundled exception template for the public release and release documentation.


## 0.1.1 — 2026-12-29
- **0.1.1 maintenance release: updated dependencies used by the Windows portable build.**
- Updated the supported dependency ranges for PySide6-Essentials, xlrd, cryptography and PyInstaller.
- Added guarded Draft and Publish release automation that reuses the existing build, signing and verification tools.


## 0.1.0 — 2026-12-27
- **0.1.0 release candidate: stock, consumption and supplier orders in one report with a payment plan and a purchase forecast.**
- Documentation clarifies that 0.1.0 is not yet published, currency support depends on the active profile, and languages use localization catalogs.
- README quick starts link to video tutorial playlists in Simplified Chinese, English and Ukrainian.
- Inputs: stock, consumption (write-offs), item reference and optional supplier orders from XLSX/XLS/ODS/CSV/JSON/HTML or typed in the program; templates in Ukrainian, English and Simplified Chinese; column-mapping wizard and input profiles for other accounting systems.
- Report: summary by item group, payment plan and payments list, purchase forecast (seasonality, trend, safety stock), prices, changes since the previous report, problems with a direct link to the cell; XLSX plus a self-contained HTML copy and CSV.
- Business rules as configuration (profiles): payment parts and triggers, currencies (rates typed by the user, offline), optional intermediary and markup, routes and lead times, materials with their own unit.
- Interface and report languages are independent: uk / en / zh-CN (the Chinese translation is a draft awaiting native-speaker review).
- GitHub update checks run by default in the background; users can disable them, and installing an update always requires a valid Ed25519 signature, matching SHA-256 and confirmation.
- Windows 10/11 portable build (PyInstaller onedir); engine and tests also run on Linux without the GUI. Synthetic demo data in `demo/`.
- Portable release ZIPs contain one entry per path; the release check rejects duplicate members.
- The public input profile of the original installation is generalised as `example_ua_two_row` (neutral names); the exact profile is kept privately as `<program>/profiles/<id>.json` with `extends`; the old id `legacy_ua_1c` falls back to it.
- Support policy (`SUPPORT.md`) and project decisions (`docs/DECISIONS.md`).
- Own update folder of an installation: extra trusted public keys in `update_keys.local.json` next to the program (the signature check stays mandatory); `tools/gen_keys.py --keys-file`; publishing refuses to overwrite `latest.json` of another program in the same folder.
- Optional event per payment part (*Settings → Advanced*); update manifests carry `signed_at`, optional `expires_at` and `min_supported_version`; `09_make_release.bat` and `tools/setup_github.ps1`; GUI dependency reduced to PySide6-Essentials.
