# Change summary: 0.1.0

First public release of FoilCast: stock, consumption, an item reference and optional supplier orders become one planning
report (summary, payment plan, purchase forecast, problems) in XLSX with HTML and CSV copies. Three languages (uk / en /
zh-CN draft), business rules as profiles (examples China/CNY and EU/EUR), synthetic demo data, optional signed updates.
Windows portable build; engine and tests also on Linux. See `CHANGELOG.md` and `README.md`.

Pre-release update: generalised public input profile `example_ua_two_row` (old id `legacy_ua_1c` falls back to it unless a
private profile with that id exists), `SUPPORT.md`, `docs/DECISIONS.md`, updated third-party licences (cryptography, font).

rc3: optional event per payment part, manifest fields `signed_at` / `expires_at` / `min_supported_version`, one-command
release (`09_make_release.bat`) and GitHub setup (`tools/setup_github.ps1`), PySide6-Essentials, phase 0 record.
