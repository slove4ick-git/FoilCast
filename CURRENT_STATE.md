# Current state

**Version:** 0.1.0 rc3 (release candidate, not published). Phase 0: Python part PASS on Windows (`docs/PHASE0_BASELINE.md`); EXE, real-data reference and Excel — pending.

| Area | State |
|---|---|
| Platform | Windows 10/11 portable build (PyInstaller onedir); engine, command line and tests also on Linux |
| Inputs | XLSX/XLS/ODS/CSV/JSON/HTML/Excel XML 2003, pasted text; templates in uk / en / zh-CN; import wizard and input profiles |
| Report | XLSX + self-contained HTML + CSV; LibreOffice checked automatically; **WPS not checked** |
| Languages | uk, en complete; **zh-CN is a draft awaiting native-speaker review** |
| Business rules | profiles (`docs/BUSINESS.md`); examples `example_cn_cny_sea`, `example_eu_eur`, `example_lc_usd`, `example_prepay_100` |
| Updates | GitHub check enabled by default; `off` / folder are available; Ed25519-signed manifests; no update is installed without confirmation |
| Input profiles | public: `foilcast_native`, `example_ua_two_row` (generalised, neutral names); exact installation profile is private (`<program>/profiles/`), see `docs/PROFILES.md` |
| Support | `SUPPORT.md`: Issues / Discussions, uk / en, no SLA; decisions in `docs/DECISIONS.md` |
| Release / GitHub | `09_make_release.bat` (key → build → signed release), `tools/setup_github.ps1` (repository, Discussions, branch protection) |
| Demo data | `demo/synthetic_cn_cny`, `demo/synthetic_eu_eur` (synthetic) |
| Automated tests | Linux, synthetic data: engine, import, languages, profiles, exports, updates, golden reference, release; GUI in Qt offscreen |
| Manual checks | Windows GUI and portable EXE, WPS, zh-CN review by a native speaker, usability test (`docs/NOVICE_TEST.md`) |
| Known limitations | see `README.md` → *Known limitations* |
