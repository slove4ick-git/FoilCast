## What and why

<!-- One or two sentences. Link the issue: Fixes #… -->

## Checks

- [ ] `python tests/selftest.py`, `tests/demand_test.py`, `tests/update_test.py` pass locally
- [ ] Translation catalogs are in sync: `python tools/i18n_extract.py --check`
- [ ] `python tools/scan_public.py --strict` passes (no secrets, personal paths, real company or customer data)
- [ ] Only **synthetic** data in tests, fixtures, screenshots and this description
- [ ] User-visible change: `foilcast/engine/history.py` updated (CHANGELOG is generated from it)
- [ ] Windows-only behaviour (GUI, EXE, Excel/COM) is marked as *not verified* unless you ran it on Windows

## Not verified

<!-- What you could not check, e.g. Windows GUI, WPS, a real network share. -->
