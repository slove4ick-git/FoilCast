# Phase 0 — baseline on Windows

## Run 1: 27.12.2026, from source (maintainer's PC)

Environment: Windows, Python 3.13.14, venv `.venv` in the source folder, PySide6 6.12.1, openpyxl 3.1.5, xlrd 2.0.2,
cryptography 50.0.2, PyInstaller 6.22.3; `pip check` — no broken requirements. Source: `FoilCast_Source_v0.1.0_rc2`.
All data **synthetic**.

| Check | Result |
|---|---|
| Install (`01_install_dependencies.bat`), imports | PASS |
| `selftest` | PASS 500/500 |
| `--selftest` (python, no window) | PASS 17/17 |
| `demand_test` | PASS 167/167 |
| `update_test` | PASS 23/23 (0.1.0 rc2; rc3 adds 4 tests) |
| GUI smoke (Qt offscreen) | PASS 78/78 |
| Reference on real data (`05_create_reference.bat`) | NOT RUN — reference not created |
| `03_build_portable_exe.bat`, `FoilCast.exe` start | NOT RUN |
| Report opened in Excel / WPS | NOT RUN |

## Status

* Current issued version: **0.1.0 rc3** (source, this document).
* Last confirmed working version: **none yet** — the run above confirms the Python part on Windows only.
* Experimental: none.

## To finish phase 0

1. `09_make_release.bat` (or `03_build_portable_exe.bat`) — build and EXE self-test.
2. Start `dist\FoilCast\FoilCast.exe`, form a report from real files, open it in Excel.
3. `05_create_reference.bat` on the real files once; afterwards `04_selftest.bat` compares with it (the real
   reference stays private, outside the repository).
4. Write "works" for the named version — then it becomes the last confirmed working version.
