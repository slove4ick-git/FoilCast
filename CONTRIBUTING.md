# Contributing

Thank you for your interest in FoilCast. The project is in pre-release (0.x); interfaces and file formats will change.

Questions and support channels: [`SUPPORT.md`](SUPPORT.md). Decisions already taken: [`docs/DECISIONS.md`](docs/DECISIONS.md).

## Ground rules

- **No real business data** in code, tests, issues or pull requests: no company, customer or supplier names,
  prices, invoices, paths, hosts or credentials. Use obviously synthetic data.
- Before every commit run the public-tree scanner:

      python tools/scan_public.py

  It must print `RESULT: PASS`. (`--strict` is the release gate and is expected to fail until the remaining
  business-specific names are removed; see `tools/scan_allowlist.json`.)
- The business logic has a single source of truth: `foilcast/engine` (`run_processing`). The GUI and the CLI call it;
  the engine must not import the GUI and must run without PySide6.

## Development setup (Windows)

    01_install_dependencies.bat     (creates .venv, installs requirements, runs the checks)
    04_selftest.bat                 (engine tests, update tests, GUI smoke test, reference test)

Engine-only checks (no PySide6 needed), from the repository root:

    python tests/selftest.py
    python tests/demand_test.py
    python tests/update_test.py
    python tests/profile_test.py
    python tests/import_test.py
    python tests/phase4_test.py
    python tests/gui_phase4_test.py      # needs Qt (on Linux: libgl1, libegl1)
    python tests/golden.py --check

## Pull requests

- One topic per pull request; describe what was tested and in which environment (Windows / Linux, real / synthetic data).
- Update `foilcast/engine/history.py` (release history) and regenerate `CHANGELOG.md`:
  `python tools/gen_changelog.py`.
- By contributing you agree that your contribution is licensed under the Apache License 2.0.
- Never commit a private installation profile or settings (`profiles/`, `PRIVATE_*`, `*.private.json`); public profiles use neutral names only.
