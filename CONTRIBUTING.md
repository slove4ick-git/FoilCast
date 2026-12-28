# Contributing

Thank you for your interest in FoilCast. The project is in pre-release (0.x); interfaces and file formats will change.

Questions and support channels: [`SUPPORT.md`](SUPPORT.md). Decisions already taken: [`docs/DECISIONS.md`](docs/DECISIONS.md).

## Ground rules

- **No real business data** in code, tests, issues or pull requests: no company, customer or supplier names,
  prices, invoices, paths, hosts or credentials. Use obviously synthetic data.
- Before every commit run the strict public-tree scanner on a clean checkout (the scanner checks the filesystem, so
  tests may leave ignored `logs/` or `output/` files that must be removed first):

      python tools/scan_public.py --strict

  It must print `RESULT: PASS`. Do not use `--update-allowlist` to silence a finding; review any proposed allowlist change.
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
    python tests/golden.py --check

GUI offscreen checks need PySide6; Linux also needs the system libraries listed in `.github/workflows/ci.yml`:

    python tests/gui_phase4_test.py

## Run tests in five minutes / Як запустити тести за 5 хвилин / 五分钟内运行测试

These are fast engine checks on synthetic data; they do not need the GUI or PySide6. Dependency download time varies.
Це швидкі перевірки рушія на синтетичних даних; GUI та PySide6 не потрібні. Час завантаження залежностей залежить від мережі.
以下是使用合成数据的引擎快速检查，不需要 GUI 或 PySide6。依赖下载时间取决于网络。简体中文说明为初稿，需母语者审校。

### Windows (PowerShell, Python 3.13)

    py -3.13 -m venv .venv
    $python = ".\.venv\Scripts\python.exe"
    $env:PYTHONUTF8 = "1"
    & $python -m pip install "openpyxl>=3.1.2,<3.2" "xlrd>=2.0.1,<3" "cryptography>=42,<51"
    & $python tests/selftest.py
    & $python tests/demand_test.py
    & $python tests/update_test.py
    & $python tests/golden.py --check
    & $python tests/release_test.py
    & $python tools/i18n_extract.py --check

### Linux (Python 3.12)

    python3.12 -m venv .venv
    . .venv/bin/activate
    export PYTHONUTF8=1
    python -m pip install "openpyxl>=3.1.2,<3.2" "xlrd>=2.0.1,<3" "cryptography>=42,<51"
    python tests/selftest.py
    python tests/demand_test.py
    python tests/update_test.py
    python tests/golden.py --check
    python tests/release_test.py
    python tools/i18n_extract.py --check

## Pull requests

- One topic per pull request; describe what was tested and in which environment (Windows / Linux, real / synthetic data).
- Update `foilcast/engine/history.py` (release history) and regenerate `CHANGELOG.md`:
  `python tools/gen_changelog.py`.
- By contributing you agree that your contribution is licensed under the Apache License 2.0.
- Never commit a private installation profile or settings (`profiles/`, `PRIVATE_*`, `*.private.json`); public profiles use neutral names only.
