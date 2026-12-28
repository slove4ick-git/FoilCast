"""Source ZIP of the FoilCast project: source code, documents, templates and synthetic tests only.

Маніфест пакування — package_files(root): єдине правило того, що потрапляє в архів (SSOT для пакування і selftest).
Не потрапляють: output/, logs/, dist/, build/, __pycache__/, *.pyc, venv, кеші, ui_settings.json, venv_path.txt,
reference_key_*.csv, tests/reference/ (знеособлена копія реальних даних), *.xlsx/*.xls/*.xlsm поза templates/,
тимчасові файли (~$*, *.tmp, *.log, .foilcast-update-*), вміст input/ крім README.txt.

python tools/make_source_zip.py [--out ПАПКА]  -> FoilCast_Source_v<VERSION>.zip + перевірка розпакованої копії.
"""
import argparse
import fnmatch
import os
import shutil
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

EXCLUDED_DIRS = {"output", "logs", "dist", "build", "__pycache__", ".pytest_cache", "venv", ".venv", ".git",
                 "99_Archive", ".idea", ".vscode"}
EXCLUDED_PATHS = {"tests/reference",                       # знеособлена копія реальних даних користувача
                  "profiles",                              # користувацькі профілі вхідного формату (<корінь>/profiles) — приватні
                  "data"}                                  # дані, введені користувачем у програмі (<корінь>/data) — приватні
EXCLUDED_FILES = {"ui_settings.json", "venv_path.txt", ".env", "update_keys.local.json"}
EXCLUDED_PATTERNS = ("*.pyc", "*.pyo", "~$*", "*.tmp", "*.log", "reference_key_*.csv", ".foilcast-update-*", "*.zip", "*.pem", "*.key", "PRIVATE_*", "*.private.json")
EXCEL_PATTERNS = ("*.xlsx", "*.xls", "*.xlsm")
EXCEL_ALLOWED_DIR = "templates"
INPUT_ALLOWED = {"input/README.txt"}
REQUIRED = ("run_foilcast.py", "foilcast/__init__.py", "foilcast/cli.py", "foilcast/updater.py",
            "foilcast/engine/__init__.py", "foilcast/engine/processor.py", "settings.json", "requirements.txt",
            "FoilCast.spec", "templates/exceptions.xlsx", "foilcast/engine/terms.py", "foilcast/engine/profile.py",
            "foilcast/locales/uk.json", "foilcast/profiles/example_ua_two_row.json", "tests/profile_test.py", "tests/golden.py",
            "foilcast/importers/mapping.py", "foilcast/importers/convert.py", "foilcast/importers/odswriter.py",
            "foilcast/model/templates.py", "foilcast/model/tablemodel.py", "foilcast/model/fieldlabels.py",
            "foilcast/locales/fields/uk.json", "foilcast/locales/fields/en.json", "foilcast/locales/fields/zh_CN.json",
            "foilcast/locales/fields/synonyms.json", "foilcast/gui/data_entry.py", "foilcast/gui/mapping_wizard.py",
            "foilcast/gui/template_dialog.py", "tests/phase4_test.py", "tests/gui_phase4_test.py", "docs/USER_GUIDE.md",
            "docs/NOVICE_TEST.md", "docs/GLOSSARY.md", "tools/gen_glossary.py",
            "foilcast/i18n.py", "foilcast/locales/en.json", "foilcast/locales/zh_CN.json", "foilcast/locales/strings/en.json",
            "foilcast/locales/strings/zh_CN.json", "foilcast/locales/plurals/uk.json", "foilcast/locales/plurals/en.json",
            "foilcast/locales/plurals/zh_CN.json", "foilcast/locales/GLOSSARY.md", "foilcast/gui/fonts.py",
            "assets/fonts/NotoSansSC-Subset-Regular.otf", "assets/fonts/FONT-LICENSE.md", "tools/i18n_extract.py",
            "tools/i18n_migrate.py", "tools/make_cjk_font.py", "tests/i18n_test.py", "tests/gui_phase5_test.py", "docs/I18N.md",
            "README.uk.md", "README.zh-CN.md", "docs/BUSINESS.md", "tests/phase6_test.py", "tests/fixtures/settings_full.json",
            "foilcast/profiles/example_eu_eur.json", "foilcast/htmlfont.py", "foilcast/engine/exports.py", "foilcast/engine/compat.py", "foilcast/opener.py",
            "tests/phase7_test.py", "docs/EXPORTS.md", "foilcast/gui/langcheck.py", "tools/zh_review.py",
            "tests/phase5b_test.py", "tests/phase6b_test.py", "foilcast/profiles/example_prepay_100.json",
            "foilcast/profiles/example_lc_usd.json", "foilcast/locales/review/zh_CN.json", "08_lang_check.bat", "foilcast/profiles/example_cn_cny_sea.json", "docs/USER_GUIDE.uk.md", "docs/USER_GUIDE.zh-CN.md",
            "foilcast/profiles/foilcast_native.json", "foilcast/model/schema.py", "foilcast/model/values.py",
            "foilcast/importers/__init__.py", "foilcast/importers/textfile.py", "foilcast/importers/loader.py",
            "foilcast/importers/sniff.py", "foilcast/importers/htmlfile.py", "foilcast/importers/xml2003.py",
            "foilcast/importers/excel.py", "foilcast/importers/inspect.py", "tests/import_test.py",
            "docs/IMPORT.md", "docs/SCHEMA.md", "docs/PROFILES.md", "tools/gen_native_profile.py", "tools/gen_schema_doc.py",
            "tests/fixtures/golden/INDEX.json", "tests/selftest.py", "01_install_dependencies.bat",
            "04_selftest.bat", "CHANGELOG.md", "CURRENT_STATE.md", "README.md", "LICENSE", "NOTICE",
            "THIRD_PARTY_LICENSES.md", "tools/scan_public.py", "tools/scan_allowlist.json")


def excluded(rel):
    """Причина виключення відносного шляху (POSIX, від кореня проєкту) або None — файл іде в архів."""
    parts = rel.split("/")
    name = parts[-1]
    for i, part in enumerate(parts[:-1]):
        if part in EXCLUDED_DIRS:
            return f"папка {part}/"
        if "/".join(parts[:i + 1]) in EXCLUDED_PATHS:
            return "/".join(parts[:i + 1]) + "/"
    if parts[0] == "input" and len(parts) > 1 and rel not in INPUT_ALLOWED:
        return "вміст input/"
    if name in EXCLUDED_FILES:
        return name
    for pat in EXCLUDED_PATTERNS:
        if fnmatch.fnmatch(name, pat):
            return pat
    if any(fnmatch.fnmatch(name.lower(), p) for p in EXCEL_PATTERNS) and parts[0] != EXCEL_ALLOWED_DIR:
        return "Excel поза templates/"
    return None


def package_files(root=ROOT):
    """-> (included [rel], skipped [(rel, причина)]). Порядок стабільний."""
    inc, skip = [], []
    for d, subdirs, files in os.walk(root):
        rel_d = os.path.relpath(d, root).replace(os.sep, "/")
        rel_d = "" if rel_d == "." else rel_d + "/"
        keep = []
        for s in sorted(subdirs):
            if s in EXCLUDED_DIRS or (rel_d + s) in EXCLUDED_PATHS:
                skip.append((rel_d + s + "/", "папка"))
            else:
                keep.append(s)
        subdirs[:] = keep
        for f in sorted(files):
            rel = rel_d + f
            why = excluded(rel)
            if why:
                skip.append((rel, why))
            else:
                inc.append(rel)
    return inc, skip


def build(out_dir, version=None, root=ROOT):
    if version is None:
        sys.path.insert(0, root)
        from foilcast.engine import VERSION as version  # noqa: N811
    name = f"FoilCast_Source_v{version}"
    os.makedirs(out_dir, exist_ok=True)
    zpath = os.path.join(out_dir, name + ".zip")
    inc, skip = package_files(root)
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for rel in inc:
            z.write(os.path.join(root, *rel.split("/")), f"{name}/{rel}")
    return zpath, inc, skip


def verify(zpath):
    """Розпаковує в чисту папку й перевіряє: заборонених шляхів немає, обов'язкові файли є, .bat/.cmd — CRLF.
    -> список помилок (порожній — PASS)."""
    errors = []
    tmp = tempfile.mkdtemp(prefix="foilcast_zipcheck_")
    try:
        with zipfile.ZipFile(zpath) as z:
            names = [n for n in z.namelist() if not n.endswith("/")]
            z.extractall(tmp)
        tops = {n.split("/")[0] for n in names}
        if len(tops) != 1:
            return [f"у корені архіву не одна папка: {sorted(tops)}"]
        top = next(iter(tops))
        for n in names:
            rel = n.split("/", 1)[1]
            why = excluded(rel)
            if why:
                errors.append(f"заборонений файл в архіві: {rel} ({why})")
        base = os.path.join(tmp, top)
        for rel in REQUIRED:
            if not os.path.isfile(os.path.join(base, *rel.split("/"))):
                errors.append(f"немає обов'язкового файла: {rel}")
        sys.path.insert(0, os.path.join(base, "tools"))
        _old_flag = sys.dont_write_bytecode
        sys.dont_write_bytecode = True      # не створювати __pycache__ у розпакованій копії
        try:
            import scan_public  # the scanner of the unpacked copy
            findings, _, _ = scan_public.scan(base)
            for f in findings:
                errors.append(f"scan_public: [{f['rule']}] {f['file']}:{f['line']}")
        finally:
            sys.dont_write_bytecode = _old_flag
            sys.path.pop(0)
            sys.modules.pop("scan_public", None)
        for n in names:
            if n.lower().endswith((".bat", ".cmd")):
                with open(os.path.join(tmp, *n.split("/")), "rb") as fh:
                    b = fh.read()
                if b.count(b"\n") != b.count(b"\r\n"):
                    errors.append(f"не CRLF: {n}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return errors


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    ap = argparse.ArgumentParser(description="Source ZIP FoilCast без даних, збірок і кешів")
    ap.add_argument("--out", default=os.path.join(ROOT, "dist"))
    a = ap.parse_args(argv)
    zpath, inc, skip = build(os.path.abspath(a.out))
    errs = verify(zpath)
    print(f"Архів: {zpath}\n  файлів: {len(inc)}; виключено: {len(skip)}")
    for e in errs:
        print("  ПОМИЛКА: " + e)
    print("Перевірка розпакованої копії: " + ("PASS" if not errs else "FAIL"))
    return 1 if errs else 0


if __name__ == "__main__":
    sys.exit(main())
