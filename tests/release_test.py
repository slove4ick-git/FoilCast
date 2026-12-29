"""Phase 9 (release): a user from scratch — language, template, report; demo data; docs; release tools.

All data are synthetic. Runs without PySide6 (command line + engine)."""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

import openpyxl  # noqa: E402

from foilcast.engine import VERSION  # noqa: E402
from foilcast.engine.history import HISTORY  # noqa: E402

PY = sys.executable
ENV = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")


def cli(*args, cwd=ROOT):
    r = subprocess.run([PY, os.path.join(ROOT, "run_foilcast.py"), "--cli", *args], cwd=cwd, capture_output=True,
                       text=True, env=ENV, timeout=900)
    return r.returncode, r.stdout + r.stderr


class FromScratchTests(unittest.TestCase):
    """Criterion: a new user sets the language, imports a template and gets a report."""

    def test_template_to_report_in_each_language(self):
        for lang, sheet_word in (("en", "Summary"), ("zh-CN", "汇总"), ("uk", "Зведення")):
            with self.subTest(lang=lang):
                tmp = tempfile.mkdtemp(prefix="foilcast_rel_")
                rc, out = cli("--template", tmp, "--lang", lang, "--format", "xlsx")
                self.assertEqual(rc, 0, out)
                tpl = next(os.path.join(tmp, f) for f in os.listdir(tmp) if f.endswith(".xlsx"))
                # the user replaces the example codes EX-… with their own (synthetic) codes
                wb = openpyxl.load_workbook(tpl)
                n = 0
                for ws in wb.worksheets:
                    for row in ws.iter_rows():
                        for c in row:
                            if isinstance(c.value, str) and c.value.startswith("EX-"):
                                c.value = "USR-" + c.value[3:]
                                n += 1
                wb.save(tpl)
                self.assertGreater(n, 0)
                out_dir = os.path.join(tmp, "out")
                rc, out = cli("--input-profile", "foilcast_native", "--language", lang, "--today", "2026-12-01",
                              "--zalyshky", tpl, "--spysano", tpl, "--dovidnyk", tpl, "--zayavky", tpl, "--out", out_dir)
                self.assertEqual(rc, 0, out[-800:])
                xlsx = [f for f in os.listdir(out_dir) if f.endswith(".xlsx") and f.count("_") == 2]
                self.assertTrue(xlsx, os.listdir(out_dir))
                names = openpyxl.load_workbook(os.path.join(out_dir, xlsx[0]), read_only=True).sheetnames
                self.assertIn(sheet_word, names)
                self.assertTrue(any(f.endswith(".html") for f in os.listdir(out_dir)))

    def test_template_with_examples_left_is_refused(self):
        tmp = tempfile.mkdtemp(prefix="foilcast_rel_")
        cli("--template", tmp, "--lang", "en", "--format", "csv")
        files = {f: os.path.join(tmp, f) for f in os.listdir(tmp)}
        stock = next(p for f, p in files.items() if "stock" in f)
        rc, out = cli("--input-profile", "foilcast_native", "--language", "en", "--zalyshky", stock,
                      "--spysano", next(p for f, p in files.items() if "consumption" in f),
                      "--dovidnyk", next(p for f, p in files.items() if "items" in f), "--out", os.path.join(tmp, "o"))
        self.assertIn("ImportExampleData", out)          # reported as a problem (the window stops before the run)


class DemoTests(unittest.TestCase):
    def test_demo_is_synthetic_and_up_to_date(self):
        r = subprocess.run([PY, os.path.join(ROOT, "tools", "make_demo.py"), "--check"], capture_output=True, text=True,
                           env=ENV)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        for d in os.listdir(os.path.join(ROOT, "demo")):
            self.assertTrue(d.startswith("synthetic_"), d)
            with open(os.path.join(ROOT, "demo", d, "README.md"), encoding="utf-8") as fh:
                self.assertIn("SYNTHETIC", fh.read())

    def test_demo_reports_for_cny_and_eur(self):
        for d, prof, cur in (("synthetic_cn_cny", "example_cn_cny_sea", "CNY"), ("synthetic_eu_eur", "example_eu_eur", "EUR")):
            with self.subTest(d=d):
                base = os.path.join(ROOT, "demo", d)
                out = tempfile.mkdtemp(prefix="foilcast_demo_")
                rc, log = cli("--input-profile", prof, "--today", "2026-12-01", "--language", "en",
                              "--zalyshky", os.path.join(base, "stock.csv"), "--spysano", os.path.join(base, "consumption.csv"),
                              "--dovidnyk", os.path.join(base, "items.csv"), "--zayavky", os.path.join(base, "orders.csv"),
                              "--out", out)
                self.assertEqual(rc, 0, log[-600:])
                self.assertNotIn("DaysMismatch", log)
                self.assertNotIn("PartialWriteoffMonth", log)
                csvs = [os.path.join(dp, f) for dp, _d, fs in os.walk(out) for f in fs if f.endswith("_payments.csv")]
                with open(csvs[0], encoding="utf-8-sig") as fh:
                    self.assertIn(cur, fh.read())


class DocsTests(unittest.TestCase):
    def test_readmes_have_required_sections_and_links_resolve(self):
        need = {"README.md": ("Quick start", "Input data", "FAQ", "Known limitations", "docs/img/"),
                "README.uk.md": ("Швидкий старт", "Вхідні дані", "Часті питання", "Відомі обмеження", "docs/img/"),
                "README.zh-CN.md": ("快速开始", "输入数据", "常见问题", "已知限制", "docs/img/")}
        for f, words in need.items():
            with open(os.path.join(ROOT, f), encoding="utf-8") as fh:
                text = fh.read()
            for w in words:
                self.assertIn(w, text, f)
            self.assertIn(VERSION, text, f)
            for link in re.findall(r"\]\(([^)#]+)(?:#[^)]*)?\)", text):
                if "://" not in link:
                    self.assertTrue(os.path.exists(os.path.join(ROOT, link)), (f, link))
        with open(os.path.join(ROOT, "docs", "README.md"), encoding="utf-8") as fh:
            for link in re.findall(r"\]\(([^)#]+)\)", fh.read()):
                self.assertTrue(os.path.exists(os.path.join(ROOT, "docs", link)), link)

    def test_public_history_is_one_release(self):
        self.assertEqual(VERSION, "0.1.1")
        self.assertEqual([h[0] for h in HISTORY[:2]], ["0.1.1", "0.1.0"])
        for f in ("CHANGELOG.md", "CHANGE_SUMMARY.md", "CURRENT_STATE.md"):
            with open(os.path.join(ROOT, f), encoding="utf-8") as fh:
                text = fh.read()
            self.assertNotRegex(text, r"(?i)internal (tool|version)|1\.33\.3", f)

    def test_english_catalog_has_no_chinese(self):
        with open(os.path.join(ROOT, "foilcast", "locales", "strings", "en.json"), encoding="utf-8") as fh:
            data = json.load(fh)
        bad = [k[:40] for k, v in data.items() if isinstance(v, str) and re.search(r"[\u4e00-\u9fff]", v)]
        self.assertEqual(bad, [])

    def test_repository_files(self):
        for f in (".github/CODEOWNERS", ".github/pull_request_template.md", ".github/ISSUE_TEMPLATE/bug_report.yml",
                  ".github/ISSUE_TEMPLATE/feature_request.yml", ".github/ISSUE_TEMPLATE/config.yml",
                  ".github/workflows/ci.yml", "docs/RELEASE.md", "docs/REPOSITORY.md"):
            self.assertTrue(os.path.isfile(os.path.join(ROOT, f)), f)


class ReleaseToolTests(unittest.TestCase):
    def test_portable_smoke_replaces_non_utf8_output(self):
        from unittest.mock import patch
        from tools import make_release as MR

        run = subprocess.run

        def run_exe(_command, **kwargs):
            script = f"import sys; print({VERSION!r}); sys.stdout.flush(); sys.stdout.buffer.write(b'\\x98')"
            return run([PY, "-c", script], capture_output=True, text=True,
                       errors=kwargs.get("errors"), timeout=kwargs.get("timeout"))

        with patch.object(MR.platform, "system", return_value="Windows"), \
                patch.object(MR.subprocess, "run", side_effect=run_exe):
            rows = MR.portable_smoke("synthetic")
        self.assertEqual([row[1] for row in rows], ["PASS", "PASS"])

    def test_portable_zip_has_unique_members_and_keeps_added_files(self):
        from unittest.mock import patch
        from tools import make_release as MR

        with tempfile.TemporaryDirectory(prefix="foilcast_portable_") as tmp:
            portable = os.path.join(tmp, "portable")
            out = os.path.join(tmp, "out")
            os.makedirs(os.path.join(portable, "_internal"))
            os.makedirs(out)
            for name in ("FoilCast.exe", "FoilCast_DEBUG.exe", "FoilCastUpdater.exe"):
                with open(os.path.join(portable, name), "wb") as fh:
                    fh.write(b"synthetic executable")
            with open(os.path.join(portable, "README.md"), "wb") as fh:
                fh.write(b"stale bundled readme")

            with patch.object(MR.PR, "check_build"):
                zpath, top = MR.build_portable(portable, out, "0.1.0")

            with zipfile.ZipFile(zpath) as archive:
                names = archive.namelist()
                self.assertEqual(len(names), len(set(names)))
                readme = f"{top}/README.md"
                self.assertEqual(archive.namelist().count(readme), 1)
                with open(os.path.join(ROOT, "README.md"), "rb") as fh:
                    self.assertEqual(archive.read(readme), fh.read())

    def test_unpack_and_check_rejects_duplicate_members(self):
        from tools import make_release as MR

        with tempfile.TemporaryDirectory(prefix="foilcast_duplicate_") as tmp:
            zpath = os.path.join(tmp, "duplicate.zip")
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", UserWarning)
                with zipfile.ZipFile(zpath, "w") as archive:
                    archive.writestr("FoilCast-0.1.0/README.md", b"first")
                    archive.writestr("FoilCast-0.1.0/README.md", b"second")
            extracted, _base, errors = MR.unpack_and_check(zpath, ())
            try:
                self.assertIn("duplicate member: FoilCast-0.1.0/README.md", errors)
                self.assertEqual(os.listdir(extracted), [])
            finally:
                shutil.rmtree(extracted)

    def test_sums_signature_and_tamper(self):
        from tools import gen_keys, verify_release as VR
        from tools.sign_release import sign_bytes, load_private_key
        from foilcast.engine import updates as U
        t = tempfile.mkdtemp(prefix="foilcast_sums_")
        kf = os.path.join(t, "keys.json")
        _kid, key = gen_keys.generate(os.path.join(t, "k"), keys_file=kf)
        keys = U.load_trusted_keys(kf)
        rel = os.path.join(t, "rel")
        os.makedirs(rel)
        with open(os.path.join(rel, "a.zip"), "wb") as fh:
            fh.write(b"payload")
        data = f"{VR.sha256_file(os.path.join(rel, 'a.zip'))}  a.zip\n".encode()
        open(os.path.join(rel, VR.SUMS), "wb").write(data)
        open(os.path.join(rel, VR.SUMS_SIG), "wb").write(sign_bytes(data, load_private_key(key)))
        self.assertTrue(all(r[0] == "PASS" for r in VR.verify(rel, keys)))
        open(os.path.join(rel, "a.zip"), "wb").write(b"changed")
        self.assertEqual([r[0] for r in VR.verify(rel, keys)][1], "FAIL")
        open(os.path.join(rel, VR.SUMS), "wb").write(data.replace(b"a.zip", b"b.zip"))
        with self.assertRaises(U.UpdateError):
            VR.verify(rel, keys)


if __name__ == "__main__":
    unittest.main()
