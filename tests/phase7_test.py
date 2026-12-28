"""Фаза 7 (0.8.0): звіт без Excel — HTML (один файл) і CSV; збіг значень з XLSX; LibreOffice; відкриття рядка за інтерфейсом;
локалізація «Умови_обробки» / «Проблеми». Дані — СИНТЕТИЧНІ. Запуск: python tests/phase7_test.py"""
import datetime as dt
import os
import re
import shutil
import sys
import tempfile
import unittest
import warnings

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()
warnings.filterwarnings("ignore")

import openpyxl  # noqa: E402

from foilcast import i18n, opener  # noqa: E402
from foilcast.engine import compat, exports, run_processing, terms  # noqa: E402
from tests.import_test import TODAY, make_legacy_xlsx  # noqa: E402

LANGS = ("uk", "en", "zh-CN")
CY = re.compile("[А-Яа-яІіЇїЄєҐґ]")
_RUNS = {}


def run(lang):
    if lang not in _RUNS:
        t = tempfile.mkdtemp(prefix="fc7_")
        x = make_legacy_xlsx(os.path.join(t, "in"))
        r = run_processing(x, os.path.join(t, "out"), overrides={**TODAY, "language": {"report": lang}})
        assert r.get("output_path"), r
        _RUNS[lang] = (t, r)
    return _RUNS[lang][1]


def norm(v):
    """Значення клітинки -> рядок як у CSV (спільна нормалізація для порівняння)."""
    return exports.csv_value(v)


def close(a, b):
    if a == b:
        return True
    try:
        return abs(float(a) - float(b)) <= 1e-6 * max(1.0, abs(float(a)))
    except ValueError:
        return False


class ExportsMatchXlsx(unittest.TestCase):
    def test_csv_equals_xlsx_tables(self):
        for lang in LANGS:
            r = run(lang)
            ex = r["exports"]
            self.assertTrue(ex and ex["html"] and os.path.isfile(ex["html"]), lang)
            self.assertEqual(set(ex["csv"]), set(exports.CSV_SHEETS), lang)
            tables = {t.sid: t for t in exports.read_tables(r["output_path"], lang)}
            for sid, p in ex["csv"].items():
                t = tables[sid]
                got = exports.read_csv(p)
                ks = exports.csv_columns(t)
                hd = exports.csv_header(t) if t.header else []
                exp = ([[hd[k] for k in ks]] if t.header else []) + [[norm(row[k]) for k in ks] for row in t.rows[t.header:]]
                self.assertEqual(len(got), len(exp), (lang, sid))
                for i, (a, b) in enumerate(zip(got, exp)):
                    self.assertEqual(len(a), len(b), (lang, sid, i))
                    for k, (x, y) in enumerate(zip(a, b)):
                        self.assertTrue(close(x, y), (lang, sid, i, k, x, y))
                # шапка CSV — без порожніх назв колонок
                if t.header:
                    self.assertTrue(all(h.strip() and not h.startswith("#") for h in got[0]), (lang, sid, got[0]))

    def test_html_equals_xlsx_tables(self):
        """Кожен непорожній рядок даних XLSX = рядок HTML: числа — за data-v, текст — дослівно, дати — за ISO у data-v."""
        for lang in LANGS:
            r = run(lang)
            tables = {t.sid: t for t in exports.read_tables(r["output_path"], lang)}
            parsed = exports.parse_html_tables(r["exports"]["html"])
            for sid in exports.HTML_SHEETS:
                if sid not in tables:
                    continue
                t = tables[sid]
                data = [row for row in t.rows[t.header:] if t.header or any(v not in (None, "") for v in row)]
                hrows = parsed[sid][len(parsed[sid]) - len(data):] if data else []
                self.assertEqual(len(hrows), len(data), (lang, sid))
                for row_x, row_h in zip(data, hrows):
                    self.assertEqual(len(row_x), len(row_h), (lang, sid))
                    for v, c in zip(row_x, row_h):
                        if isinstance(v, bool) or v is None:
                            continue
                        if isinstance(v, (int, float)):
                            self.assertTrue(close(c["v"], v), (lang, sid, v, c))
                        elif isinstance(v, dt.datetime):
                            self.assertEqual(c["v"][:10], v.date().isoformat(), (lang, sid))
                        elif isinstance(v, str):
                            self.assertEqual(c["t"], v, (lang, sid))

    def test_no_unevaluated_formulas(self):
        for lang in LANGS:
            self.assertEqual(run(lang)["exports"]["unevaluated"], 0, lang)

    def test_html_self_contained(self):
        for lang in LANGS:
            p = run(lang)["exports"]["html"]
            s = open(p, encoding="utf-8").read()
            self.assertNotRegex(s, r'(src|href)\s*=\s*["\']?(https?:|//)', lang)
            self.assertNotIn("@import", s)
            self.assertNotRegex(s, r"url\((?!data:)", lang)
            self.assertRegex(s, r"<html lang=\"" + {"uk": "uk", "en": "en", "zh-CN": "zh-Hans-CN"}[lang] + "\"")
            self.assertEqual("@font-face" in s, lang == "zh-CN", lang)

    def test_html_localized_titles(self):
        for lang in LANGS:
            s = open(run(lang)["exports"]["html"], encoding="utf-8").read()
            for sid in ("summary", "problems", "conditions"):
                self.assertIn(terms.safe_sheet_name(terms.label_in("sheet." + sid, lang)), s, (lang, sid))
            if lang != "uk":
                for w in ("Пошук", "Клік по заголовку", "Копія звіту"):
                    self.assertNotIn(w, s, (lang, w))

    def test_summary_vs_libreoffice_recalc(self):
        """Незалежна перевірка обчислювача: LibreOffice перераховує «Зведення». Розбіжності допустимі ЛИШЕ в клітинках SUBTOTAL над
        згорнутими рядками в межах автофільтра (відома відмінність LibreOffice — у «Умови_обробки» є попередження)."""
        if not compat.soffice_path():
            self.skipTest("LibreOffice не встановлено (NOT RUN)")
        r = run("en")
        lo = compat.libreoffice_roundtrip(r["output_path"])
        try:
            self.assertNotIn("failed", lo)
            self.assertEqual(lo["errors"], [])
            self.assertEqual(lo["lost"], [])
            name = terms.safe_sheet_name(terms.label_in("sheet.summary", "en"))
            ws = openpyxl.load_workbook(r["output_path"])[name]
            known = compat.affected_by_hidden_subtotals(ws)
            wsv = openpyxl.load_workbook(lo["path"], data_only=True)[name]
            t = {x.sid: x for x in exports.read_tables(r["output_path"], "en")}["summary"]
            n, diff = 0, set()
            for i, rn in enumerate(t.row_numbers):
                for k, c in enumerate(t.columns):
                    v, ref = t.rows[i][k], wsv.cell(rn, c).value
                    if isinstance(v, (int, float)) and not isinstance(v, bool) or isinstance(ref, (int, float)):
                        n += 1
                        if not close(norm(v) or "0", norm(ref) or "0"):
                            diff.add(ws.cell(rn, c).coordinate)
            self.assertGreater(n, 10)
            self.assertTrue(diff <= known, sorted(diff - known))
            # з розгорнутими групами LibreOffice дає ті самі значення, що й обчислювач експорту
            for d in ws.row_dimensions.values():
                d.hidden = False
            p2 = os.path.join(os.path.dirname(r["output_path"]), "expanded.xlsx")
            ws.parent.save(p2)
            lo2 = compat.libreoffice_roundtrip(p2)
            wsv2 = openpyxl.load_workbook(lo2["path"], data_only=True)[name]
            bad = [(rn, c) for i, rn in enumerate(t.row_numbers) for k, c in enumerate(t.columns)
                   if isinstance(t.rows[i][k], (int, float)) and not close(norm(t.rows[i][k]) or "0", norm(wsv2.cell(rn, c).value) or "0")]
            self.assertEqual(bad, [])
            shutil.rmtree(lo2.get("workdir", ""), ignore_errors=True)
        finally:
            shutil.rmtree(lo.get("workdir", ""), ignore_errors=True)

    def test_libreoffice_warning_in_conditions(self):
        r = run("uk")
        f = compat.workbook_features(openpyxl.load_workbook(r["output_path"]), r["output_path"])
        self.assertGreater(f["subtotal_hidden_in_filter"], 0)
        i18n.set_language("uk", "report")
        self.assertIn("згорнутими партіями", compat.conditions_note(f, ("html",)))
        # і в самій книзі («Умови_обробки» мовою звіту)
        ws = openpyxl.load_workbook(r["output_path"])[terms.safe_sheet_name(terms.label_in("sheet.conditions", "uk"))]
        self.assertTrue(any("згорнутими партіями" in str(c.value) for row in ws.iter_rows() for c in row))


class Localization(unittest.TestCase):
    def test_service_sheets_no_untranslated_ui_text(self):
        """«Умови_обробки» і «Проблеми» en / zh-CN: кирилиця лише в лапках (назви колонок / аркушів джерела) або в даних джерела."""
        allowed = set()
        for lang in ("en", "zh-CN"):
            r = run(lang)
            wb = openpyxl.load_workbook(r["output_path"])
            for sid in ("conditions", "problems"):
                ws = wb[terms.safe_sheet_name(terms.label_in("sheet." + sid, lang))]
                for row in ws.iter_rows():
                    for c in row:
                        v = c.value
                        if not isinstance(v, str) or not CY.search(v):
                            continue
                        rest = re.sub(r"[\"«“「][^\"»”」]*[\"»”」]", "", v)
                        rest = re.split(r"Rules:|规则：", rest)[0]          # далі — перелік назв груп з шаблону винятків (дані)
                        if sid == "conditions" and c.column == 1:
                            # назви колонок вхідного файла (ліва колонка блоку «Колонки джерела»)
                            continue
                        if sid == "problems" and (c.column == 8 or not CY.search(rest)):   # H — назва колонки вхідного файла
                            continue
                        allowed.add((lang, sid, c.coordinate, v[:80])) if CY.search(rest) and not self._data_text(rest) else None
        for a in sorted(allowed):
            print("UNTRANSLATED?", a)
        self.assertEqual(sorted(allowed), [])

    @staticmethod
    def _data_text(rest):
        """Текст, що походить з даних синтетичного джерела (назви груп / аркушів / правил), а не з інтерфейсу."""
        data = ("Материалы", "Папір", "Фольга", "напівфабрикат", "Напівфабрикат", "Позиції для розрахунків", "Матеріал замовника", "Зведена таблиця по заявкам", "КОМПАНІЯ",
                "Внутренний код ТМЦ", "Кол-во", "Стоимость", "Остаток", "Зарезервировано", "Свободный остаток", "Цена",
                "Дата операции", "Багатошаровий", "Моноплівка", "Папір ламінований")
        r = rest
        for d in data:
            r = r.replace(d, "")
        return not CY.search(r)

    def test_profile_names_follow_report_language(self):
        """Назва посередника, збережена в settings.json українською, у звіті en показується англійською (0.8.0)."""
        i18n.set_language("en", "report")
        try:
            self.assertEqual(i18n.localize_tree({"x": "(Intermediary - виробник)"}, "en")["x"], "(Intermediary - manufacturer)")
            self.assertEqual(i18n.localize_tree({"x": "Intermediary - 制造商"}, "uk")["x"], "Intermediary - виробник")
        finally:
            i18n.set_language("uk", "report")


class Opener(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.mkdtemp()
        self.f = os.path.join(self.t, "r.xlsx")
        open(self.f, "wb").close()

    def test_default_non_windows(self):
        calls = []
        o = opener.DefaultOpener(launcher=lambda p: calls.append(p) or True, platform="linux")
        r = o.open_at(self.f, "Problems", 7)
        self.assertTrue(r.ok)
        self.assertEqual(r.clipboard, "Problems!A7")
        self.assertEqual(calls, [self.f])

    def test_default_no_app(self):
        def boom(p):
            raise OSError("no xdg-open")
        r = opener.DefaultOpener(launcher=boom, platform="linux").open_at(self.f, "S", 3)
        self.assertFalse(r.ok)
        self.assertEqual(r.clipboard, "S!A3")
        self.assertIn(self.f, r.message)

    def test_windows_com_ok(self):
        seen = []
        o = opener.WindowsExcelOpener(runner=lambda a: seen.append(a) or 0,
                                      fallback=opener.DefaultOpener(launcher=lambda p: True, platform="win32"))
        r = o.open_at(self.f, "Пла'н", 12)
        self.assertTrue(r.ok)
        self.assertEqual(r.method, "excel_com")
        cmd = seen[0][-1]
        self.assertIn("'Пла''н'", cmd)
        self.assertIn("Range('A12')", cmd)

    def test_windows_com_fail_falls_back(self):
        """Немає Excel: PowerShell повертає ненульовий код -> відкат (файл програмою за замовчуванням + адреса в буфер)."""
        fb = []
        o = opener.WindowsExcelOpener(runner=lambda a: 1,
                                      fallback=opener.DefaultOpener(launcher=lambda p: fb.append(p) or True, platform="win32"))
        r = o.open_at(self.f, "S", 2)
        self.assertEqual(r.method, "default")
        self.assertEqual(fb, [self.f])
        self.assertEqual(r.clipboard, "S!A2")

    def test_windows_no_powershell(self):
        def nope(a):
            raise FileNotFoundError("powershell")
        r = opener.WindowsExcelOpener(runner=nope, fallback=opener.DefaultOpener(launcher=lambda p: True,
                                                                                    platform="win32")).open_at(self.f)
        self.assertEqual(r.method, "default")

    def test_missing_file(self):
        self.assertFalse(opener.DefaultOpener(launcher=lambda p: True).open_at(os.path.join(self.t, "x.xlsx")).ok)


class Compat(unittest.TestCase):
    def test_features_and_note(self):
        r = run("en")
        f = compat.workbook_features(openpyxl.load_workbook(r["output_path"]), r["output_path"])
        self.assertTrue(f.get("dynamic_print_area"))
        note = compat.conditions_note(f, ("html", "csv"))
        self.assertIn("WPS", note)
        self.assertIn("HTML + CSV", note)
        self.assertFalse(CY.search(note))


if __name__ == "__main__":
    res = unittest.main(exit=False, verbosity=1).result
    for t, _r in _RUNS.values():
        shutil.rmtree(t, ignore_errors=True)
    sys.exit(0 if res.wasSuccessful() else 1)
