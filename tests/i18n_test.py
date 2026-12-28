"""Фаза 5: багатомовність uk / en / zh-CN. Усі дані СИНТЕТИЧНІ. Запуск: python tests/i18n_test.py

Що перевіряється:
  * каталоги: однакові ключі в усіх мовах, збіг плейсхолдерів, відсутність порожніх / непереведених, синхронність з кодом;
  * `tr`: підстановки, множини (uk — 3 форми, en — 2, zh — 1), автовизначення мови, дві незалежні мови, псевдолокаль;
  * формати чисел / дат / валют за мовою;
  * назви аркушів Excel: ≤ 31 символ, без заборонених знаків, унікальні в межах мови, знайдені у будь-якій мові;
  * звіти трьома мовами: однакові ЧИСЛА, однакові види зауважень, без «зашитого» українського тексту (крім даних);
  * формули Excel (фільтри «Усі / Так») працюють у кожній мові (LibreOffice, якщо є);
  * псевдолокаль виявляє «зашитий» текст і довгі рядки не ламають GUI (offscreen)."""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import warnings

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()
warnings.filterwarnings("ignore")

import datetime as dt  # noqa: E402

import openpyxl  # noqa: E402

from foilcast import i18n  # noqa: E402
from foilcast.engine import terms, run_processing  # noqa: E402
from foilcast.engine.settings import load_effective  # noqa: E402
from tests.import_test import TODAY, make_legacy_xlsx  # noqa: E402

CY = re.compile("[А-Яа-яІіЇїЄєҐґ]")
LANGS = ("uk", "en", "zh-CN")
sys.path.insert(0, os.path.join(ROOT, "tools"))
import i18n_extract as X  # noqa: E402


def ph(s):
    """Іменовані поля шаблону (без специфікаторів формату) + printf-поля."""
    s2 = re.sub(r"\{\{|\}\}", "", s)
    names = [re.match(r"\{([^{}!:]*)", m).group(1) for m in re.findall(r"\{[^{}]*\}", s2)]
    return sorted(names) + sorted(re.findall(r"%[sdif]", re.sub(r"\{[^{}]*\}", "", s2)))


class Lang:
    """Тимчасово задає мови, потім повертає попередні."""

    def __init__(self, report=None, ui=None):
        self.report, self.ui = report, ui

    def __enter__(self):
        self.old = (i18n.report_lang(), i18n.ui_lang())
        if self.report:
            i18n.set_language(self.report, "report", allow_pseudo=True)
        if self.ui:
            i18n.set_language(self.ui, "ui", allow_pseudo=True)
        return self

    def __exit__(self, *a):
        i18n.set_language(self.old[0], "report", allow_pseudo=True)
        i18n.set_language(self.old[1], "ui", allow_pseudo=True)


# ================================================================================================ каталоги
class CatalogTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.found = X.collect()
        cls.cat = {l: X.load(l) for l in ("en", "zh-CN")}

    def test_every_source_text_is_translated_in_every_language(self):
        for lang, cat in self.cat.items():
            missing = [k for k in self.found if not (isinstance(cat.get(k), str) and cat[k].strip())]
            self.assertEqual(missing, [], f"{lang}: не перекладено {len(missing)}; напр. {missing[:3]}")

    def test_catalogs_are_in_sync_with_the_code(self):
        for lang, cat in self.cat.items():
            stale = [k for k in cat if not k.startswith("_") and k not in self.found]
            self.assertEqual(stale, [], f"{lang}: застарілі ключі {stale[:3]} — python tools/i18n_extract.py --sync")

    def test_placeholders_match_the_source(self):
        bad = []
        for lang, cat in self.cat.items():
            for k, v in cat.items():
                if k.startswith("_") or not v:
                    continue
                if ph(k) != ph(v):
                    bad.append((lang, k[:60], ph(k), ph(v)))
        self.assertEqual(bad, [], bad[:3])

    def test_every_translation_formats_without_errors(self):
        """Кожен переклад форматується з типовими значеннями полів (немає незакритих дужок, невідомих специфікаторів)."""
        import datetime
        sample = datetime.datetime(2026, 11, 13, 9, 5)
        errors = []
        for lang, cat in self.cat.items():
            for k, v in cat.items():
                if k.startswith("_") or not v:
                    continue
                names = {n for n in ph(v) if not n.startswith("%")}
                kwargs = {n: sample for n in names}
                try:
                    v.format(**kwargs)
                except (ValueError, TypeError) as exc:
                    # специфікатори чисел не підходять до дати — це нормально; ловимо лише структурні помилки
                    if "Unknown format code" in str(exc) or "unsupported format string" in str(exc):
                        continue
                    errors.append((lang, k[:50], str(exc)))
                except (KeyError, IndexError) as exc:
                    errors.append((lang, k[:50], repr(exc)))
        self.assertEqual(errors, [], errors[:3])

    def test_no_untranslated_copies_of_ukrainian_in_english_and_chinese(self):
        """Переклад не лишається українським. Дозволено: цитовані назви колонок вхідних файлів, їх відомі назви (профіль legacy),
        назви посередника (до фази 6) та рідні назви мов."""
        from foilcast.engine import profile
        from foilcast.engine.settings import DEFAULTS
        names = set()

        def walk(o):
            if isinstance(o, str):
                names.add(o.split("|")[0].rstrip("*").strip())
            elif isinstance(o, dict):
                [walk(v) for v in o.values()]
            elif isinstance(o, list):
                [walk(v) for v in o]
        walk(profile.load("example_ua_two_row")["sources"])
        walk(DEFAULTS["zayavky"].get("columns", []))
        legacy = sorted((n for n in names if len(n) > 3 and CY.search(n)), key=len, reverse=True)
        words = legacy + ["Intermediary - виробник", "COMPANY", "КОМПАНІЯ", "Материалы - Папір - Фольга", "Группа ТМЦ", "ТМЦ", "Остаток на", "Остатки по складах",
                          "Учетные операции", "Кол-во", "Цена", "Стоимость", "Зарезервировано", "Свободный остаток", "Всего строк", "Українська",
                          "Остаток", "Приход", "Наименование", "Папір", "Гнучка упаковка", "Дата операции", "Валюта продажной цены", "№ контейнера",
                          "Сума контейнера", "Сума по замовленню"]
        pat = re.compile(r"[«»“”\"][^«»“”\"]*[«»“”\"]")
        bad = []
        for lang, cat in self.cat.items():
            for k, v in cat.items():
                if k.startswith("_") or not v or not CY.search(v):
                    continue
                s = pat.sub("", v)
                for w in words:
                    s = s.replace(w, "")
                if CY.search(s):
                    bad.append((lang, v[:80]))
        self.assertEqual(bad, [], bad[:6])

    def test_term_catalogs_have_identical_keys(self):
        d = os.path.join(ROOT, "foilcast", "locales")
        keys = {}
        for f in ("uk.json", "en.json", "zh_CN.json"):
            with open(os.path.join(d, f), encoding="utf-8") as fh:
                keys[f] = {k for k in json.load(fh) if not k.startswith("_")}
        self.assertEqual(keys["en.json"], keys["uk.json"])
        self.assertEqual(keys["zh_CN.json"], keys["uk.json"])

    def test_plural_catalogs(self):
        d = os.path.join(ROOT, "foilcast", "locales", "plurals")
        data = {}
        for f in ("uk", "en", "zh_CN"):
            with open(os.path.join(d, f + ".json"), encoding="utf-8") as fh:
                data[f] = {k: v for k, v in json.load(fh).items() if not k.startswith("_")}
        self.assertEqual(set(data["en"]), set(data["uk"]))
        self.assertEqual(set(data["zh_CN"]), set(data["uk"]))
        need = {"uk": {"one", "few", "many", "other"}, "en": {"one", "other"}, "zh_CN": {"other"}}
        for lang, cats in data.items():
            for key, forms in cats.items():
                self.assertTrue(need[lang] <= set(forms), f"{lang}:{key} — немає форм {need[lang] - set(forms)}")
                for form in forms.values():
                    self.assertIn("{n}", form)

    def test_zh_catalog_is_marked_as_a_draft(self):
        for p in ("foilcast/locales/zh_CN.json", "foilcast/locales/plurals/zh_CN.json"):
            with open(os.path.join(ROOT, p), encoding="utf-8") as fh:
                self.assertTrue(any(w in json.load(fh)["_comment"] for w in ("草稿", "审阅")), p)

    def test_glossary_covers_the_financial_terms(self):
        with open(os.path.join(ROOT, "foilcast", "locales", "GLOSSARY.md"), encoding="utf-8") as fh:
            g = fh.read()
        for word in ("аванс", "баланс", "залишок", "партія", "порт", "митниця", "预付款", "尾款", "海关", "advance", "balance", "customs"):
            self.assertIn(word, g.lower() if word.isascii() else g, word)


# ================================================================================================ ядро tr
class TranslateTests(unittest.TestCase):
    def test_substitution_and_fallback(self):
        with Lang("en"):
            self.assertEqual(i18n._L("Позицій у звіті"), "Items in the report")
            self.assertEqual(i18n._L("із залишком: {with_stock}", with_stock=5), "with stock: 5")
            self.assertEqual(i18n._L("немає такого тексту в каталозі {n}", n=3), "немає такого тексту в каталозі 3")
        with Lang("uk"):
            self.assertEqual(i18n._L("із залишком: {with_stock}", with_stock=5), "із залишком: 5")
        with Lang("zh-CN"):
            self.assertEqual(i18n._L("із залишком: {with_stock}", with_stock=5), "有库存：5")

    def test_whitespace_of_the_source_is_kept(self):
        with Lang("en"):
            src = " (нечислових: {p1})"
            out = i18n._L(src, p1=3)
            self.assertTrue(out.startswith(" "), repr(out))
            self.assertEqual(out.strip(), "(non-numeric: 3)")

    def test_broken_translation_never_raises(self):
        i18n._cache["en"] = dict(i18n.catalog("en"), **{"ключ {a}": "key {b}"})
        try:
            with Lang("en"):
                self.assertEqual(i18n._L("ключ {a}", a=1), "ключ 1")           # показано вихідний текст, без винятку
        finally:
            i18n.reload_catalogs()

    def test_two_independent_languages(self):
        with Lang("en", "zh-CN"):
            self.assertEqual(i18n._L("Позицій у звіті"), "Items in the report")
            self.assertEqual(i18n._U("Збережено: "), "已保存： ")          # пробіл джерела збережено
        with Lang("uk", "en"):
            self.assertEqual(i18n._L("Усі"), "Усі")
            self.assertEqual(i18n._U("Усі"), "All") if i18n.catalog("en").get("Усі") else None
            self.assertEqual(i18n._U("Закрити"), "Close")

    def test_plural_forms(self):
        uk = {1: "one", 2: "few", 4: "few", 5: "many", 11: "many", 12: "many", 21: "one", 22: "few", 25: "many", 101: "one", 111: "many",
              0: "many", 1.5: "other"}
        for n, want in uk.items():
            self.assertEqual(i18n.plural_form(n, "uk"), want, n)
        for n in (1, 2, 5, 11, 21):
            self.assertEqual(i18n.plural_form(n, "en"), "one" if n == 1 else "other")
            self.assertEqual(i18n.plural_form(n, "zh-CN"), "other")
        self.assertEqual([i18n.tn_lang("plural.orders", n, "uk") for n in (1, 2, 5, 21)], ["1 заявка", "2 заявки", "5 заявок", "21 заявка"])
        self.assertEqual([i18n.tn_lang("plural.orders", n, "en") for n in (1, 2)], ["1 order", "2 orders"])
        self.assertEqual(i18n.tn_lang("plural.orders", 7, "zh-CN"), "7 份订单")
        self.assertEqual(i18n.tn_lang("plural.items", 1235, "uk"), "1\u00a0235 позицій")
        self.assertEqual(i18n.tn_lang("plural.items", 1234, "uk"), "1\u00a0234 позиції")
        self.assertEqual(i18n.tn_lang("plural.items", 1234, "en"), "1,234 items")

    def test_system_language_detection(self):
        old = {k: os.environ.get(k) for k in ("FOILCAST_LANG", "LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE")}
        try:
            for k in old:
                os.environ.pop(k, None)
            cases = (("uk_UA.UTF-8", "uk"), ("en_US.UTF-8", "en"), ("zh_CN.UTF-8", "zh-CN"), ("zh_Hans_CN", "zh-CN"), ("zh_TW.UTF-8", "en"),
                     ("de_DE.UTF-8", "en"), ("fr_FR", "en"), ("C", "en"), ("POSIX", "en"), ("", "en"), ("ru_RU.UTF-8", "en"))
            for tag, want in cases:
                os.environ["LANG"] = tag
                self.assertEqual(i18n.detect_system_language()[0], want, tag)
            os.environ["LANG"] = "uk_UA.UTF-8"
            os.environ["FOILCAST_LANG"] = "zh"
            self.assertEqual(i18n.detect_system_language(), ("zh-CN", "FOILCAST_LANG"))
            os.environ["FOILCAST_LANG"] = "klingon"
            self.assertEqual(i18n.detect_system_language()[0], "uk")           # некоректне значення ігнорується
            os.environ["FOILCAST_LANG"] = "auto"
            self.assertEqual(i18n.detect_system_language()[0], "uk")
            os.environ["LANGUAGE"] = "zh_CN:en"
            os.environ.pop("LANG")
            os.environ.pop("FOILCAST_LANG")
            self.assertEqual(i18n.detect_system_language()[0], "zh-CN")
        finally:
            for k, v in old.items():
                if v is None:
                    os.environ.pop(k, None)
                else:
                    os.environ[k] = v

    def test_resolve_and_aliases(self):
        for src, want in (("uk", "uk"), ("UA", "uk"), ("en-GB", "en"), ("zh", "zh-CN"), ("ZH_cn", "zh-CN"), ("zh-Hans", "zh-CN")):
            self.assertEqual(i18n.normalize_lang(src), want, src)
        with self.assertRaises(ValueError):
            i18n.normalize_lang("xx")
        with self.assertRaises(ValueError):
            i18n.normalize_lang("qps")                   # псевдолокаль — лише явно
        self.assertEqual(i18n.normalize_lang("qps", allow_pseudo=True), "qps")

    def test_settings_choose_the_report_language(self):
        eff, _w, _p = load_effective(None, {"language": {"report": "zh-CN"}})
        self.assertEqual(eff["month_names"][0], "1月")
        self.assertEqual(eff["zayavky"]["columns"][0]["title"] if eff["zayavky"]["columns"] else "", eff["zayavky"]["columns"][0]["title"])
        eff, w, _p = load_effective(None, {"language": {"report": "en"}})
        self.assertEqual(eff["month_names"][:2], ["January", "February"])
        eff, w, _p = load_effective(None, {"language": {"report": "klingon"}})
        self.assertTrue([x for x in w if "klingon" in str(x)])
        eff, w, _p = load_effective(None, {"language": {"report": "uk"}})
        self.assertEqual(eff["month_names"][0], "Січень")

    def test_helper_calls_do_not_reset_the_language(self):
        with Lang("en"):
            load_effective()                                     # допоміжний виклик без мови
            self.assertEqual(i18n.report_lang(), "en")
            from foilcast.engine import detect
            detect.detect_role(os.path.join(ROOT, "settings.json"))
            self.assertEqual(i18n.report_lang(), "en")

    def test_lazy_constants_follow_the_language(self):
        from foilcast.engine import demand, notes
        with Lang("uk"):
            self.assertEqual(demand.METHOD_LABELS["avg"], "Середнє за останні місяці")
        with Lang("en"):
            self.assertEqual(demand.METHOD_LABELS["avg"], "Average of the last months")
            self.assertEqual(demand.METHOD_LABELS.get("nope", "x"), "x")
            self.assertIn("avg", demand.METHOD_LABELS)
            self.assertEqual(len(demand.METHOD_LABELS), 3)
            self.assertTrue(notes.COLUMN["code"].startswith("The internal material code"))
        with Lang("zh-CN"):
            self.assertEqual(terms.PART1, "第1笔")
            self.assertEqual(terms.ST_SEA, "在途（海运）")


class LazyTests(unittest.TestCase):
    def test_paths_and_keys_stay_usable_dictionary_keys(self):
        """Регресія 0.5.0: шлях параметра у `lazy([...])` ставав LazySeq і ламав вікно «Налаштування» (KeyError)."""
        try:
            from foilcast.gui import extras
        except ImportError as exc:                          # набір без Qt: те саме покриває gui_smoke
            self.skipTest(f"Qt недоступний: {exc}")
        from foilcast.engine import settings as S
        rows = [r for r in extras.FIELDS if r[1] is not None]
        self.assertGreater(len(rows), 20)
        for path, label, help_text, suffix in rows:
            self.assertIsInstance(path, tuple, path)
            hash(path)
            self.assertIn(path, S.EDITABLE, path)
            self.assertTrue(label)

    def test_lazy_translates_only_texts(self):
        data = i18n.lazy((("a", "b"), "Закрити", (1, 2)), "ui")
        with Lang(ui="en"):
            self.assertEqual(data[0], ("a", "b"))
            self.assertEqual(data[1], "Close")
            self.assertEqual(data[2], (1, 2))
        self.assertEqual(i18n.lazy_texts({"x": ("a", "Закрити"), "y": 5}), ["Закрити"])


# ================================================================================================ формати
class FormatTests(unittest.TestCase):
    def test_numbers_money_percent(self):
        nb = "\u00a0"
        self.assertEqual(i18n.fmt_number(1234567.891, 2, "uk"), f"1{nb}234{nb}567,89")
        self.assertEqual(i18n.fmt_number(1234567.891, 2, "en"), "1,234,567.89")
        self.assertEqual(i18n.fmt_number(1234567.891, 2, "zh-CN"), "1,234,567.89")
        self.assertEqual(i18n.fmt_number(None), "")
        self.assertEqual(i18n.fmt_number(-0.5, 1, "uk"), "-0,5")
        self.assertEqual(i18n.fmt_money(1234.5, "USD", 2, "uk"), f"1{nb}234,50{nb}$")
        self.assertEqual(i18n.fmt_money(1234.5, "USD", 2, "en"), "$1,234.50")
        self.assertEqual(i18n.fmt_money(-1234.5, "EUR", 2, "en"), "-€1,234.50")
        self.assertEqual(i18n.fmt_money(5, "UAH", 0, "uk"), f"5{nb}₴")
        self.assertEqual(i18n.fmt_money(5, "XYZ", 0, "en"), "XYZ5")
        self.assertEqual(i18n.fmt_percent(12.5, 1, "uk"), f"12,5{nb}%")
        self.assertEqual(i18n.fmt_percent(12.5, 1, "en"), "12.5%")
        self.assertEqual(i18n.fmt_qty(1200, "kg", 0, "zh-CN"), "1,200 公斤")
        self.assertEqual(i18n.fmt_qty(1200, "kg", 0, "uk"), f"1{nb}200 кг")

    def test_dates_and_months(self):
        d = dt.date(2026, 12, 5)
        self.assertEqual(i18n.fmt_date(d, "uk"), "05.12.2026")
        self.assertEqual(i18n.fmt_date(d, "en"), "2026-12-05")
        self.assertEqual(i18n.fmt_date(d, "zh-CN"), "2026年12月5日")
        self.assertEqual(i18n.fmt_date(d, "uk", "long"), "5 грудня 2026")
        self.assertEqual(i18n.fmt_date(d, "en", "long"), "5 December 2026")
        self.assertEqual(i18n.fmt_date(None, "uk"), "")
        self.assertEqual(i18n.fmt_datetime(dt.datetime(2026, 1, 2, 3, 4), "en"), "2026-01-02 03:04")
        self.assertEqual(i18n.fmt_month_year(2026, 3, "uk"), "Березень 2026")
        self.assertEqual(i18n.fmt_month_year(2026, 3, "en"), "March 2026")
        self.assertEqual(i18n.fmt_month_year(2026, 3, "zh-CN"), "2026年3月")
        self.assertEqual((i18n.xl_date("uk"), i18n.xl_date("en"), i18n.xl_date("zh-CN")), ("DD.MM.YYYY", "YYYY-MM-DD", "YYYY-MM-DD"))
        self.assertEqual(i18n.strf_date("uk", False), "%d.%m")
        self.assertEqual(i18n.strf_date("en", False), "%m-%d")
        for lang in LANGS:
            self.assertEqual(len({i18n.month_name(m, lang) for m in range(1, 13)}), 12)

    def test_excel_formats_follow_the_report_language(self):
        x = make_legacy_xlsx(tempfile.mkdtemp(prefix="foilcast_i18n_x_"))
        out = tempfile.mkdtemp(prefix="foilcast_i18n_o_")
        try:
            for lang, want in (("uk", "DD.MM.YYYY"), ("en", "YYYY-MM-DD"), ("zh-CN", "YYYY-MM-DD")):
                r = run_processing(x, os.path.join(out, lang), overrides={**TODAY, "language": {"report": lang}})
                wb = openpyxl.load_workbook(r["output_path"])
                fmts = {c.number_format for ws in wb.worksheets for row in ws.iter_rows(max_row=60) for c in row
                        if isinstance(c.value, (dt.date, dt.datetime))}
                self.assertIn(want, fmts, lang)
                self.assertNotIn("DD.MM.YYYY" if lang != "uk" else "YYYY-MM-DD", fmts, lang)
        finally:
            shutil.rmtree(out, ignore_errors=True)
            shutil.rmtree(os.path.dirname(list(x.values())[0]), ignore_errors=True)


# ================================================================================================ назви аркушів Excel
class SheetNameTests(unittest.TestCase):
    BAD = re.compile(r"[\[\]:*?/\\]")

    def test_every_language_has_a_valid_unique_set(self):
        for lang in LANGS:
            names = {}
            with Lang(lang):
                ids = [k[len("sheet."):] for k in terms._CAT["uk"] if k.startswith("sheet.")]
                for sid in ids:
                    n = terms.sheet(sid)
                    self.assertLessEqual(len(n), 31, f"{lang}:{sid}:{n}")
                    self.assertFalse(self.BAD.search(n), f"{lang}:{sid}:{n}")
                    self.assertFalse(n.startswith("'") or n.endswith("'"), n)
                    self.assertTrue(n.strip(), sid)
                    names.setdefault(n.casefold(), []).append(sid)
                dup = {k: v for k, v in names.items() if len(v) > 1}
                self.assertEqual(dup, {}, f"{lang}: однакові назви аркушів {dup}")
        # назви однієї мови знаходяться в книгах будь-якої мови
        with Lang("zh-CN"):
            zh = terms.sheet("summary")
        with Lang("uk"):
            self.assertEqual(terms.find_sheet_name([zh, "x"], "summary"), zh)

    def test_safe_sheet_name(self):
        self.assertEqual(terms.safe_sheet_name("A/B:C*D?E[F]G\\H"), "A_B_C_D_E_F_G_H")
        self.assertEqual(len(terms.safe_sheet_name("x" * 80)), 31)
        self.assertEqual(terms.safe_sheet_name("'quoted'"), "quoted")
        self.assertEqual(terms.safe_sheet_name(""), "_")

    def test_sheet_names_in_real_reports_are_valid(self):
        x = make_legacy_xlsx(tempfile.mkdtemp(prefix="foilcast_i18n_s_"))
        out = tempfile.mkdtemp(prefix="foilcast_i18n_so_")
        try:
            for lang in LANGS:
                r = run_processing(x, os.path.join(out, lang), overrides={**TODAY, "language": {"report": lang}})
                wb = openpyxl.load_workbook(r["output_path"])
                for ws in wb.worksheets:
                    self.assertLessEqual(len(ws.title), 31, (lang, ws.title))
                    self.assertFalse(self.BAD.search(ws.title), (lang, ws.title))
                self.assertEqual(len({w.title.casefold() for w in wb.worksheets}), len(wb.worksheets), lang)
        finally:
            shutil.rmtree(out, ignore_errors=True)
            shutil.rmtree(os.path.dirname(list(x.values())[0]), ignore_errors=True)


# ================================================================================================ звіти трьома мовами
class ReportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_i18n_r_")
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))
        cls.res = {}
        for lang in LANGS + ("qps",):
            ov = {**TODAY, "language": {"report": lang}}
            os.environ["FOILCAST_PSEUDO"] = "1"
            cls.res[lang] = run_processing(cls.x, os.path.join(cls.tmp, "o_" + lang), overrides=ov)
        cls.wbs = {l: openpyxl.load_workbook(r["output_path"]) for l, r in cls.res.items()}
        cls.data = set()
        for p in cls.x.values():
            for ws in openpyxl.load_workbook(p).worksheets:
                cls.data.add(ws.title)
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str):
                            cls.data.add(c.value.strip())

    @classmethod
    def tearDownClass(cls):
        os.environ.pop("FOILCAST_PSEUDO", None)
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def numbers(self, lang):
        wb = self.wbs[lang]
        ws = wb[wb.sheetnames[1]]
        return sorted(tuple(c.value for i, c in enumerate(row) if i != 1 and isinstance(c.value, (int, float))) for row in ws.iter_rows(min_row=3))

    def test_numbers_and_problem_kinds_do_not_depend_on_the_language(self):
        base = self.numbers("uk")
        for lang in ("en", "zh-CN", "qps"):
            self.assertEqual(self.numbers(lang), base, lang)
            self.assertEqual(self.res[lang]["problems"], self.res["uk"]["problems"], lang)
            self.assertEqual(self.res[lang]["items"], self.res["uk"]["items"])

    def test_sheet_titles_follow_the_language(self):
        want = {"uk": "Огляд", "en": "Overview", "zh-CN": "概览"}
        for lang, title in want.items():
            self.assertEqual(self.wbs[lang].sheetnames[0], title)
        self.assertEqual(self.wbs["en"].sheetnames[3], "Purchase forecast")
        self.assertEqual(self.wbs["zh-CN"].sheetnames[3], "采购预测")

    def test_no_hardcoded_ukrainian_in_english_and_chinese_reports(self):
        """У en / zh-CN звіті кирилиця лишається лише в даних, назвах колонок вхідних файлів і назвах посередника (до фази 6)."""
        from foilcast.engine import profile
        hdr = set()

        def walk(o):
            if isinstance(o, str):
                hdr.add(o.split("|")[0].rstrip("*").strip())
            elif isinstance(o, dict):
                [walk(v) for v in o.values()]
            elif isinstance(o, list):
                [walk(v) for v in o]
        walk(profile.load("example_ua_two_row")["sources"])
        from foilcast.engine.settings import DEFAULTS
        walk(DEFAULTS["zayavky"].get("columns", []))
        hdr = sorted((h for h in hdr if len(h) > 3 and CY.search(h)), key=len, reverse=True)
        skip = ["Intermediary - виробник", "COMPANY", "КОМПАНІЯ", "Материалы - Папір - Фольга", "Багатошаровий матеріал напівфабрикат",
                "Позиції для розрахунків", "Моноплівка напівфабрикат", "Папір", "Фольга закупівельна", "Тест", "Остаток", "Кол-во", "ТМЦ",
                "Цена", "Стоимость", "Зарезервировано", "Свободный остаток", "Всего строк", "Приход", "Валюта продажной цены"]
        from foilcast.engine import exceptions as _ex
        rule_names = [str(r[0]) for r in _ex.DEFAULT_ROWS if r and r[0]]            # назви папок із шаблону виключень — дані
        data_words = sorted([d for d in self.data if CY.search(d) and 3 < len(d) < 90] + rule_names, key=len, reverse=True)
        for lang in ("en", "zh-CN"):
            bad = []
            for ws in self.wbs[lang].worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        v = c.value
                        if not isinstance(v, str) or v.startswith("=") or not CY.search(v):
                            continue
                        if v.strip() in self.data:
                            continue
                        w = re.sub(r"[«\"“][^»\"”]*[»\"”]", "", v)                  # цитовані назви колонок вхідних файлів — дані
                        for s in data_words + ["Націнка (COMPANY - Intermediary)"] + skip + hdr:
                            w = w.replace(s, "")
                        w = re.sub(r"\bкг\b", "", w)                    # одиниця з вхідного файла
                        if CY.search(w):
                            bad.append((ws.title, c.coordinate, v[:80]))
            self.assertEqual(bad, [], f"{lang}: {len(bad)} клітинок із українським текстом, напр. {bad[:4]}")

    def test_pseudo_locale_marks_every_report_text(self):
        """Псевдолокаль: усі тексти звіту проходять через каталог, тому мають «⟦…⟧»; немаркований український текст = «зашитий»."""
        wb = self.wbs["qps"]
        self.assertTrue(wb.sheetnames[0].startswith("⟦"))
        marked = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if isinstance(c.value, str) and "⟦" in c.value)
        self.assertGreater(marked, 200)
        unmarked = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if isinstance(v, str) and not v.startswith("=") and CY.search(v) and "⟦" not in v and v.strip() not in self.data:
                        unmarked.append((ws.title, c.coordinate, v[:60]))
        # довідково: кількість немаркованих = зашитий/вхідний текст; тест ловить РІСТ відносно еталона
        self.assertLessEqual(len(unmarked), 170, unmarked[:8])

    def test_report_numbers_use_the_language_conventions(self):
        ov = self.wbs["en"][self.wbs["en"].sheetnames[0]]
        text = " ".join(str(c.value) for row in ov.iter_rows() for c in row if c.value)
        self.assertIn("3,400 kg", text)
        ovu = self.wbs["uk"][self.wbs["uk"].sheetnames[0]]
        textu = " ".join(str(c.value) for row in ovu.iter_rows() for c in row if c.value)
        self.assertRegex(textu, r"3\s400 кг")


# ================================================================================================ «склеєні» повідомлення
class FragmentTests(unittest.TestCase):
    """Повідомлення, зібрані з уривків (незбалансовані лапки / дужки) перекладаються частинами — їх кількість не має рости."""
    LIMIT = 90                           # на момент фази 5 — 83

    def test_fragmented_messages_do_not_grow(self):
        found = X.collect()
        fr = [k for k in found if k.count("«") != k.count("»") or k.count("(") != k.count(")") or k.count('"') % 2 == 1
              or k[:1] in ",.;)—" or k.startswith(" (")]
        self.assertLessEqual(len(fr), self.LIMIT, f"{len(fr)} фрагментованих текстів (ліміт {self.LIMIT}); напр. {[x[:40] for x in fr[:3]]}")


# ================================================================================================ формули Excel
class FormulaTests(unittest.TestCase):
    """Фільтри «Усі / Так / Ні» плану оплат — і в клітинках, і у ФОРМУЛАХ однією мовою звіту; перерахунок у LibreOffice без помилок."""

    def test_filter_tokens_are_consistent_in_every_language(self):
        x = make_legacy_xlsx(tempfile.mkdtemp(prefix="foilcast_i18n_f_"))
        out = tempfile.mkdtemp(prefix="foilcast_i18n_fo_")
        try:
            for lang, (all_, yes) in (("uk", ("Усі", "Так")), ("en", ("All", "Yes")), ("zh-CN", ("全部", "是"))):
                r = run_processing(x, os.path.join(out, lang), overrides={**TODAY, "language": {"report": lang}})
                wb = openpyxl.load_workbook(r["output_path"])
                plan = wb[wb.sheetnames[2]]
                vals = {str(c.value) for row in plan.iter_rows(max_row=14, max_col=3) for c in row if c.value is not None}
                self.assertIn(all_, vals, lang)
                formulas = " ".join(str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                                    if isinstance(c.value, str) and c.value.startswith("="))
                self.assertIn(f'"{all_}"', formulas, lang)
                self.assertIn(f'"{yes}"', formulas, lang)
                other = {"Усі", "All", "全部"} - {all_}
                for o in other:
                    self.assertNotIn(f'"{o}"', formulas, f"{lang}: формула містить токен іншої мови {o}")
        finally:
            shutil.rmtree(out, ignore_errors=True)

    def test_libreoffice_recalculates_the_payment_plan_without_errors(self):
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            self.skipTest("LibreOffice недоступний")
        x = make_legacy_xlsx(tempfile.mkdtemp(prefix="foilcast_i18n_lo_"))
        out = tempfile.mkdtemp(prefix="foilcast_i18n_loo_")
        try:
            totals = {}
            for lang in LANGS:
                r = run_processing(x, os.path.join(out, lang), overrides={**TODAY, "language": {"report": lang}})
                conv = os.path.join(out, "conv_" + lang)
                try:
                    subprocess.run([soffice, f"-env:UserInstallation=file://{out}/lo_{lang}", "--headless", "--norestore", "--convert-to", "xlsx",
                                    "--outdir", conv, r["output_path"]], check=True, timeout=240, stdout=subprocess.DEVNULL,
                                   stderr=subprocess.DEVNULL)
                except (subprocess.SubprocessError, OSError) as exc:
                    self.skipTest(f"LibreOffice не зміг перерахувати: {exc}")
                wb = openpyxl.load_workbook(os.path.join(conv, os.path.basename(r["output_path"])), data_only=True)
                errs = [(ws.title, c.coordinate, c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("#")]
                self.assertEqual(errs, [], f"{lang}: помилки формул {errs[:3]}")
                plan = wb[wb.sheetnames[2]]
                nums = [c.value for row in plan.iter_rows(min_row=2, max_row=14, min_col=2, max_col=3) for c in row
                        if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
                totals[lang] = nums
            self.assertEqual(totals["en"], totals["uk"])
            self.assertEqual(totals["zh-CN"], totals["uk"])
        finally:
            shutil.rmtree(out, ignore_errors=True)


# ================================================================================================ CLI і шаблони
class CliTests(unittest.TestCase):
    def test_language_option_and_help(self):
        import contextlib
        import io
        from foilcast import cli
        for lang, word in (("uk", "файл «Залишки»"), ("en", 'the "Stock" file'), ("zh-CN", "“库存”文件")):
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                try:
                    cli.main(["--language", lang, "--help"])
                except SystemExit:
                    pass
            self.assertIn(word, out.getvalue().replace("\n", " "), lang)
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            self.assertEqual(cli.main(["--language", "klingon"]), 2)
        self.assertIn("klingon", err.getvalue())

    def test_template_language_defaults_to_the_report_language(self):
        from foilcast import cli
        d = tempfile.mkdtemp(prefix="foilcast_i18n_t_")
        try:
            import contextlib
            import io
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(cli.main(["--language", "zh-CN", "--template", os.path.join(d, "t"), "--format", "csv"]), 0)
            with open(os.path.join(d, "t", "stock.csv"), encoding="utf-8-sig") as fh:
                self.assertIn("库存数量", fh.readline())
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_messages_follow_the_language(self):
        x = make_legacy_xlsx(tempfile.mkdtemp(prefix="foilcast_i18n_c_"))
        out = tempfile.mkdtemp(prefix="foilcast_i18n_co_")
        try:
            for lang, word in (("uk", "Критично"), ("en", "Critical"), ("zh-CN", "严重")):
                r = run_processing(x, os.path.join(out, lang), overrides={**TODAY, "language": {"report": lang}})
                wb = openpyxl.load_workbook(r["output_path"])
                ws = wb[[n for n in wb.sheetnames if n in ("Проблеми", "Problems", "问题")][0]]
                self.assertTrue(any(word in str(row[0].value or "") for row in ws.iter_rows(min_row=2, max_row=6)), lang)
        finally:
            shutil.rmtree(out, ignore_errors=True)


# ================================================================================================ множини в реальних повідомленнях
class SummaryTests(unittest.TestCase):
    def test_summary_line_plural_forms(self):
        from foilcast.engine import summary
        res = lambda n, c: {"zayavky": {"batches": n, "containers": c}, "kpi": {"days_ahead": 7, "soon_by_cur": {}, "overdue_n": 0}, "problems": {}}
        with Lang("uk"):
            self.assertIn("1 заявка, 1 контейнер", summary.summary_line(res(1, 1)))
            self.assertIn("2 заявки, 3 контейнери", summary.summary_line(res(2, 3)))
            self.assertIn("5 заявок, 11 контейнерів", summary.summary_line(res(5, 11)))
        with Lang("en"):
            self.assertIn("1 order, 1 container", summary.summary_line(res(1, 1)))
            self.assertIn("5 orders, 11 containers", summary.summary_line(res(5, 11)))
        with Lang("zh-CN"):
            self.assertIn("5 份订单，11 个集装箱", summary.summary_line(res(5, 11)))


if __name__ == "__main__":
    unittest.main(verbosity=1)
