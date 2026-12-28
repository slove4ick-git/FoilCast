"""Фаза 6: узагальнення бізнес-правил. Усі дані СИНТЕТИЧНІ. Запуск: python tests/phase6_test.py

Критерій фази: ДРУГИЙ профіль (європейський постачальник без посередника, схема 30/70, EUR, доставка автотранспортом) працює без змін коду —
лише завдяки JSON-профілю й синтетичним даним; профіль example_ua_two_row дає той самий результат, що й раніше (golden / selftest).

Що перевіряється:
  * секція `business` профілю: перевірка схеми, успадкування (`extends`), перетворення на налаштування;
  * токени назв `@@…@@`: підстановка з профілю, нейтральні назви без профілю, відсутність назв у ядрі;
  * схема оплат (частки), валюти (у т.ч. CNY, курси задає користувач), посередник вимкнено типово, маршрут, строки;
  * два вбудовані приклади (example_eu_eur, example_cn_cny_sea) і власний профіль, написаний у тесті (без змін коду)."""
import json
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

import datetime as dt  # noqa: E402

import openpyxl  # noqa: E402

from foilcast import i18n  # noqa: E402
from foilcast.engine import profile, run_processing, settings as S, terms  # noqa: E402
from foilcast.model import export, records as R, templates as T  # noqa: E402
from tests.import_test import TODAY, make_legacy_xlsx, summary_grid  # noqa: E402

D = dt.datetime
TODAY_S = {"zayavky": {"today": "2026-11-30"}}


def eu_dataset(cur="EUR", supplier="Euro Foil GmbH"):
    """Синтетичні дані: 3 заявки в одній валюті, різні стани (без оплат / 1-ша оплачена / 2-га оплачена)."""
    ds = T.sample_dataset("en")
    for r in ds.items + ds.stock + ds.consumption + ds.orders:
        r.item_code = r.item_code.replace("EX-", "EU-")
    ds.orders = [
        R.Order("EU-001", D(2026, 11, 20), "Foil 9", 2000.0, None, 10000.0, None, cur, "kg", supplier),
        R.Order("EU-002", D(2026, 10, 5), "Foil 12", 1000.0, None, 5000.0, None, cur, "kg", supplier,
                adv1_paid_date=D(2026, 10, 6), production_date=D(2026, 12, 10)),
        R.Order("EU-003", D(2026, 9, 1), "Paper", 500.0, None, 1000.0, None, cur, "kg", supplier,
                adv1_paid_date=D(2026, 9, 2), adv2_paid_date=D(2026, 10, 20), production_date=D(2026, 10, 15))]
    return ds


class _Tmp(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_p6_")
        cls.empty_settings = os.path.join(cls.tmp, "empty_settings.json")      # налаштування користувача порожні: діє профіль
        with open(cls.empty_settings, "w") as fh:
            fh.write("{}")

    @classmethod
    def tearDownClass(cls):
        S.activate_profile()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def run_eu(self, name, profile_id, ds=None, lang="en", extra=None):
        ds = ds or eu_dataset()
        paths = export.write_all_csv(ds, os.path.join(self.tmp, "d_" + name))
        r = run_processing(paths, os.path.join(self.tmp, "o_" + name), settings_path=self.empty_settings,
                           overrides={"input_profile": profile_id, **TODAY_S, "language": {"report": lang}, **(extra or {})})
        return r, openpyxl.load_workbook(r["output_path"])

    @staticmethod
    def pay_rows(wb):
        ws = wb[terms.label_in("sheet.payments_list", "en")]
        out = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                out.append({"type": row[0], "plan": row[1], "code": row[2], "sum": row[5], "state": row[6], "cur": row[14]})
        return out

    @staticmethod
    def all_text(wb, visible_only=False):
        """Текст усіх клітинок; visible_only — без прихованих аркушів, колонок і рядків (те, що бачить користувач)."""
        out = []
        for w in wb.worksheets:
            if visible_only and w.sheet_state != "visible":
                continue
            hidden_cols = {openpyxl.utils.column_index_from_string(k) for k, d in w.column_dimensions.items() if d.hidden}
            hidden_rows = {k for k, d in w.row_dimensions.items() if d.hidden}
            for row in w.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and not (visible_only and (c.column in hidden_cols or c.row in hidden_rows)):
                        out.append(c.value)
        return " ".join(out)


# ================================================================================================ схема профілю
class BusinessSchemaTests(unittest.TestCase):
    def test_shipped_profiles_are_valid(self):
        for pid in profile.available():
            self.assertEqual(profile.validate(profile.load(pid), pid), [], pid)

    def check(self, biz, expect=None):
        errs = profile.validate_business(biz)
        if expect is None:
            self.assertEqual(errs, [], errs)
        else:
            self.assertTrue(any(expect in e for e in errs), (expect, errs))

    def test_payment_shares(self):
        for sh in ([30, 70, 0], [100], [100, 0, 0], [50, 50], [33.3, 33.3, 33.4]):
            self.check({"payment": {"shares": sh}})
        self.check({"payment": {"shares": [30, 60]}}, "≠ 100")
        self.check({"payment": {"shares": [-10, 110]}}, "невід'ємних")
        self.check({"payment": {"shares": [25, 25, 25, 25]}}, "1–3")
        self.check({"payment": {"shares": "20/60/20"}}, "1–3")
        self.check({"payment": {}}, "1–3")

    def test_currencies(self):
        self.check({"currencies": {"supported": ["EUR", "CNY"], "default": "CNY", "fx_rates": {"CNY": None, "EUR": 1.0}, "symbols": {"CNY": "¥"}}})
        self.check({"currencies": {"supported": []}}, "supported")
        self.check({"currencies": {"supported": ["euro"]}}, "supported")
        self.check({"currencies": {"supported": ["EUR"], "default": "USD"}}, "немає серед supported")
        self.check({"currencies": {"supported": ["EUR"], "fx_rates": {"EUR": -1}}}, "fx_rates")
        self.check({"currencies": {"supported": ["EUR"], "symbols": {"EUR": 5}}}, "symbols")

    def test_other_sections(self):
        self.check({"intermediary": {"enabled": True, "default_pct": 7.5}})
        self.check({"intermediary": {"enabled": "yes"}}, "true або false")
        self.check({"intermediary": {"enabled": True, "default_pct": 150}}, "0–100")
        self.check({"names": {"INT": "Acme", "ERP": "MyERP"}})
        self.check({"names": {"int": "x"}}, "ВЕЛИКІ")
        self.check({"names": {"INT": 5}}, "ВЕЛИКІ")
        self.check({"lead_times": {"production_days": 10, "transit_days": 5}})
        self.check({"lead_times": {"production_days": -1}}, "lead_times")
        self.check({"route": {"default": "europe"}})
        self.check({"route": {"default": 5}}, "route")
        self.check({"settings": []}, "business.settings")
        self.check([], "business")

    def test_profile_with_bad_business_is_rejected_on_load(self):
        bad = {"id": "bad_biz", "title": "x", "format_version": 1, "extends": "foilcast_native", "business": {"payment": {"shares": [10, 10]}}}
        self.assertTrue(profile.validate(bad, "bad_biz"))
        with self.assertRaises(profile.ProfileError):
            profile.register_memory(bad)
        profile.forget_memory("bad_biz")

    def test_extends_merges_business(self):
        base = {"names": {"INT": "A", "COMPANY": "Co"}, "payment": {"shares": [20, 60, 20]}, "settings": {"markup": {"default_pct": 3}},
                "currencies": {"supported": ["USD"], "default": "USD"}}
        extra = {"names": {"INT": "B"}, "payment": {"shares": [100]}, "settings": {"markup": {"enabled": True}},
                 "currencies": {"default": "USD", "fx_rates": {"USD": 1.0}}}
        m = profile._merge_business(base, extra)
        self.assertEqual(m["names"], {"INT": "B", "COMPANY": "Co"})
        self.assertEqual(m["payment"]["shares"], [100])                      # частки замінюються цілком, а не по елементах
        self.assertEqual(m["settings"]["markup"], {"default_pct": 3, "enabled": True})
        self.assertEqual(m["currencies"], {"supported": ["USD"], "default": "USD", "fx_rates": {"USD": 1.0}})

    def test_business_to_settings(self):
        s = S.business_to_settings({"intermediary": {"enabled": True, "default_pct": 4}, "payment": {"shares": [30, 70]},
                                    "currencies": {"supported": ["CNY"], "default": "cny", "fx_rates": {"CNY": 0.14}},
                                    "lead_times": {"production_days": 5}, "route": {"default": "europe"}})
        self.assertEqual(s["markup"], {"enabled": True, "default_pct": 4})
        self.assertEqual(s["purchase_forecast"]["shares"], [30, 70, 0])
        self.assertEqual((s["zayavky"]["adv1_share"], s["zayavky"]["adv2_share"]), (0.3, 0.7))
        self.assertEqual((s["zayavky"]["currency_default"], s["zayavky"]["fx_rates"], s["zayavky"]["route_default"]), ("CNY", {"CNY": 0.14}, "europe"))
        self.assertEqual(s["currencies"], {"supported": ["CNY"]})
        self.assertEqual(s["lead_times"], {"production_days": 5})
        self.assertEqual(S.business_to_settings({}), {})


# ================================================================================================ типові значення профілів
class ProfileDefaultsTests(unittest.TestCase):
    def test_intermediary_is_off_by_default_and_on_for_the_original_setup(self):
        self.assertFalse(S.defaults_for("foilcast_native")["markup"]["enabled"])
        self.assertEqual(S.defaults_for("foilcast_native")["markup"]["default_pct"], 0.0)
        leg = S.defaults_for("example_ua_two_row")
        self.assertTrue(leg["markup"]["enabled"])
        self.assertEqual(leg["markup"]["default_pct"], 5.0)

    def test_neutral_profile_carries_no_company_specific_settings(self):
        d = S.defaults_for("foilcast_native")
        self.assertEqual(d["profiles"], {})                        # додаткових матеріалів немає
        self.assertEqual(d["exceptions_file"], "")                 # шаблон виключень оригінальної установки не застосовується
        self.assertFalse(d["payment_summary"]["enabled"])
        self.assertEqual(d["business"]["names"], {})
        leg = S.defaults_for("example_ua_two_row")
        self.assertIn("lak", leg["profiles"])
        self.assertEqual(leg["exceptions_file"], "templates/exceptions.xlsx")
        self.assertTrue(leg["payment_summary"]["enabled"])
        self.assertEqual(tuple(leg["currencies"]["supported"]), ("USD", "EUR", "UAH"))

    def test_examples(self):
        eu = S.defaults_for("example_eu_eur")
        self.assertEqual((eu["purchase_forecast"]["shares"], eu["zayavky"]["currency_default"], eu["zayavky"]["route_default"]), ([30, 70, 0], "EUR", "europe"))
        self.assertEqual((eu["lead_times"]["production_days"], eu["lead_times"]["transit_days"]), (14, 7))
        self.assertFalse(eu["markup"]["enabled"])
        self.assertEqual(tuple(eu["currencies"]["supported"]), ("EUR", "USD"))
        cn = S.defaults_for("example_cn_cny_sea")
        self.assertEqual((cn["zayavky"]["currency_default"], cn["zayavky"]["route_default"]), ("CNY", "sea_direct"))
        self.assertEqual(cn["currencies"]["symbols"]["CNY"], "¥")

    def test_example_profiles_inherit_the_neutral_input_format(self):
        native = profile.load("foilcast_native")
        for pid in ("example_eu_eur", "example_cn_cny_sea"):
            p = profile.load(pid)
            self.assertEqual(p["sources"], native["sources"], pid)
            self.assertEqual(p["detect"]["order"], native["detect"]["order"])

    def test_share_names_follow_the_scheme(self):
        n = S.business_names(S.defaults_for("example_eu_eur"))
        self.assertEqual((n["P1"], n["P2"], n["P3"], n["SCHEME"], n["SCHEME_SP"]), ("30", "70", "0", "30/70/0", "30 / 70 / 0"))
        n = S.business_names(S.defaults_for("example_ua_two_row"))
        self.assertEqual((n["SCHEME"], n["SCHEME_SP"]), ("20/60/20", "20 / 60 / 20"))


# ================================================================================================ токени назв
class NamesTests(unittest.TestCase):
    def tearDown(self):
        S.activate_profile()

    def test_tokens_use_the_profile_names(self):
        S.activate_profile("example_ua_two_row")
        self.assertEqual(i18n._L("@@INT_PAY_TOTAL@@"), "Разом платимо Intermediary")
        self.assertEqual(i18n._L("(@@INT_SUPPLIER@@)"), "(Intermediary - виробник)")
        self.assertEqual(terms.label("paycol.markup"), "Націнка (COMPANY - Intermediary)")
        S.activate_profile("example_eu_eur")
        self.assertEqual(i18n._L("@@INT_PAY_TOTAL@@"), "Total we pay the intermediary")
        self.assertEqual(terms.label("paycol.markup"), "Intermediary markup")

    def test_names_can_be_given_per_language(self):
        S.activate_profile("example_ua_two_row")
        got = {l: i18n.apply_names("@@INT_PAY_TOTAL@@ / @@ERP@@ / @@INT_SUPPLIER@@", l) for l in ("uk", "en", "zh-CN")}
        self.assertEqual(got["uk"], "Разом платимо Intermediary / ERP / Intermediary - виробник")
        self.assertEqual(got["en"], "Total we pay Intermediary / ERP system / Intermediary - manufacturer")
        self.assertIn("制造商", got["zh-CN"])
        self.assertEqual(len(i18n.name_variants("@@INT_MARKUP@@")), 3)                 # заголовок колонки впізнається в звіті будь-якої мови
        self.assertEqual(len(terms.labels("paycol.markup")), 3)
        self.assertEqual(profile.validate_business({"names": {"INT": {"uk": "А", "en": "A"}}}), [])
        self.assertTrue(profile.validate_business({"names": {"INT": {}}}))

    def test_names_are_applied_after_formatting_and_in_catalogs(self):
        S.activate_profile("example_ua_two_row")
        with self._lang("en"):
            self.assertEqual(i18n._L("Сума {SUP_SUFFIX}", SUP_SUFFIX="(@@INT_SUPPLIER@@)"), "Amount (Intermediary - manufacturer)")
            self.assertEqual(i18n._L("Усі"), "All")

    @staticmethod
    def _lang(lang):
        class _C:
            def __enter__(s):
                s.old = (i18n.report_lang(), i18n.ui_lang())
                i18n.set_language(lang, "both")

            def __exit__(s, *a):
                i18n.set_language(s.old[0], "report")
                i18n.set_language(s.old[1], "ui")
        return _C()

    def test_empty_parameter_leaves_no_stray_spaces(self):
        self.assertEqual(i18n._L("Сума {SUP_SUFFIX}, $", SUP_SUFFIX=""), "Сума, $")
        self.assertEqual(i18n._L("Сума {SUP_SUFFIX}", SUP_SUFFIX=""), "Сума")
        self.assertEqual(i18n._L("Сума {SUP_SUFFIX}, {p1}", SUP_SUFFIX="", p1="€"), "Сума, €")
        self.assertEqual(i18n._L(" ({p1})", p1="x"), " (x)")                                    # без порожніх значень — без змін

    def test_unknown_token_stays_and_workbook_safety_net(self):
        self.assertEqual(i18n.apply_names("a @@NOPE@@ b"), "a @@NOPE@@ b")
        wb = openpyxl.Workbook()
        wb.active["A1"] = "x @@COMPANY@@"
        wb.active["A2"] = '=IF(A1="@@ERP@@","a","b")'
        S.activate_profile("example_ua_two_row")
        self.assertEqual(i18n.apply_names_workbook(wb), 2)
        self.assertEqual(wb.active["A1"].value, "x КОМПАНІЯ")
        self.assertIn('"ERP"', wb.active["A2"].value)

    def test_catalogs_use_the_same_tokens_in_every_language(self):
        sys.path.insert(0, os.path.join(ROOT, "tools"))
        import i18n_extract as X
        bad = []
        for lang in ("en", "zh-CN"):
            for k, v in X.load(lang).items():
                if k.startswith("_") or not v:
                    continue
                if i18n.tokens_of(k) != i18n.tokens_of(v):
                    bad.append((lang, i18n.tokens_of(k), i18n.tokens_of(v), k[:50]))
        self.assertEqual(bad, [], bad[:3])
        for f in ("uk", "en", "zh_CN"):
            with open(os.path.join(ROOT, "foilcast", "locales", f + ".json"), encoding="utf-8") as fh:
                self.assertEqual(i18n.tokens_of(json.load(fh)["paycol.markup"]), ["INT_MARKUP"])

    def test_core_contains_no_company_or_system_names(self):
        """Ядро (foilcast/, крім профілю та формату старого файла заявок) без назв компаній / систем; їх несе профіль (business.names)."""
        sys.path.insert(0, os.path.join(ROOT, "tools"))
        import scan_public as SP
        allowed = {"profiles/example_ua_two_row.json", "engine/zayavky_file.py"}
        found = []
        for d, dirs, files in os.walk(os.path.join(ROOT, "foilcast")):
            dirs[:] = [x for x in dirs if x != "__pycache__"]
            for f in files:
                path = os.path.join(d, f)
                rel = os.path.relpath(path, os.path.join(ROOT, "foilcast")).replace(os.sep, "/")
                if rel in allowed or not f.endswith((".py", ".json", ".md")):
                    continue
                with open(path, encoding="utf-8") as fh:
                    text = fh.read()
                for term, rx, flags, *_ in SP.DEFERRED:
                    m = re.search(rx, text, flags)
                    if m:
                        found.append((rel, term, m.group(0)))
        self.assertEqual(found, [], found[:6])


# ================================================================================================ другий профіль — критерій фази
class SecondProfileTests(_Tmp):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.res, cls.wb = {}, {}
        cls.res["eu"], cls.wb["eu"] = cls.run_eu(cls, "eu", "example_eu_eur")

    def test_amounts_follow_the_30_70_scheme(self):
        rows = {(r["code"], r["type"]): r for r in self.pay_rows(self.wb["eu"])}
        self.assertEqual(rows[("EU-001", "1st part")]["sum"], 3000)               # 30 % від 10 000
        self.assertEqual(rows[("EU-001", "Final payment")]["sum"], 7000)          # без 3-ї частини 2-га = завершальна: 70 %
        self.assertEqual(rows[("EU-002", "Final payment")]["sum"], 3500)          # 1-ша оплачена; лишилось 70 % від 5 000
        self.assertNotIn(("EU-002", "1st part"), rows)
        self.assertNotIn(("EU-003", "Final payment"), rows)                       # 2-га (завершальна) оплачена
        self.assertEqual({r["cur"] for r in rows.values()}, {"EUR"})

    def test_no_intermediary_anywhere(self):
        text = self.all_text(self.wb["eu"], visible_only=True)
        for word in ("Intermediary", "Intermediary", "COMPANY", "КОМПАНІЯ", "Intermediary", "Manufacturer", "markup", "Markup"):
            self.assertFalse(word in text, f"у видимому тексті звіту є «{word}»")
        wb = self.wb["eu"]
        self.assertTrue(wb["Payments_list"].column_dimensions["P"].hidden)         # колонка націнки службового листа прихована
        ov = " ".join(str(c.value) for row in wb["Overview"].iter_rows() for c in row if c.value)
        self.assertNotIn("+ markup", ov)                                           # плитки «Огляду» без «+ націнка»

    def test_report_uses_euro_and_the_profile_route(self):
        res = self.res["eu"]
        self.assertEqual(res["problems"].get("ZBadCurrency"), None)
        for kind in ("ZNoPolandPlan", "ZPolandArrivalNotConfirmed", "ZNoAdvance", "ZShareSum"):
            self.assertNotIn(kind, res["problems"], kind)
        ov = " ".join(str(c.value) for row in self.wb["eu"]["Overview"].iter_rows() for c in row if c.value)
        self.assertIn("€", ov)                                                    # знак валюти профілю у плитках «Огляду»
        self.assertNotIn("$", ov.split("TOP 5")[0])

    def test_lead_times_and_route_come_from_the_profile(self):
        """Дата поставки = дата виготовлення + transit_days профілю (7), а не типові 60; маршрут «europe» — «їде Європою» без морської ділянки."""
        ws = self.wb["eu"]["Summary"]
        hdr = {c.value: c.column for c in ws[2] if c.value}
        deliv, transit_eu = hdr["Estimated delivery date"], hdr["In transit (by road in Europe)"]
        got = {}
        for row in ws.iter_rows(min_row=3):
            if isinstance(row[1].value, str) and row[1].value.startswith("EU-"):
                got[row[1].value] = (row[deliv - 1].value, row[transit_eu - 1].value)
        self.assertEqual(got["EU-002"][0], D(2026, 12, 17))                      # 10 грудня + 7
        self.assertEqual(got["EU-003"][1], 500)                                  # 2-га оплачена: їде автотранспортом

    def test_same_data_with_the_original_profile_differs(self):
        """Той самий набір даних із нейтральним профілем (схема 20/60/20, USD за замовчуванням) дає інші суми й валюти: профіль справді вирішує."""
        r, wb = self.run_eu("eu_native_cmp", "foilcast_native")
        rows = {(x["code"], x["type"]): x for x in self.pay_rows(wb)}
        self.assertEqual(rows[("EU-001", "1st part")]["sum"], 2000)               # 20 %
        self.assertEqual(rows[("EU-001", "2nd part")]["sum"], 6000)
        self.assertIn(("EU-001", "Final payment"), rows)
        self.assertEqual(rows[("EU-001", "Final payment")]["sum"], 2000)

    def test_unsupported_currency_is_reported_not_converted(self):
        ds = eu_dataset("CNY")                                                    # профіль EU: підтримуються лише EUR і USD
        r, wb = self.run_eu("eu_cny", "example_eu_eur", ds)
        self.assertEqual(r["problems"].get("ZBadCurrency"), 3)
        self.assertEqual(self.pay_rows(wb), [])                                   # суми не враховано (не змішуються мовчки)

    def test_two_currencies_are_never_mixed_silently(self):
        ds = eu_dataset("EUR")
        ds.orders[1].currency = "USD"
        r, wb = self.run_eu("eu_mixed", "example_eu_eur", ds)
        rows = self.pay_rows(wb)
        self.assertEqual({(x["code"], x["cur"]) for x in rows}, {("EU-001", "EUR"), ("EU-002", "USD")})
        text = self.all_text(wb)
        self.assertTrue("EUR" in text and "USD" in text)


class ChinaExampleTests(_Tmp):
    def test_cny_by_sea(self):
        r, wb = self.run_eu("cn", "example_cn_cny_sea", eu_dataset("CNY"))
        rows = self.pay_rows(wb)
        self.assertEqual({x["cur"] for x in rows}, {"CNY"})
        self.assertEqual({(x["code"], x["type"]): x["sum"] for x in rows}[("EU-001", "1st part")], 3000)
        self.assertNotIn("ZBadCurrency", r["problems"])
        ws = wb["Summary"]
        hdr = {c.value: c.column for c in ws[2] if c.value}
        sea, deliv = hdr["In transit (by sea)"], hdr["Estimated delivery date"]
        got = {row[1].value: (row[deliv - 1].value, row[sea - 1].value) for row in ws.iter_rows(min_row=3)
               if isinstance(row[1].value, str) and row[1].value.startswith("EU-")}
        self.assertEqual(got["EU-002"][0], D(2027, 1, 14))                       # 10 грудня + 35 (transit_days профілю)
        self.assertEqual(got["EU-003"][1], 500)                                  # 2-га оплачена, морський маршрут: «пливе»
        for kind in ("ZNoPolandPlan", "ZPolandArrivalNotConfirmed"):
            self.assertNotIn(kind, " ".join(str(c.value) for w in wb.worksheets if w.title == "Problems" for row in w.iter_rows() for c in row if c.value))
        self.assertIn("¥", self.all_text(wb))                                    # знак юаня з профілю

    def test_the_same_run_in_chinese(self):
        r, wb = self.run_eu("cn_zh", "example_cn_cny_sea", eu_dataset("CNY"), lang="zh-CN")
        self.assertEqual(wb.sheetnames[0], "概览")
        self.assertIn("¥", self.all_text(wb))


class OwnProfileTests(_Tmp):
    """Користувач пише ВЛАСНИЙ профіль (JSON у <програма>/profiles) — без змін коду: 100 % передоплата, GBP, посередник із власними назвами."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.pdir = os.path.join(cls.tmp, "profiles")
        os.makedirs(cls.pdir)
        cls._old = profile.user_dir
        profile.user_dir = lambda: cls.pdir
        profile.reset_cache()
        prof = {"id": "my_uk_gbp", "title": "My company: 100 % prepayment, GBP, trader Acme Trading", "format_version": 1,
                "extends": "foilcast_native",
                "business": {"names": {"INT": "Acme Trading", "INT_SUPPLIER": "Acme - factory", "INT_PAIR": "MyCo - Acme",
                                       "INT_MARKUP": "Acme fee (MyCo - Acme)", "INT_TOTAL": "Total MyCo → Acme",
                                       "INT_PAY_TOTAL": "Total we pay Acme Trading", "COMPANY": "MyCo"},
                             "intermediary": {"enabled": True, "default_pct": 8},
                             "payment": {"shares": [100, 0, 0]},
                             "currencies": {"supported": ["GBP", "EUR"], "default": "GBP", "symbols": {"GBP": "£"}},
                             "route": {"default": "europe"}, "lead_times": {"production_days": 10, "transit_days": 3}}}
        with open(os.path.join(cls.pdir, "my_uk_gbp.json"), "w", encoding="utf-8") as fh:
            json.dump(prof, fh)
        profile.reset_cache()

    @classmethod
    def tearDownClass(cls):
        profile.user_dir = cls._old
        profile.reset_cache()
        super().tearDownClass()

    def test_profile_is_found_valid_and_used(self):
        self.assertIn("my_uk_gbp", profile.available())
        self.assertEqual(profile.origin_of("my_uk_gbp"), "user")
        self.assertEqual(profile.validate(profile.load("my_uk_gbp"), "my_uk_gbp"), [])
        d = S.defaults_for("my_uk_gbp")
        self.assertEqual((d["markup"]["enabled"], d["markup"]["default_pct"], d["purchase_forecast"]["shares"]), (True, 8, [100, 0, 0]))

    def test_run_with_prepayment_gbp_and_own_intermediary_names(self):
        ds = eu_dataset("GBP")
        ds.orders = ds.orders[:1]                                                # одна заявка: 10 000 GBP, без оплат
        r, wb = self.run_eu("own", "my_uk_gbp", ds)
        rows = {(x["code"], x["type"]): x for x in self.pay_rows(wb)}
        self.assertEqual(rows[("EU-001", "1st part")]["sum"], 10000)             # 100 % передоплата
        self.assertEqual(len([k for k in rows if k[0] == "EU-001"]), 1)          # інших частин немає
        self.assertEqual(rows[("EU-001", "1st part")]["cur"], "GBP")
        text = self.all_text(wb)
        self.assertTrue("Acme - factory" in text, "власна назва виробника")      # власні назви посередника
        self.assertTrue("Acme fee (MyCo - Acme)" in text)
        self.assertFalse("Intermediary - manufacturer" in text or "COMPANY - Intermediary" in text)   # назви example_ua_two_row не просочуються
        self.assertTrue("£" in text)
        ws = wb["Payments_list"]
        self.assertFalse(ws.column_dimensions["P"].hidden)                       # посередник увімкнено
        mk = [row[15] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]
        self.assertEqual(mk[0], 800.0)                                           # 8 % від 10 000

    def test_scheme_names_in_texts(self):
        S.activate_profile("my_uk_gbp")
        old = (i18n.report_lang(), i18n.ui_lang())
        i18n.set_language("uk", "both")
        try:
            self.assertEqual(i18n._L("аванс @@P1@@% оплачено"), "аванс 100% оплачено")
            self.assertEqual(i18n._L("умови @@SCHEME@@"), "умови 100/0/0")
        finally:
            i18n.set_language(old[0], "report")
            i18n.set_language(old[1], "ui")
            S.activate_profile()


# ================================================================================================ оригінальна установка не змінилась
class LegacyUnchangedTests(_Tmp):
    def test_original_profile_keeps_intermediary_columns_and_names(self):
        x = make_legacy_xlsx(os.path.join(self.tmp, "leg"))
        r = run_processing(x, os.path.join(self.tmp, "leg_o"), overrides={**TODAY, "language": {"report": "uk"}})
        wb = openpyxl.load_workbook(r["output_path"])
        text = self.all_text(wb)
        self.assertIn("Intermediary - виробник", text)
        self.assertIn("Націнка (COMPANY - Intermediary)", text)
        self.assertIn("КОМПАНІЯ", text)
        self.assertFalse(wb["Оплати_список"].column_dimensions["P"].hidden)
        self.assertIn("USD", r["zayavky"]["currencies"])
        grid = summary_grid(r["output_path"], from_row=3)
        self.assertGreater(len(grid), 3)

    def test_original_profile_still_rejects_other_currencies(self):
        S.activate_profile("example_ua_two_row")
        self.assertEqual(terms.currencies(), ("USD", "EUR", "UAH"))
        S.activate_profile("foilcast_native")
        self.assertIn("CNY", terms.currencies())
        S.activate_profile()


# ================================================================================================ GUI-незалежні перевірки допоміжних місць
class MiscTests(unittest.TestCase):
    def tearDown(self):
        S.activate_profile()

    def test_business_only_profiles_do_not_compete_in_format_detection(self):
        """Регресія 0.6.0: приклади бізнес-профілів успадковують заголовки нейтрального формату й перехоплювали автовизначення."""
        self.assertEqual(sorted(profile.format_ids()), ["example_ua_two_row", "foilcast_native"])
        self.assertIn("example_eu_eur", profile.available())          # вибрати як «формат даних» їх можна
        from foilcast.engine import detect
        cells = {"item_code", "stock_qty", "unit", "as_of"}
        ranked = detect.rank_profiles({c.casefold() for c in cells}, active=None)
        self.assertFalse([r for r in ranked if r[0].startswith("example_")], ranked)

    def test_reset_to_defaults_uses_the_profile_values(self):
        self.assertEqual(S.defaults_for_editable("example_ua_two_row")[("markup", "default_pct")], 5.0)
        self.assertEqual(S.defaults_for_editable("example_eu_eur")[("purchase_forecast", "shares", 0)], 30)
        self.assertEqual(S.defaults_for_editable()[("purchase_forecast", "shares", 0)], 20)

    def test_currency_registry(self):
        old = terms.set_currencies()
        try:
            terms.set_currencies({"supported": ["cny", "usd"], "symbols": {"cny": "¥"}}, "cny")
            self.assertEqual(terms.currencies(), ("CNY", "USD"))
            self.assertEqual((terms.cur_symbol("CNY"), terms.cur_symbol("USD"), terms.cur_symbol("XYZ"), terms.default_currency()),
                             ("¥", "$", "XYZ", "CNY"))
        finally:
            terms.set_currencies(old)

    def test_route_can_be_given_by_identifier(self):
        for rid in ("sea_europe", "europe", "ukraine"):
            self.assertEqual(terms.parse_route(rid), rid)
        self.assertEqual(terms.parse_route(""), "sea_europe")

    def test_markup_columns_only_when_enabled(self):
        eff = S.load_effective(None, {"input_profile": "foilcast_native"})[0]
        ids = [c["id"] for c in eff["zayavky"]["columns"]]
        self.assertFalse([i for i in ids if i.endswith("_mk")])
        eff = S.load_effective(None, {"input_profile": "example_ua_two_row"})[0]
        self.assertTrue([c["id"] for c in eff["zayavky"]["columns"] if c["id"].endswith("_mk")])

    def test_user_settings_override_the_profile(self):
        d = tempfile.mkdtemp()
        try:
            p = os.path.join(d, "s.json")
            with open(p, "w") as fh:
                json.dump({"purchase_forecast": {"shares": [10, 90, 0]}}, fh)
            eff = S.load_effective(p, {"input_profile": "example_eu_eur"})[0]
            self.assertEqual(eff["purchase_forecast"]["shares"], [10, 90, 0])        # налаштування користувача мають пріоритет над профілем
            self.assertEqual(eff["zayavky"]["currency_default"], "EUR")
        finally:
            shutil.rmtree(d, ignore_errors=True)


if __name__ == "__main__":
    unittest.main(verbosity=1)
