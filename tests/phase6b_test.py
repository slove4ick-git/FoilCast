"""Фаза 6, доробка (0.7.0): стан «Очікує транспорту для перевезення Європою», маршрути й етапи з профілю, строки за групою /
постачальником / маршрутом, тригери частин оплати (100 % передоплата, 30/70, акредитив), довільний матеріал (одиниця, regex).
Дані — СИНТЕТИЧНІ. Запуск: python tests/phase6b_test.py"""
import json
import os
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
from foilcast.engine import profile, run_processing, settings as S, terms, zayavky  # noqa: E402
from foilcast.model import export, records as R, templates as T  # noqa: E402

D = dt.datetime
TODAY = D(2026, 11, 30)


def dataset(orders, items_prefix="EU-"):
    ds = T.sample_dataset("en")
    for r in ds.items + ds.stock + ds.consumption:
        r.item_code = r.item_code.replace("EX-", items_prefix)
    ds.orders = orders
    return ds


def order(code, **kw):
    base = dict(item_code=code, request_date=D(2026, 9, 1), name="Foil", qty_planned=1000.0, qty_actual=None, total_amount=5000.0,
                balance=None, currency=kw.pop("currency", "EUR"), unit=kw.pop("unit", "kg"), supplier=kw.pop("supplier", "Euro Foil GmbH"))
    base.update(kw)
    return R.Order(**base)


class _Run(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_p6b_")
        cls.empty = os.path.join(cls.tmp, "s.json")
        with open(cls.empty, "w") as fh:
            fh.write("{}")

    @classmethod
    def tearDownClass(cls):
        S.activate_profile()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def run_ds(self, name, ds, prof, extra=None, lang="uk"):
        paths = export.write_all_csv(ds, os.path.join(self.tmp, "d_" + name))
        r = run_processing(paths, os.path.join(self.tmp, "o_" + name), settings_path=self.empty,
                           overrides={"input_profile": prof, "zayavky": {"today": TODAY.strftime("%Y-%m-%d")},
                                      "language": {"report": lang}, **(extra or {})})
        return r, openpyxl.load_workbook(r["output_path"])

    @staticmethod
    def states(r):
        return {b["code"]: b["state"] for it in r["meta"]["_items_for_tests"] for b in it.get("batches") or []} \
            if "_items_for_tests" in r.get("meta", {}) else None

    @staticmethod
    def summary_states(wb, codes):
        """{код: id стану} за колонкою зведення, у якій стоїть кількість партії."""
        ws = wb[wb.sheetnames[1]] if wb.sheetnames[0] in ("Огляд", "Overview", "概览") else wb[wb.sheetnames[0]]
        hdr = {}
        for c in ws[2]:
            if c.value:
                sid = terms.state_id(c.value)
                if sid:
                    hdr[c.column] = sid
        out = {}
        for row in ws.iter_rows(min_row=3):
            code = row[1].value
            if code in codes:
                hit = [sid for col, sid in hdr.items() if isinstance(row[col - 1].value, (int, float)) and row[col - 1].value]
                out[code] = hit
        return out

    @staticmethod
    def payments(wb):
        ws = next(wb[n] for n in wb.sheetnames if n in ("Оплати_список", "Payments_list", "付款明细"))
        out = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and terms.row_source_id(row[12]) == terms.SRC_REQUEST:      # лише заявки (без прогнозних закупівель)
                out.append({"type": row[0], "plan": row[1], "code": row[2], "sum": row[5], "type_id": None, "cur": row[14]})
        return out


# ================================================================================================ новий стан
class AwaitingTransportTests(_Run):
    """«Очікує транспорту для перевезення Європою»: маршрут із хабом, 2-га частина оплачена, настала планова дата доставки в Польщу
    або є фактична дата прибуття, а фактичної дати відправлення Європою немає."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        paid = dict(adv1_paid_date=D(2026, 9, 2), adv2_paid_date=D(2026, 10, 1), production_date=D(2026, 9, 30))
        cls.orders = [
            order("EU-001", hub_arrival_plan=D(2026, 12, 20), **paid),                                   # пливе
            order("EU-002", hub_arrival_plan=D(2026, 11, 30), **paid),                                   # план = сьогодні → чекає
            order("EU-003", hub_arrival_plan=D(2026, 12, 20), hub_arrival_fact=D(2026, 11, 28), **paid),  # прибув → чекає
            order("EU-004", hub_arrival_fact=D(2026, 11, 20), eu_dispatch_date=D(2026, 11, 25), **paid),  # фура виїхала → їде
            order("EU-005", hub_arrival_plan=D(2026, 11, 10), **paid),                                   # план минув, факту немає → чекає + попередження
        ]
        cls.r, cls.wb = cls.run_ds(cls, "await", dataset(cls.orders), "foilcast_native")
        cls.st = cls.summary_states(cls.wb, {o.item_code for o in cls.orders})

    def test_states(self):
        st = {k: v[0] if v else None for k, v in self.st.items()}
        self.assertEqual(st.get("EU-001"), "in_transit_sea")
        self.assertEqual(st.get("EU-002"), "awaiting_eu")
        self.assertEqual(st.get("EU-003"), "awaiting_eu")
        self.assertEqual(st.get("EU-004"), "in_transit_eu")
        self.assertEqual(st.get("EU-005"), "awaiting_eu")

    def test_warning_when_the_planned_date_passed_without_an_actual_arrival(self):
        self.assertEqual(self.r["problems"].get("ZPolandArrivalNotConfirmed"), 1)
        self.assertNotIn("ZNoPolandPlan", self.r["problems"])

    def test_column_title_and_overview_count(self):
        ws = self.wb["Зведення"]
        self.assertIn("Очікує транспорту для перевезення Європою", [c.value for c in ws[2]])
        ov = " ".join(str(c.value) for row in self.wb["Огляд"].iter_rows() for c in row if c.value)
        self.assertIn("партій: 5 (пливе + чекає транспорту + їде Європою)", ov)

    def test_route_without_hub_never_waits(self):
        r, wb = self.run_ds("await_eu", dataset(self.orders), "example_eu_eur")
        st = self.summary_states(wb, {o.item_code for o in self.orders})
        self.assertTrue(all(v == ["in_transit_eu"] for v in st.values()), st)
        self.assertNotIn("ZPolandArrivalNotConfirmed", r["problems"])

    def test_labels_in_three_languages(self):
        self.assertEqual(terms.label_in("state.awaiting_eu", "uk"), "Очікує транспорту для перевезення Європою")
        self.assertEqual(terms.label_in("state.awaiting_eu", "en"), "Awaiting transport across Europe")
        self.assertTrue(terms.label_in("state.awaiting_eu", "zh-CN"))
        self.assertEqual(terms.state_id("Awaiting transport across Europe"), "awaiting_eu")
        self.assertTrue(terms.is_transit("awaiting_eu"))

    def test_old_settings_get_the_state(self):
        """Розділ zayavky зі старого settings.json (без колонки й правила) — стан додається автоматично."""
        p = os.path.join(self.tmp, "old.json")
        with open(os.path.join(ROOT, "tests", "fixtures", "settings_full.json"), encoding="utf-8") as fh:
            old = json.load(fh)
        self.assertNotIn("awaiting_eu", [c["id"] for c in old["zayavky"]["columns"]])
        with open(p, "w", encoding="utf-8") as fh:
            json.dump(old, fh, ensure_ascii=False)
        eff = S.load_effective(p)[0]
        ids = [c["id"] for c in eff["zayavky"]["columns"]]
        self.assertEqual(ids[ids.index("in_transit_sea") + 1], "awaiting_eu")
        self.assertIn("awaiting_eu", [r_["column"] for r_ in eff["zayavky"]["state_rules"]])

    def test_orders_workbook_status_formula(self):
        """Файл заявок оригінальної установки: формула «Статус» і кеш дають той самий стан."""
        from foilcast.engine import zayavky_file as zf
        f = zf._ux_formulas(5, zf.share_expr(5, 1), zf.share_expr(5, 2), zf.share_expr(5, 3))["status"] \
            if hasattr(zf, "_ux_formulas") else None
        if f is None:
            self.skipTest("немає _ux_formulas")
        self.assertIn("Очікує транспорту для перевезення Європою", f)
        out = {"route": ""}
        row = {"B": 1, "J": D(2026, 10, 1), "pl_plan": D(2026, 11, 1)}
        st = zf.compute_ux(row, out, (20, 60, 20), {}, today=dt.date(2026, 11, 30))["status"]
        self.assertEqual(st, "Очікує транспорту для перевезення Європою")
        row["eu_disp"] = D(2026, 11, 20)
        self.assertEqual(zf.compute_ux(row, out, (20, 60, 20), {}, today=dt.date(2026, 11, 30))["status"], "У дорозі (їде Європою)")


# ================================================================================================ маршрути і строки
class RoutesAndLeadTimesTests(_Run):
    def tearDown(self):
        S.activate_profile()

    def test_registry(self):
        S.activate_profile("example_cn_cny_sea")
        self.assertIn("sea_direct", terms.routes())
        self.assertFalse(terms.route_has_hub("sea_direct"))
        self.assertEqual(terms.route_first_leg("sea_direct"), "sea")
        self.assertTrue(terms.route_has_hub("sea_europe"))
        self.assertEqual(terms.parse_route("海运"), "sea_direct")
        self.assertEqual(terms.parse_route("sea_direct"), "sea_direct")
        self.assertEqual(terms.route_lead_times("sea_direct"), {"transit_days": 35})
        S.activate_profile("example_ua_two_row")
        self.assertNotIn("sea_direct", terms.routes())                       # маршрути профілю не «протікають» в інший профіль

    def test_sea_direct_route(self):
        ords = [order("EU-001", currency="CNY", adv1_paid_date=D(2026, 9, 2), adv2_paid_date=D(2026, 10, 1),
                      production_date=D(2026, 9, 30), hub_arrival_plan=D(2026, 11, 1))]
        r, wb = self.run_ds("cn", dataset(ords), "example_cn_cny_sea", lang="en")
        st = self.summary_states(wb, {"EU-001"})
        self.assertEqual(st["EU-001"], ["in_transit_sea"])                  # морем без хабу: «пливе» до приходу
        self.assertNotIn("ZPolandArrivalNotConfirmed", r["problems"])
        self.assertEqual(r["problems"].get("ZPolandPlanIgnored"), 1)          # дата хабу для маршруту без хабу — не врахована

    def test_lead_rule_times(self):
        st = {"lead_rules": {"group": {"Foil": {"production_days": 21}, "Raw materials - Foil - Thin": {"production_days": 9}},
                             "supplier": {"fast foil bv": {"transit_days": 3}}}, "group_separator": " - "}
        self.assertEqual(zayavky.lead_rule_times(st, "Raw materials - Foil", None), {"production_days": 21})
        self.assertEqual(zayavky.lead_rule_times(st, "Raw materials - Foil - Thin", None), {"production_days": 9})  # найдовша
        self.assertEqual(zayavky.lead_rule_times(st, "Paper", "Fast Foil BV"), {"transit_days": 3})
        self.assertEqual(zayavky.lead_rule_times(st, None, None), {})

    def test_supplier_lead_times_change_the_delivery_date(self):
        ords = [order("EU-001", supplier="Fast Foil BV", adv1_paid_date=D(2026, 11, 2), production_date=D(2026, 12, 1)),
                order("EU-002", supplier="Other Ltd", adv1_paid_date=D(2026, 11, 2), production_date=D(2026, 12, 1))]
        r, wb = self.run_ds("lt", dataset(ords), "example_eu_eur", lang="en")
        ws = wb["Summary"]
        hdr = {c.value: c.column for c in ws[2] if c.value}
        deliv = {row[1].value: row[hdr["Estimated delivery date"] - 1].value for row in ws.iter_rows(min_row=3)
                 if row[1].value in ("EU-001", "EU-002")}
        self.assertEqual(deliv["EU-001"], D(2026, 12, 4))                      # постачальник: transit 3
        self.assertEqual(deliv["EU-002"], D(2026, 12, 8))                      # профіль: transit 7


# ================================================================================================ схеми оплат
class PaymentSchemeTests(_Run):
    def test_triggers_30_70(self):
        """example_eu_eur: 30 % у день заявки, 70 % — через 5 днів після виготовлення."""
        ords = [order("EU-001", request_date=D(2026, 11, 20), production_date=D(2026, 12, 10))]
        r, wb = self.run_ds("t3070", dataset(ords), "example_eu_eur", lang="en")
        pays = {p["type"]: p for p in self.payments(wb)}
        self.assertEqual(pays["1st part"]["sum"], 1500)
        self.assertEqual(pays["1st part"]["plan"], D(2026, 11, 20))
        self.assertEqual(pays["Final payment"]["sum"], 3500)
        self.assertEqual(pays["Final payment"]["plan"], D(2026, 12, 15))

    def test_prepayment_100(self):
        ords = [order("EU-001", request_date=D(2026, 11, 25))]
        r, wb = self.run_ds("pre", dataset(ords), "example_prepay_100", lang="en")
        pays = self.payments(wb)
        self.assertEqual([(p["type"], p["sum"], p["plan"]) for p in pays], [("Prepayment", 5000, D(2026, 11, 25))])

    def test_letter_of_credit(self):
        """example_lc_usd: 0 % при заявці, 100 % — акредитив через 5 днів після відвантаження з порту."""
        ords = [order("EU-001", currency="USD", production_date=D(2026, 12, 1), port_ship_date=D(2026, 12, 10)),
                order("EU-002", currency="USD", production_date=D(2026, 12, 1))]
        r, wb = self.run_ds("lc", dataset(ords), "example_lc_usd", lang="en")
        pays = {p["code"]: p for p in self.payments(wb)}
        self.assertEqual((pays["EU-001"]["type"], pays["EU-001"]["sum"], pays["EU-001"]["plan"]), ("Letter of credit", 5000, D(2026, 12, 15)))
        self.assertEqual(pays["EU-002"]["type"], "Letter of credit")
        self.assertIsNotNone(pays["EU-002"]["plan"])                          # відвантаження ще немає — стандартна дата як прогноз

    def test_legacy_payment_types_have_no_triggers(self):
        self.assertFalse(any(pt.get("trigger") for pt in S.defaults_for("example_ua_two_row")["zayavky"]["payment_types"]))

    def test_validator(self):
        ok = {"payment": {"shares": [100], "parts": [{"type": "lc", "trigger": {"event": "shipment", "days": -2}}]}}
        self.assertEqual(profile.validate_business(ok), [])
        bad = {"payment": {"shares": [100], "parts": [{"type": "cash", "trigger": {"event": "moon"}}]}}
        self.assertTrue(profile.validate_business(bad))
        self.assertTrue(profile.validate_business({"routes": {"x": {"stages": ["teleport"]}}}))
        self.assertTrue(profile.validate_business({"routes": {"x": {"stages": ["production", "hub"]}}}))
        self.assertTrue(profile.validate_business({"materials": {"foil": {}}}))
        self.assertTrue(profile.validate_business({"materials": {"x": {"consolidation": {"thickness_regex": "("}}}}))


# ================================================================================================ довільний матеріал
class MaterialTests(_Run):
    def tearDown(self):
        S.activate_profile()

    def test_material_profile_is_generated(self):
        mats = S.defaults_for("example_eu_eur")["profiles"]
        self.assertIn("film", mats)
        m = mats["film"]
        self.assertEqual(m["unit_kg"][:2], ["м2", "м²"])
        self.assertIn("thickness_regex", m["consolidation"])
        self.assertFalse(m["zayavky"]["containers"])
        self.assertEqual(m["business"]["names"]["UNIT"]["en"], "m²")

    def test_unit_token_follows_the_material(self):
        i18n.set_language("en", "both")
        try:
            en = {"language": {"report": "en", "ui": "en"}}
            S.load_effective(self.empty, {"input_profile": "example_eu_eur", "profile": "film", **en}, apply_language=True)
            self.assertEqual(i18n._L("Залишок, @@UNIT@@"), "Stock, m²")
            S.load_effective(self.empty, {"input_profile": "example_eu_eur", **en}, apply_language=True)
            self.assertEqual(i18n._L("Залишок, @@UNIT@@"), "Stock, kg")
        finally:
            i18n.set_language("uk", "both")

    def test_run_with_the_material(self):
        ds = dataset([order("EU-001", unit="m2", qty_planned=300.0, total_amount=900.0, request_date=D(2026, 11, 25))])
        for r_ in ds.items + ds.stock:
            if hasattr(r_, "unit"):
                r_.unit = "m2"
        r, wb = self.run_ds("film", ds, "example_eu_eur", extra={"profile": "film"}, lang="en")
        self.assertTrue(r["output_path"].endswith("_film.xlsx"), r["output_path"])
        self.assertNotIn("ZUnitNotKg", r["problems"])                         # «m2» — одиниця цього матеріалу
        text = " ".join(str(c.value) for w in wb.worksheets for row in w.iter_rows() for c in row if isinstance(c.value, str))
        self.assertIn("m²", text)

    def test_legacy_lak_flags_replace_the_hardcoded_checks(self):
        lak = S.defaults_for("example_ua_two_row")["profiles"]["lak"]
        self.assertTrue(lak["summary_keep_prod_date"])
        self.assertFalse(lak["zayavky"]["containers"])

    def test_cli_option(self):
        from foilcast import cli
        import io
        import contextlib
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf), self.assertRaises(SystemExit):
            cli.main(["--help"])
        self.assertIn("--material", buf.getvalue())


class CoreHasNoHardcodedMaterialTests(unittest.TestCase):
    def test_engine_does_not_compare_with_lak(self):
        import re
        bad = []
        for f in ("zayavky.py", "writer.py", "processor.py", "settings.py", "forecast.py", "payplan.py"):
            with open(os.path.join(ROOT, "foilcast", "engine", f), encoding="utf-8") as fh:
                for i, line in enumerate(fh, 1):
                    if re.search(r"""profile["']?\)?\s*==\s*["']lak["']""", line):
                        bad.append((f, i, line.strip()))
        self.assertEqual(bad, [])

class UserPaymentTriggerTests(unittest.TestCase):
    """0.1.0: опційно — від якої події рахувати кожну частину оплати (settings.json → zayavky.payment_triggers)."""

    def test_default_keeps_current_rules(self):
        from foilcast.engine import settings as S
        eff = S.load_effective(None, {})[0]
        self.assertEqual({k: v["event"] for k, v in eff["zayavky"]["payment_triggers"].items()},
                         {"adv1": "default", "adv2": "default", "rest": "default"})
        self.assertFalse(any(pt.get("trigger_src") == "user" for pt in eff["zayavky"]["payment_types"]))

    def test_user_event_sets_plan_date(self):
        import datetime as dt
        from foilcast.engine import settings as S, zayavky as Z
        eff, warns = S.load_effective(None, {"zayavky": {"payment_triggers": {"adv2": {"event": "shipment", "days": -5},
                                                                              "rest": {"event": "delivery", "days": 10}}}})[:2]
        pts = {p["id"]: p for p in eff["zayavky"]["payment_types"]}
        val = {"port_date": dt.date(2026, 10, 10), "prod_date": dt.date(2026, 9, 1)}
        self.assertEqual(Z.trigger_date(pts["adv2"], val), (dt.date(2026, 10, 5), True))
        self.assertEqual(Z.trigger_date(pts["rest"], val), (None, True))          # події ще немає -> стандартна дата як прогноз
        self.assertEqual(Z.trigger_date(pts["adv1"], val), (None, False))         # "default" — без змін

    def test_bad_values_warn_and_keep_default(self):
        from foilcast.engine import settings as S
        eff, warns = S.load_effective(None, {"zayavky": {"payment_triggers": {"adv1": {"event": "moon", "days": 3},
                                                                              "adv2": {"event": "order", "days": "x"}}}})[:2]
        pts = {p["id"]: p for p in eff["zayavky"]["payment_types"]}
        self.assertIsNone(pts["adv1"].get("trigger"))
        self.assertEqual(pts["adv2"]["trigger"], {"event": "order", "days": 0})
        self.assertTrue(any("moon" in str(w) for w in warns) and any("adv2.days" in str(w) for w in warns))

    def test_editable_and_events_in_sync(self):
        from foilcast.engine import settings as S, zayavky as Z, profile as P
        self.assertEqual(set(S.PAYMENT_EVENTS), set(Z.TRIGGER_EVENTS))
        self.assertEqual(set(S.PAYMENT_EVENTS), set(P._EVENTS))
        for pid in S.PAYMENT_PART_IDS:
            self.assertIn(("zayavky", "payment_triggers", pid, "event"), S.EDITABLE)
            self.assertEqual(S.EDITABLE[("zayavky", "payment_triggers", pid, "days")], (int, -365, 365))



if __name__ == "__main__":
    unittest.main(verbosity=1)
