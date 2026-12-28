"""Фаза 2: ідентифікатори, каталоги мов і профілі вхідного формату (СИНТЕТИЧНІ дані).

Запуск: python tests/profile_test.py
Що доводить:
  1. каталог мов: усі ключі, що використовує код, існують; однакові ключі й плейсхолдери в усіх мовах;
  2. розпізнавання термінів (стани, види оплат, маршрути, валюти, джерела, «ні») не залежить від вшитого тексту;
  3. завантажувач профілів: валідація, захист ідентифікатора, пошук у каталогах, невідомий профіль — попередження;
  4. engine керується профілем: ті самі дані з англійськими заголовками (профіль test_en) дають ТІ САМІ значення,
     що й з заголовками example_ua_two_row (без жодних змін коду).
"""
import copy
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

import openpyxl  # noqa: E402

from foilcast.engine import detect, profile, readers, settings as S, terms  # noqa: E402
from foilcast.engine import run_processing  # noqa: E402

FIXTURE_PROFILES = os.path.join(ROOT, "tests", "fixtures", "profiles")
PKG = os.path.join(ROOT, "foilcast")

# карта заголовків синтетичних файлів legacy -> профіль test_en
HEADER_MAP = {
    "Внутренний код ТМЦ": "Item code", "Наименование": "Item name", "Группа ТМЦ": "Item group",
    "Дата последнего движения": "Last movement date", "Дата последнего прихода": "Last receipt date", "Ед.изм.": "Unit",
    "Зарезервировано": "Reserved", "Свободный остаток": "Available balance", "Кол-во": "Qty", "Цена": "Unit price",
    "Стоимость": "Amount", "Дата операции": "Operation date", "Объект учёта": "Item (accounting object)",
    "Цена продажная": "Sales price", "Валюта продажной цены": "Sales price currency",
    "Дней с последнего прихода": "Days since last receipt", "Дней с последнего движения": "Days since last movement",
}


def _translate_headers(src, dst, rows):
    """Копія книги, у якій тексти заголовків (перші `rows` рядків, крім службового тексту звіту) замінено за HEADER_MAP."""
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    for row in ws.iter_rows(min_row=1, max_row=rows):
        for c in row:
            v = c.value
            if not isinstance(v, str):
                continue
            if v in HEADER_MAP:
                c.value = HEADER_MAP[v]
            elif v.startswith("Остаток на"):
                c.value = v.replace("Остаток на", "Balance at", 1)
    wb.save(dst)


class _EnvProfiles(unittest.TestCase):
    """Підключає тестовий каталог профілів (FOILCAST_PROFILES_DIR) на час класу."""

    extra_dir = FIXTURE_PROFILES

    @classmethod
    def setUpClass(cls):
        cls._old = os.environ.get(profile.ENV_DIR)
        os.environ[profile.ENV_DIR] = cls.extra_dir
        profile.reset_cache()

    @classmethod
    def tearDownClass(cls):
        if cls._old is None:
            os.environ.pop(profile.ENV_DIR, None)
        else:
            os.environ[profile.ENV_DIR] = cls._old
        profile.reset_cache()


# ------------------------------------------------------------------------------------------------ 1. каталоги мов
class CatalogTests(unittest.TestCase):
    def _catalogs(self):
        out = {}
        for f in sorted(os.listdir(terms.LOCALES_DIR)):
            if f.endswith(".json") and not f.startswith("_"):
                with open(os.path.join(terms.LOCALES_DIR, f), encoding="utf-8") as fh:
                    out[f[:-5]] = {k: v for k, v in json.load(fh).items() if not k.startswith("_")}
        return out

    def test_default_language_present_and_nonempty(self):
        cats = self._catalogs()
        self.assertIn(terms.DEFAULT_LANG, cats)
        self.assertGreater(len(cats[terms.DEFAULT_LANG]), 50)
        self.assertTrue(all(isinstance(v, str) and v.strip() for v in cats[terms.DEFAULT_LANG].values()))

    def test_all_languages_have_same_keys_and_placeholders(self):
        cats = self._catalogs()
        base = cats[terms.DEFAULT_LANG]
        ph = lambda s: sorted(re.findall(r"\{(\w+)\}", s))
        for lang, cat in cats.items():
            self.assertEqual(sorted(cat), sorted(base), f"мова {lang}: набір ключів відрізняється від {terms.DEFAULT_LANG}")
            for k, v in cat.items():
                self.assertEqual(ph(v), ph(base[k]), f"мова {lang}, ключ {k}: плейсхолдери відрізняються")

    def test_every_key_used_in_code_exists(self):
        base = self._catalogs()[terms.DEFAULT_LANG]
        rx = re.compile(r"""(?:\blabels?|\blabel|terms\.sheet|\bsheet|_terms\.label|T_\.label)\(\s*["']([a-z_]+(?:\.[a-z_0-9]+)+|[a-z_]+)["']""")
        sheet_rx = re.compile(r"""(?:terms\.sheet|\bsheet|sheet_aliases|get_sheet|has_sheet|find_sheet_name)\([^"']*["']([a-z_]+)["']""")
        bad = []
        for d, _dirs, files in os.walk(PKG):
            for f in files:
                if not f.endswith(".py"):
                    continue
                with open(os.path.join(d, f), encoding="utf-8") as fh:
                    src = fh.read()
                for m in re.finditer(r"""\b(?:terms\.|_terms\.|T_\.)?(?:label|labels|is_label|starts_with_label|contains_label|ends_with_label|row_source_label)\(\s*["']([a-z_]+\.[a-z_0-9.]+)["']""", src):
                    key = m.group(1)
                    if key.endswith((".", "_")):                      # динамічний ключ «префікс» + id: є хоч один ключ із префіксом
                        if not any(k.startswith(key) for k in base):
                            bad.append((f, key + "*"))
                    elif key not in base:
                        bad.append((f, key))
                for m in re.finditer(r"""\b(?:terms\.|_terms\.)?(?:sheet|sheet_aliases)\(\s*["']([a-z_]+)["']""", src):
                    if "sheet." + m.group(1) not in base:
                        bad.append((f, "sheet." + m.group(1)))
                for m in re.finditer(r"""\b(?:get_sheet|has_sheet|find_sheet_name)\([^,()]+,\s*["']([a-z_]+)["']""", src):
                    if "sheet." + m.group(1) not in base:
                        bad.append((f, "sheet." + m.group(1)))
        self.assertEqual(bad, [], f"ключі, яких немає в каталозі: {bad}")

    def test_label_formatting_and_fallback(self):
        self.assertEqual(terms.label("status.order_by_date", date="05.12"), "Замовити до 05.12")
        self.assertEqual(terms.label("no.such.key"), "no.such.key")        # невідомий ключ — сам ключ, а не помилка

    def test_set_language_rejects_unknown(self):
        with self.assertRaises(ValueError):
            terms.set_language("xx")
        self.assertEqual(terms.language(), terms.DEFAULT_LANG)


class NoTextDecisionsTests(unittest.TestCase):
    """Критерій фази 2: engine не ухвалює рішень за кириличним текстом (порівняння, ключі словників, startswith …)."""

    # дозволені винятки: відображення одиниць розміру файла у GUI (не логіка даних)
    ALLOWED = {("gui/main_window.py", "ГБ"), ("gui/main_window.py", "Б")}

    def test_no_cyrillic_logic_keys(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("inventory_literals", os.path.join(ROOT, "tools", "inventory_literals.py"))
        inv = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(inv)
        bad = [(f"{rel}:{ln}", txt[:60]) for rel, ln, cat, txt in inv.scan()
               if cat == "logic_key" and (rel, txt) not in self.ALLOWED]
        self.assertEqual(bad, [], "рішення за текстом замість ідентифікатора: " + str(bad))


# ------------------------------------------------------------------------------------------------ 2. розпізнавання
class RecognitionTests(unittest.TestCase):
    def test_states_roundtrip(self):
        for sid in terms.STATES + (terms.S_TRANSIT, terms.S_FORECAST):
            self.assertEqual(terms.state_id(terms.label("state." + sid)), sid)
            self.assertEqual(terms.state_id(" " + terms.label("state." + sid).upper() + " "), sid)   # регістр і пробіли
        self.assertIsNone(terms.state_id("щось інше"))
        self.assertTrue(terms.is_transit(terms.S_SEA) and terms.is_transit(terms.S_EU) and not terms.is_transit(terms.S_REQUEST))

    def test_state_label_prefers_renamed_column(self):
        st = {"zayavky": {"columns": [{"id": "in_production", "title": "My production"}]}}
        self.assertEqual(terms.state_label("in_production", st), "My production")
        self.assertEqual(terms.state_id("my production", st), "in_production")
        self.assertEqual(terms.state_label("supplier_stock", st), terms.label("state.supplier_stock"))

    def test_parts(self):
        self.assertEqual(terms.part_id("1-ша частина"), "adv1")
        self.assertEqual(terms.part_id("rest"), "rest")
        self.assertEqual(terms.part_label("adv2"), "2-га частина")
        self.assertIsNone(terms.part_id("невідомо"))

    def test_routes_currency_flags(self):
        self.assertEqual(terms.parse_route("Море + Європа"), terms.ROUTE_SEA)
        self.assertEqual(terms.parse_route("  європа "), terms.ROUTE_EU)
        self.assertEqual(terms.parse_route("UA"), terms.ROUTE_UA)
        self.assertEqual(terms.parse_route(None), terms.ROUTE_SEA)
        self.assertEqual(terms.parse_route("щось"), terms.ROUTE_SEA)          # нерозпізнане — основний маршрут
        self.assertEqual(terms.parse_currency("Долар"), "USD")
        self.assertEqual(terms.parse_currency("€"), "EUR")
        self.assertEqual(terms.parse_currency("грн."), "UAH")
        self.assertIsNone(terms.parse_currency(""))
        self.assertEqual(terms.parse_currency("CNY"), "CNY")                  # невідома валюта — як є
        for w in ("ні", "Нет", "NO", "0", "false"):
            self.assertTrue(terms.is_false_flag(w), w)
        self.assertFalse(terms.is_false_flag("так"))
        self.assertEqual(terms.match_mode("Повний шлях"), "path")
        self.assertEqual(terms.match_mode(""), "name")

    def test_sources_and_materials(self):
        self.assertEqual(terms.source_id("Списано у виробництво"), "spysano")
        self.assertEqual(terms.source_id("Системна дата"), "system_date")
        self.assertEqual(terms.source_id("Мої заявки", {"sources": {"zayavky": {"label": "Мої заявки"}}}), "zayavky")
        self.assertEqual(terms.material_id("Лаки"), "lak")
        self.assertEqual(terms.material_of_filename("result_2026-11-13_101500_Лаки.xlsx"), "lak")
        self.assertEqual(terms.material_of_filename("result_2026-11-13_101500.xlsx"), "foil")
        self.assertTrue(terms.is_summary_filename("result_x_Зведення.xlsx"))

    def test_sheets_found_in_any_language_and_custom_names(self):
        names = ["Огляд", "Мій план", "Оплати_список"]
        self.assertEqual(terms.find_sheet_name(names, "overview"), "Огляд")
        self.assertEqual(terms.find_sheet_name(names, "payment_plan", extra=("Мій план",)), "Мій план")
        self.assertIsNone(terms.find_sheet_name(names, "problems"))

    def test_tagged_strings_behave_as_text(self):
        s = terms.TodaySrc("з файла", "stock")
        self.assertEqual(s, "з файла")
        self.assertEqual(json.loads(json.dumps({"x": s}))["x"], "з файла")
        self.assertEqual(terms.kind_of(s), "stock")
        self.assertEqual(terms.kind_of("plain", "dflt"), "dflt")
        w = terms.serious_warning("щось")
        self.assertTrue(terms.is_serious(w) and terms.is_serious(str(w)) and not terms.is_serious("звичайне"))


class SnapshotCompatTests(unittest.TestCase):
    """Знімок попереднього звіту: старий (назви стану й виду оплати текстом) порівнюється з новим (ідентифікатори)."""

    def _rows(self, state, opened):
        return [("meta", "x", "2026-11-13", "2026-11-13 10:00:00"),
                ("item", "90001", "Тест", 100, 50, 150, 0, 5.0),
                ("batch", "90001|k", "90001", "Тест", state, 50, opened, "Постачальник", "USD")]

    def test_old_text_snapshot_vs_new_ids(self):
        from foilcast.engine import analytics
        prev = self._rows("У дорозі (пливе)", "1-ша частина=100.00;2-га частина=200.00")
        cur = self._rows("in_transit_sea", "adv2=200.00")
        res = analytics.compare(prev, cur)
        self.assertEqual(res["state"], [], "той самий стан (текст vs id) не має вважатися зміною")
        self.assertEqual([(t, v) for _x, t, v in res["paid"]], [("adv1", 100.0)])

    def test_state_change_detected_in_either_format(self):
        from foilcast.engine import analytics
        prev = self._rows("Заявка", "adv1=100.00")
        cur = self._rows("in_production", "adv1=100.00")
        res = analytics.compare(prev, cur)
        self.assertEqual(len(res["state"]), 1)
        self.assertEqual(res["paid"], [])


# ------------------------------------------------------------------------------------------------ 3. завантажувач
class LoaderTests(_EnvProfiles):
    def test_builtin_profile_is_valid(self):
        d = profile.load()
        self.assertEqual(profile.validate(d, d["id"]), [])
        self.assertEqual(profile.origin_of(profile.DEFAULT_ID), "builtin")

    def test_defaults_for_default_equals_defaults(self):
        eff = S.defaults_for()
        self.assertEqual(eff["sources"], S.DEFAULTS["sources"])
        self.assertEqual(eff["unit_kg"], S.DEFAULTS["unit_kg"])
        self.assertEqual(eff["input_profile"], profile.DEFAULT_ID)

    def test_defaults_for_is_a_copy(self):
        a = S.defaults_for()
        a["sources"]["zalyshky"]["fields"]["code"] = "CHANGED"
        self.assertNotEqual(S.defaults_for()["sources"]["zalyshky"]["fields"]["code"], "CHANGED")
        self.assertNotEqual(profile.load()["sources"]["zalyshky"]["fields"]["code"], "CHANGED")

    def test_id_is_restricted(self):
        for bad in ("../x", "a/b", "A", "", "x" * 41, "name.json", None, 5):
            self.assertFalse(profile.valid_id(bad), repr(bad))
            if bad not in ("", None):
                with self.assertRaises(profile.ProfileError):
                    profile.load(bad)
        self.assertIsNone(profile.path_of("../example_ua_two_row"))

    def test_unknown_profile(self):
        with self.assertRaises(profile.ProfileError) as cm:
            profile.load("nope")
        self.assertIn("не знайдено", str(cm.exception))

    def test_extra_dir_profile_visible(self):
        self.assertIn("test_en", profile.available())
        self.assertEqual(profile.origin_of("test_en"), "env")
        self.assertEqual(profile.validate(profile.load("test_en"), "test_en"), [])

    def test_validation_reports_problems(self):
        d = copy.deepcopy(profile.load())
        del d["sources"]["spysano"]["fields"]["qty"]
        d["sources"]["dovidnyk"]["optional_fields"] = ["group", "ghost"]
        d["detect"]["order"] = ["zayavky", "nonrole"]
        d["sources"]["zalyshky"]["header_row"] = 0
        errs = " | ".join(profile.validate(d, d["id"]))
        for frag in ("spysano.fields.qty", "«ghost»", "нonrole".replace("н", "n"), "header_row"):
            self.assertIn(frag, errs)
        self.assertTrue(profile.validate({"id": "x"}, "x"))                 # немає розділів
        self.assertTrue(profile.validate([], "x"))                          # корінь не об'єкт

    def test_id_mismatch_with_filename_rejected(self):
        d = copy.deepcopy(profile.load())
        d["id"] = "other"
        self.assertTrue(any("id у файлі" in e for e in profile.validate(d, "example_ua_two_row")))

    def test_broken_user_profile_does_not_break_others(self):
        tmp = tempfile.mkdtemp(prefix="foilcast_prof_")
        try:
            with open(os.path.join(tmp, "broken.json"), "w", encoding="utf-8") as fh:
                fh.write("{ not json")
            with open(os.path.join(tmp, "incomplete.json"), "w", encoding="utf-8") as fh:
                json.dump({"id": "incomplete"}, fh)
            old = os.environ[profile.ENV_DIR]
            os.environ[profile.ENV_DIR] = tmp
            profile.reset_cache()
            try:
                for bad in ("broken", "incomplete"):
                    with self.assertRaises(profile.ProfileError):
                        profile.load(bad)
                self.assertTrue(profile.merged_aliases().get("unit_kg"))   # розпізнавання працює без пошкоджених
                self.assertEqual(profile.load()["id"], profile.DEFAULT_ID)
            finally:
                os.environ[profile.ENV_DIR] = old
                profile.reset_cache()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_builtin_cannot_be_overridden_by_extra_dir(self):
        tmp = tempfile.mkdtemp(prefix="foilcast_prof_")
        try:
            d = copy.deepcopy(profile.load())
            d["title"] = "HIJACK"
            with open(os.path.join(tmp, f"{profile.DEFAULT_ID}.json"), "w", encoding="utf-8") as fh:
                json.dump(d, fh)
            old = os.environ[profile.ENV_DIR]
            os.environ[profile.ENV_DIR] = tmp
            profile.reset_cache()
            try:
                self.assertNotEqual(profile.load()["title"], "HIJACK")
            finally:
                os.environ[profile.ENV_DIR] = old
                profile.reset_cache()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_merged_aliases_union_default_first(self):
        m = profile.merged_aliases()
        self.assertEqual(m["unit_kg"][:3], profile.load()["aliases"]["unit_kg"][:3])
        self.assertIn("footer_row_patterns", m)
        self.assertEqual(len(m["footer_row_patterns"]), 2)                  # legacy + test_en
        self.assertEqual(readers.footer_count(["Total rows: 7"]), 7)
        self.assertEqual(readers.footer_count(["Всего строк: 9"]), 9)

    def test_effective_settings_unknown_input_profile_warns_and_falls_back(self):
        eff, warns, _p = S.load_effective(overrides={"input_profile": "nope"})
        self.assertEqual(eff["input_profile"], profile.DEFAULT_ID)
        self.assertTrue([w for w in warns if terms.kind_of(w) == "input_profile_invalid"], str(warns))
        self.assertEqual(eff["sources"], S.DEFAULTS["sources"])

    def test_effective_settings_uses_chosen_profile(self):
        eff, warns, _p = S.load_effective(overrides={"input_profile": "test_en"})
        self.assertEqual(eff["input_profile"], "test_en")
        self.assertEqual(eff["sources"]["zalyshky"]["fields"]["code"], "Item code")
        self.assertFalse([w for w in warns if terms.kind_of(w) == "input_profile_invalid"])

    def test_user_settings_can_pick_profile_and_override_header_row(self):
        tmp = tempfile.mkdtemp(prefix="foilcast_set_")
        try:
            p = os.path.join(tmp, "settings.json")
            with open(p, "w", encoding="utf-8") as fh:
                json.dump({"input_profile": "test_en", "sources": {"spysano": {"header_row": 9}}}, fh)
            eff, _w, _ = S.load_effective(p)
            self.assertEqual(eff["input_profile"], "test_en")
            self.assertEqual(eff["sources"]["spysano"]["header_row"], 9)                       # користувач > профіль
            self.assertEqual(eff["sources"]["spysano"]["fields"]["qty"], "Qty")                # решта — з профілю
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


# ------------------------------------------------------------------------------------------------ 4. engine за профілем
class EngineByProfileTests(_EnvProfiles):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        from tests import synth
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_pe_")
        d = os.path.join(cls.tmp, "in")
        os.makedirs(d)
        cls.legacy = {}
        synth.make_zalyshky(os.path.join(d, "zal_uk.xlsx"))
        synth.make_spysano(os.path.join(d, "sp_uk.xlsx"))
        synth.make_dovidnyk(os.path.join(d, "dov_uk.xlsx"))
        cls.legacy = {"zalyshky": os.path.join(d, "zal_uk.xlsx"), "spysano": os.path.join(d, "sp_uk.xlsx"),
                      "dovidnyk": os.path.join(d, "dov_uk.xlsx")}
        cls.english = {}
        for sid, rows in (("zalyshky", 2), ("spysano", 5), ("dovidnyk", 4)):
            cls.english[sid] = os.path.join(d, f"{sid}_en.xlsx")
            _translate_headers(cls.legacy[sid], cls.english[sid], rows)
        cls.ov = {"zayavky": {"today": "2026-11-13"}}

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)
        super().tearDownClass()

    def _grid(self, path, from_row=3):
        wb = openpyxl.load_workbook(path)
        ws = wb[terms.sheet("summary")]
        return [[c.value for c in row] for row in ws.iter_rows(min_row=from_row)]

    def test_english_files_not_readable_with_legacy_profile(self):
        """Той самий англомовний файл без потрібного профілю — зрозуміла помилка (а не мовчазний порожній результат)."""
        from foilcast.engine import ProcessingError
        with self.assertRaises(ProcessingError):
            run_processing(self.english, os.path.join(self.tmp, "o_bad"), overrides=self.ov)

    def test_same_values_with_english_profile(self):
        r1 = run_processing(self.legacy, os.path.join(self.tmp, "o_uk"), overrides=self.ov)
        r2 = run_processing(self.english, os.path.join(self.tmp, "o_en"),
                            overrides={**self.ov, "input_profile": "test_en"})
        g1, g2 = self._grid(r1["output_path"]), self._grid(r2["output_path"])
        self.assertGreater(len(g1), 3)
        self.assertEqual(g1, g2, "значення й формули «Зведення» (від 3-го рядка) мають збігатися")
        self.assertEqual((r1["items"], r1["months"]), (r2["items"], r2["months"]))
        self.assertEqual(r1["problems"], r2["problems"])

    def test_cli_input_profile_option(self):
        from foilcast import cli
        out = os.path.join(self.tmp, "o_cli")
        rc = cli.main(["--zalyshky", self.english["zalyshky"], "--spysano", self.english["spysano"],
                       "--dovidnyk", self.english["dovidnyk"], "--out", out, "--today", "2026-11-13",
                       "--input-profile", "test_en"])
        self.assertEqual(rc, 0)
        self.assertTrue([f for f in os.listdir(out) if f.startswith("result_") and f.endswith(".xlsx")])

    def test_detect_role_by_active_profile(self):
        eff, _w, _ = S.load_effective(overrides={"input_profile": "test_en"})
        for sid, p in self.english.items():
            self.assertEqual(detect.detect_role(p, eff)[0], sid, sid)
        roles, rest = detect.assign_roles(list(self.english.values()), eff)
        self.assertEqual(set(roles), {"zalyshky", "spysano", "dovidnyk"})
        self.assertFalse(rest)

    def test_detect_role_hints_other_profile(self):
        """Файл іншого профілю не визначається мовчки: підказка, який профіль вибрати."""
        eff_uk, _w, _ = S.load_effective()
        role, why = detect.detect_role(self.english["spysano"], eff_uk)
        self.assertIsNone(role)
        self.assertIn("test_en", why)
        eff_en, _w, _ = S.load_effective(overrides={"input_profile": "test_en"})
        role, why = detect.detect_role(self.legacy["spysano"], eff_en)
        self.assertIsNone(role)
        self.assertIn(profile.DEFAULT_ID, why)

    def test_legacy_detect_unchanged(self):
        eff, _w, _ = S.load_effective()
        for sid, p in self.legacy.items():
            self.assertEqual(detect.detect_role(p, eff)[0], sid, sid)


# ------------------------------------------------------------------------------------------------ 0.1.1: приватний точний профіль
class PrivateProfileTests(unittest.TestCase):
    """Публічний профіль узагальнений (example_ua_two_row); точний профіль установки — приватний файл поза репозиторієм."""

    def setUp(self):
        self._old = os.environ.get(profile.ENV_DIR)
        self.tmp = tempfile.mkdtemp(prefix="foilcast_priv_")
        profile.reset_cache()

    def tearDown(self):
        if self._old is None:
            os.environ.pop(profile.ENV_DIR, None)
        else:
            os.environ[profile.ENV_DIR] = self._old
        shutil.rmtree(self.tmp, ignore_errors=True)
        profile.reset_cache()

    def test_old_id_without_private_file_maps_to_public_example(self):
        os.environ.pop(profile.ENV_DIR, None)
        profile.reset_cache()
        self.assertNotIn("legacy_ua_1c", profile.available())
        self.assertEqual(profile.canonical_id("legacy_ua_1c"), "example_ua_two_row")
        self.assertEqual(profile.load("legacy_ua_1c")["id"], "example_ua_two_row")
        self.assertTrue(profile.uses_legacy_orders_workbook("legacy_ua_1c"))

    def test_private_profile_with_old_id_overrides_and_inherits(self):
        with open(os.path.join(self.tmp, "legacy_ua_1c.json"), "w", encoding="utf-8") as f:
            json.dump({"id": "legacy_ua_1c", "extends": "example_ua_two_row", "title": "private",
                       "business": {"names": {"INT": "SyntheticCo"}}}, f)
        os.environ[profile.ENV_DIR] = self.tmp
        profile.reset_cache()
        self.assertEqual(profile.canonical_id("legacy_ua_1c"), "legacy_ua_1c")
        d = profile.load("legacy_ua_1c")
        self.assertEqual(d["id"], "legacy_ua_1c")
        self.assertEqual(d["business"]["names"]["INT"], "SyntheticCo")
        self.assertEqual(d["sources"], profile.load("example_ua_two_row")["sources"])
        self.assertTrue(profile.uses_legacy_orders_workbook("legacy_ua_1c"))

    def test_native_profile_is_not_legacy_workbook(self):
        self.assertFalse(profile.uses_legacy_orders_workbook("foilcast_native"))

    def test_public_example_uses_neutral_names(self):
        names = profile.load("example_ua_two_row")["business"]["names"]
        self.assertEqual((names["INT"], names["COMPANY"]), ("Intermediary", "КОМПАНІЯ"))     # реальні назви — лише tools/scan_public.py

    def test_source_zip_excludes_private_files(self):
        sys.path.insert(0, os.path.join(ROOT, "tools"))
        import make_source_zip as M
        for rel in ("profiles/legacy_ua_1c.json", "PRIVATE_FoilCast_settings_legacy_ua_1c.json",
                    "docs/PRIVATE_notes.md", "settings.private.json"):
            self.assertTrue(M.excluded(rel), rel)
        self.assertFalse(M.excluded("foilcast/profiles/example_ua_two_row.json"))


if __name__ == "__main__":
    unittest.main(verbosity=1)
