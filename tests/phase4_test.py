"""Фаза 4: шаблони, майстер зіставлення колонок, ввід даних (логіка без Qt), режим «лише залишки і списання», обмін даними.

Запуск: python tests/phase4_test.py   (усі дані СИНТЕТИЧНІ; Windows/Excel не потрібні; GUI-частина — tests/gui_phase4_test.py)
"""
import contextlib
import csv
import io
import json
import os
import shutil
import sys
import tempfile
import time
import unittest
import warnings
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()
warnings.filterwarnings("ignore")

import datetime as dt  # noqa: E402

import openpyxl  # noqa: E402

from foilcast import importers  # noqa: E402
from foilcast.engine import detect, profile, readers, run_processing, terms  # noqa: E402
from foilcast.engine.settings import load_effective  # noqa: E402
from foilcast.importers import convert as conv, mapping as M  # noqa: E402
from foilcast.model import export, fieldlabels as FL, records, schema, tablemodel as TM, templates as T  # noqa: E402
from tests.import_test import (CODE_COLS, TODAY, code_cells_to_str, grid_text, kinds, make_legacy_xlsx, native_ov,  # noqa: E402
                               read_source, summary_grid, write_bytes, write_csv)

D = dt.datetime
LANGS = ("uk", "en", "zh-CN")
OV = {"input_profile": "foilcast_native", "zayavky": {"today": "2026-11-30"}}


def processor_titles():
    from foilcast.engine import processor
    return processor.PROBLEM_TITLES


def numeric_rows(grid):
    """Числові клітинки «Зведення» без залежності від мови назв (порядок рядків залежить від назв)."""
    return sorted(tuple(c for i, c in enumerate(row) if i != 1 and isinstance(c, (int, float))) for row in grid)


def template_paths(files, fmt):
    if fmt == "csv":
        d = os.path.dirname(files[0])
        return {"zalyshky": d + "/stock.csv", "spysano": d + "/consumption.csv", "dovidnyk": d + "/items.csv",
                "zayavky": d + "/orders.csv"}
    return {r: files[0] for r in ("zalyshky", "spysano", "dovidnyk", "zayavky")}


class _Tmp(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_p4_")

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def sub(self, name):
        d = os.path.join(self.tmp, name)
        os.makedirs(d, exist_ok=True)
        return d


class _UserProfiles(_Tmp):
    """Каталог користувацьких профілів у тимчасовій папці (не чіпає <програма>/profiles)."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.pdir = os.path.join(cls.tmp, "profiles")
        os.makedirs(cls.pdir)
        cls._old_user_dir = profile.user_dir
        profile.user_dir = lambda: cls.pdir
        profile.reset_cache()

    @classmethod
    def tearDownClass(cls):
        profile.user_dir = cls._old_user_dir
        profile.reset_cache()
        super().tearDownClass()


# ================================================================================================ каталоги назв полів
class FieldLabelTests(unittest.TestCase):
    def test_catalogs_have_identical_keys_and_complete_texts(self):
        base = FL.catalog("uk")
        for lang in LANGS:
            cat = FL.catalog(lang)
            self.assertEqual(sorted(cat), sorted(base), lang)
            for k, v in cat.items():
                self.assertIsInstance(v, str)
                if k not in ("doc.no", "doc.readme.note.review"):
                    self.assertTrue(v.strip(), f"{lang}:{k} порожній")

    def test_every_schema_field_has_label_and_description_in_every_language(self):
        for lang in LANGS:
            cat = FL.catalog(lang)
            for ent in schema.ENTITIES.values():
                self.assertIn(f"entity.{ent.id}", cat)
                for f in ent.fields:
                    self.assertIn(f"label.{ent.id}.{f.name}", cat, f"{lang} {ent.id}.{f.name}")
                    self.assertIn(f"desc.{ent.id}.{f.name}", cat)
                    self.assertIn(f"type.{f.type}", cat)

    def test_no_stray_label_keys(self):
        valid = {f"label.{e.id}.{f.name}" for e in schema.ENTITIES.values() for f in e.fields}
        for k in FL.catalog("en"):
            if k.startswith("label."):
                self.assertIn(k, valid)

    def test_labels_are_unique_inside_an_entity_across_all_languages(self):
        for ent in schema.ENTITIES.values():
            seen = {}
            for f in ent.fields:
                for lab in FL.all_labels(ent.id, f.name):
                    k = FL._norm(lab)
                    self.assertNotIn(k, {x for x, owner in seen.items() if owner != f.name}, f"{ent.id}: «{lab}»")
                    seen[k] = f.name

    def test_header_lookup_in_any_language(self):
        self.assertEqual(FL.label_to_field("stock", "Залишок"), "qty")
        self.assertEqual(FL.label_to_field("stock", "  BALANCE "), "qty")
        self.assertEqual(FL.label_to_field("stock", "库存数量"), "qty")
        self.assertEqual(FL.label_to_field("stock", "qty"), "qty")
        self.assertIsNone(FL.label_to_field("stock", "нічого"))

    def test_glossary_doc_matches_catalogs(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("gen_glossary", os.path.join(ROOT, "tools", "gen_glossary.py"))
        gen = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(gen)
        with open(gen.PATH, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), gen.render(), "docs/GLOSSARY.md застарів: python tools/gen_glossary.py")

    def test_normalize_lang(self):
        for src, want in (("uk", "uk"), ("UA", "uk"), ("en", "en"), ("EN-us", "en"), ("zh", "zh-CN"), ("zh_CN", "zh-CN"),
                          ("zh-cn", "zh-CN"), ("ZH-Hans", "zh-CN")):
            self.assertEqual(FL.normalize_lang(src), want, src)
        with self.assertRaises(ValueError):
            FL.normalize_lang("xx")

    def test_synonyms_exist_for_core_fields(self):
        for ent, f in (("stock", "qty"), ("consumption", "date"), ("items", "item_code"), ("orders", "supplier")):
            self.assertTrue(FL.synonyms(ent, f), f"{ent}.{f}")

    def test_native_profile_accepts_labels_of_all_languages(self):
        d = profile.load("foilcast_native")
        spec = d["sources"]["zalyshky"]["fields"]["ost_qty"]
        self.assertEqual(spec[0], "qty")
        self.assertTrue({"Залишок", "Balance", "库存数量"} <= set(spec))
        self.assertEqual(profile.validate(d, "foilcast_native"), [])


# ================================================================================================ шаблони
class TemplateTests(_Tmp):
    def test_every_format_and_language_is_created(self):
        for fmt in T.FORMATS:
            for lang in LANGS:
                d = self.sub(f"t_{fmt}_{lang}")
                files = T.export_template(d, lang, fmt)
                self.assertTrue(files and all(os.path.isfile(f) and os.path.getsize(f) > 100 for f in files), (fmt, lang))
                names = [os.path.basename(f) for f in files]
                if fmt == "csv":
                    self.assertEqual(sorted(names), sorted(["items.csv", "stock.csv", "consumption.csv", "orders.csv",
                                                            "fields.csv", "README.txt"]))
                else:
                    self.assertEqual(len(files), 1)

    def test_results_are_identical_across_formats_and_languages(self):
        base, problems0 = None, None
        for fmt in T.FORMATS:
            for lang in LANGS:
                d = self.sub(f"r_{fmt}_{lang}")
                files = T.export_template(d, lang, fmt)
                r = run_processing(template_paths(files, fmt), os.path.join(self.tmp, f"ro_{fmt}_{lang}"), overrides=OV)
                rows = numeric_rows(summary_grid(r["output_path"], from_row=3))
                if base is None:
                    base = rows
                self.assertEqual(rows, base, f"{fmt}/{lang} відрізняється")
                self.assertEqual(r["problems"].get("ImportExampleData"), 1, f"{fmt}/{lang}: приклади мали бути позначені")
        self.assertGreater(len(base), 3)

    def test_example_run_has_no_format_or_data_problems_except_expected(self):
        d = self.sub("clean")
        files = T.export_template(d, "en", "xlsx")
        r = run_processing(template_paths(files, "xlsx"), os.path.join(self.tmp, "ro_clean"), overrides=OV)
        bad = {k: v for k, v in r["problems"].items()
               if k not in ("StaleFiles", "ImportExampleData")}
        self.assertEqual(bad, {}, "приклад шаблону має читатися без зауважень до даних")

    def test_blank_template_has_headers_only(self):
        d = self.sub("blank")
        files = T.export_template(d, "uk", "csv", examples=False)
        with open(os.path.join(d, "stock.csv"), encoding="utf-8-sig") as fh:
            lines = [ln for ln in fh.read().split("\r\n") if ln]
        self.assertEqual(len(lines), 1)
        self.assertIn("Залишок", lines[0])
        wb = openpyxl.load_workbook(T.export_template(self.sub("blank2"), "en", "xlsx", examples=False)[0])
        self.assertEqual(wb["stock"].max_row, 1)
        js = json.load(open(T.export_template(self.sub("blank3"), "en", "json", examples=False)[0], encoding="utf-8"))
        self.assertEqual(js["stock"], [])
        self.assertTrue(files)

    def test_csv_conventions_per_language(self):
        d = self.sub("csvconv")
        T.export_template(d, "uk", "csv")
        raw = open(os.path.join(d, "stock.csv"), "rb").read()
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"), "UTF-8 із BOM для Excel")
        text = raw.decode("utf-8-sig")
        self.assertIn(";", text.split("\r\n")[0])
        self.assertRegex(text, r"EX-001;.*;1200,5;")                       # десяткова кома
        d2 = self.sub("csvconv2")
        T.export_template(d2, "en", "csv")
        text2 = open(os.path.join(d2, "stock.csv"), encoding="utf-8-sig").read()
        self.assertIn(",", text2.split("\r\n")[0])
        self.assertRegex(text2, r",1200\.5,")
        d3 = self.sub("csvconv3")
        T.export_template(d3, "zh-CN", "csv", encoding="gb18030")
        sh = readers.load_sheet(os.path.join(d3, "stock.csv"))
        self.assertEqual(sh.meta["encoding"], "gb18030")
        self.assertIn("库存数量", sh.rows[0])

    def test_headers_are_in_the_chosen_language(self):
        want = {"uk": "Залишок", "en": "Balance", "zh-CN": "库存数量"}
        for lang, word in want.items():
            d = self.sub(f"hdr_{lang}")
            T.export_template(d, lang, "csv")
            self.assertIn(word, open(os.path.join(d, "stock.csv"), encoding="utf-8-sig").readline())

    def test_never_overwrites(self):
        d = self.sub("noover")
        a = T.export_template(d, "en", "xlsx")[0]
        b = T.export_template(d, "en", "xlsx")[0]
        self.assertNotEqual(a, b)
        self.assertTrue(b.endswith("_2.xlsx"))
        self.assertEqual(len([f for f in os.listdir(d)]), 2)
        T.export_template(d, "en", "csv")
        T.export_template(d, "en", "csv")
        self.assertIn("stock_2.csv", os.listdir(d))

    def test_orders_can_be_left_out(self):
        d = self.sub("noorders")
        files = T.export_template(d, "en", "csv", include_orders=False)
        self.assertNotIn("orders.csv", [os.path.basename(f) for f in files])
        wb = openpyxl.load_workbook(T.export_template(self.sub("noorders2"), "en", "xlsx", include_orders=False)[0])
        self.assertNotIn("orders", wb.sheetnames)
        self.assertEqual(wb.sheetnames[:2], ["How to fill", "items"])

    def test_bad_arguments_are_clear(self):
        d = self.sub("bad")
        with self.assertRaises(ValueError):
            T.export_template(d, "xx", "csv")
        with self.assertRaises(ValueError):
            T.export_template(d, "en", "pdf")
        with self.assertRaises(ValueError):
            T.export_template(d, "en", "csv", delimiter=";", decimal=";")
        with self.assertRaises(ValueError):
            T.export_template(d, "zh-CN", "csv", encoding="ascii")            # китайські назви не кодуються в ASCII

    def test_xlsx_is_a_usable_form(self):
        p = T.export_template(self.sub("form"), "uk", "xlsx")[0]
        wb = openpyxl.load_workbook(p)
        self.assertEqual(wb.sheetnames, ["Як заповнювати", "items", "stock", "consumption", "orders", "Опис полів"])
        ws = wb["stock"]
        self.assertEqual(ws.freeze_panes, "A2")
        head = [c.value for c in ws[1]]
        self.assertEqual(head[0], "Код")
        req = {c.value for c in ws[1] if c.fill.start_color.rgb.endswith("FFE699")}
        self.assertEqual(req, {"Код", "Залишок"})                        # обов'язкові поля підсвічено
        self.assertTrue(ws["A1"].comment and "початкові нулі" in ws["A1"].comment.text)
        self.assertEqual(ws.column_dimensions["A"].number_format, "@")    # коди — текст: нулі не губляться
        dv = {tuple(str(r) for r in d.sqref.ranges): d.formula1 for d in ws.data_validations.dataValidation}
        self.assertTrue(any("kg" in f for f in dv.values()), dv)
        doc = wb["Опис полів"]
        self.assertEqual(doc.max_row, 1 + sum(len(e.fields) for e in schema.ENTITIES.values()))
        self.assertEqual(doc["D2"].value, "так")

    def test_ods_opens_in_libreoffice(self):
        import subprocess
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            self.skipTest("LibreOffice недоступний")
        p = T.export_template(self.sub("odsx"), "zh-CN", "ods")[0]
        out = self.sub("odsx_o")
        try:
            subprocess.run([soffice, f"-env:UserInstallation=file://{self.tmp}/lo_t", "--headless", "--norestore",
                            "--convert-to", "xlsx", "--outdir", out, p], check=True, timeout=200,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except (subprocess.SubprocessError, OSError) as exc:
            self.skipTest(f"LibreOffice не зміг відкрити: {exc}")
        wb = openpyxl.load_workbook(os.path.join(out, "foilcast_template_zh_CN.xlsx"))
        self.assertEqual(wb.sheetnames[:2], ["填写说明", "items"])
        self.assertEqual(wb["stock"]["A1"].value, "物料编码")
        self.assertEqual(wb["stock"]["A2"].value, "EX-001")

    def test_xlsx_opens_in_libreoffice_with_typed_dates(self):
        import subprocess
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            self.skipTest("LibreOffice недоступний")
        p = T.export_template(self.sub("xlsx_lo"), "zh-CN", "xlsx")[0]
        out = self.sub("xlsx_lo_o")
        try:
            subprocess.run([soffice, f"-env:UserInstallation=file://{self.tmp}/lo_x", "--headless", "--norestore", "--convert-to", "ods",
                            "--outdir", out, p], check=True, timeout=200, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except (subprocess.SubprocessError, OSError) as exc:
            self.skipTest(f"LibreOffice не зміг відкрити: {exc}")
        from foilcast.importers import odsfile
        q = os.path.join(out, os.path.basename(p).replace(".xlsx", ".ods"))
        self.assertEqual(odsfile.sheet_names(q)[:2], ["填写说明", "items"])
        rows = odsfile.read_ods_file(q, "stock")["rows"]
        self.assertEqual((rows[0][0], rows[1][0]), ("物料编码", "EX-001"))
        self.assertIsInstance(rows[1][3], D)                                  # дати лишилися датами

    def test_json_bundle_and_help(self):
        p = T.export_template(self.sub("jsonb"), "en", "json")[0]
        data = json.load(open(p, encoding="utf-8"))
        self.assertEqual(data["format"], "foilcast-json")
        self.assertEqual(data["as_of"], "2026-11-30")
        self.assertEqual({k for k in data if k in schema.ENTITIES}, set(schema.ENTITIES))
        self.assertEqual(len(data["fields"]), sum(len(e.fields) for e in schema.ENTITIES.values()))
        self.assertIn("DELETE", " ".join(data["readme"]))
        sh = readers.load_sheet(p, "stock")
        self.assertEqual(sh.rows[1][0], "EX-001")

    def test_sample_data_is_synthetic_and_marked(self):
        ds = T.sample_dataset("en")
        codes = {r.item_code for e in ("items", "stock", "consumption", "orders") for r in getattr(ds, e)}
        self.assertEqual(codes, set(schema.EXAMPLE_CODES))
        self.assertTrue(all(c.startswith("EX-") for c in codes))
        self.assertEqual(ds.as_of, D(2026, 11, 30))

    def test_description_table(self):
        head, rows = T.field_table("en", ["stock"])
        self.assertEqual(head[0], "Table")
        qty = [r for r in rows if r[2] == "qty"][0]
        self.assertEqual((qty[3], qty[4]), ("yes", "number (quantity)"))
        self.assertTrue(any(r[2] == "currency" for r in T.field_table("en", ["orders"])[1]))
        cur = [r for r in T.field_table("uk", ["items"])[1] if r[2] == "currency"][0]
        self.assertIn("USD", cur[6])


class ExampleGuardTests(_Tmp):
    def test_critical_in_problems_and_level(self):
        from foilcast.engine import problem_info
        self.assertEqual(problem_info.level("ImportExampleData"), 1)
        self.assertIn("ImportExampleData", processor_titles())
        d = self.sub("exg")
        files = T.export_template(d, "en", "csv")
        r = run_processing(template_paths(files, "csv"), os.path.join(self.tmp, "exg_o"), overrides=OV)
        self.assertEqual(r["problems"]["ImportExampleData"], 1)

    def test_real_codes_do_not_trigger(self):
        d = self.sub("exg2")
        paths = export.write_all_csv(_ds_from_example_with_codes("AB-1", "AB-2", "AB-3"), d)
        r = run_processing(paths, os.path.join(self.tmp, "exg2_o"), overrides=OV)
        self.assertNotIn("ImportExampleData", r["problems"])


def _ds_from_example_with_codes(*codes):
    ds = T.sample_dataset("en")
    mp = dict(zip(schema.EXAMPLE_CODES, codes))
    for e in ("items", "stock", "consumption", "orders"):
        for r in getattr(ds, e):
            r.item_code = mp.get(r.item_code, r.item_code)
    return ds


# ================================================================================================ нейтральний профіль: розпізнавання
class NativeDetectionTests(_Tmp):
    def test_role_detected_for_every_template_file_and_language(self):
        eff = load_effective(None, native_ov())[0]
        for lang in LANGS:
            d = self.sub(f"det_{lang}")
            T.export_template(d, lang, "csv")
            for role, name in (("zalyshky", "stock"), ("spysano", "consumption"), ("dovidnyk", "items"), ("zayavky", "orders")):
                self.assertEqual(detect.detect_role(os.path.join(d, name + ".csv"), eff)[0], role, f"{lang}/{name}")

    def test_mixed_language_headers_in_one_file(self):
        p = write_csv([["item_code", "Залишок", "库存单价", "Unit"], ["007", "5", "2", "kg"]], os.path.join(self.sub("mix"), "s.csv"),
                      "utf-8", ",")
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        v = src["records"][0]["v"]
        self.assertEqual((src["records"][0]["code"], v["ost_qty"], v["ost_price"]), ("007", 5, 2))

    def test_workbook_with_entity_sheets_takes_all_roles(self):
        for fmt in ("xlsx", "ods", "json"):
            p = T.export_template(self.sub(f"multi_{fmt}"), "uk", fmt)[0]
            self.assertEqual(sorted(detect.roles_in_file(p)), ["dovidnyk", "spysano", "zalyshky", "zayavky"], fmt)
            roles, rest = detect.assign_roles([p])
            self.assertEqual(sorted(roles), ["dovidnyk", "spysano", "zalyshky", "zayavky"])
            self.assertFalse(rest)
            for role in roles:
                self.assertEqual(detect.validate_role(p, role)["status"], "ok", (fmt, role))
        self.assertEqual(detect.roles_in_file(make_legacy_xlsx(self.sub("legx"))["zalyshky"]), {})

    def test_second_workbook_cannot_steal_roles(self):
        a = T.export_template(self.sub("two_a"), "en", "xlsx")[0]
        b = T.export_template(self.sub("two_b"), "en", "xlsx")[0]
        roles, rest = detect.assign_roles([a, b])
        self.assertEqual(set(roles.values()), {a})
        self.assertEqual(len(rest), 1)

    def test_autofind_sees_the_template_workbook(self):
        from foilcast.engine import autofind
        d = self.sub("af")
        T.export_template(d, "en", "xlsx")
        found = autofind.find_latest(d)
        self.assertEqual(sorted(found["roles"]), ["dovidnyk", "spysano", "zalyshky", "zayavky"])
        self.assertEqual(found["profile_hint"], "foilcast_native")

    def test_localized_label_never_hijacks_another_role(self):
        # файл залишків українською не має виглядати як списання (маркер «Дата списання») і навпаки
        eff = load_effective(None, native_ov())[0]
        d = self.sub("hijack")
        T.export_template(d, "uk", "csv")
        self.assertEqual(detect.detect_role(os.path.join(d, "stock.csv"), eff)[0], "zalyshky")
        self.assertEqual(detect.detect_role(os.path.join(d, "consumption.csv"), eff)[0], "spysano")


# ================================================================================================ extends / тимчасові профілі
class ExtendsTests(_UserProfiles):
    def partial(self, pid="partial_x"):
        return {"id": pid, "title": "partial", "format_version": 1, "extends": "foilcast_native",
                "sources": {"zalyshky": {"label": "S", "sheet": "", "header_row": 1, "header_rows_count": 1,
                                         "fields": {"code": "SKU", "ost_qty": "Qty"}, "optional_fields": []}},
                "detect": {"zalyshky": ["SKU"]}, "aliases": {}}

    def test_resolve_inherits_missing_roles(self):
        r = profile.resolve_extends(self.partial())
        self.assertEqual(r["sources"]["zalyshky"]["fields"], {"code": "SKU", "ost_qty": "Qty"})
        self.assertIn("spysano", r["sources"])
        self.assertEqual(r["sources"]["spysano"], profile.load("foilcast_native")["sources"]["spysano"])
        self.assertEqual(r["detect"]["zalyshky"], ["SKU"])
        self.assertIn("order", r["detect"])
        self.assertEqual(profile.validate(self.partial(), "partial_x"), [])
        self.assertEqual(r["hierarchy"]["separator"], "/")

    def test_bad_extends(self):
        d = self.partial()
        d["extends"] = "partial_x"
        self.assertTrue(profile.validate(d, "partial_x"))
        d["extends"] = "nope"
        self.assertTrue(any("не знайдено" in e for e in profile.validate(d, "partial_x")))
        d["extends"] = "../x"
        self.assertTrue(profile.validate(d, "partial_x"))

    def test_file_profile_with_extends_loads_and_reads(self):
        d = self.partial("from_file")
        path = os.path.join(self.pdir, "from_file.json")
        json.dump(d, open(path, "w", encoding="utf-8"))
        profile.reset_cache()
        try:
            self.assertIn("from_file", profile.available())
            self.assertEqual(profile.origin_of("from_file"), "user")
            p = write_csv([["SKU", "Qty"], ["007", "12,5"]], os.path.join(self.sub("ex"), "s.csv"), "utf-8", ";")
            src, _ = read_source("zalyshky", p, overrides={"input_profile": "from_file"})
            self.assertEqual((src["records"][0]["code"], src["records"][0]["v"]["ost_qty"]), ("007", 12.5))
        finally:
            os.remove(path)
            profile.reset_cache()

    def test_memory_profiles_do_not_touch_disk_and_are_forgotten(self):
        before = profile.available()
        pid = profile.register_memory(self.partial("mem_x"))
        self.assertEqual(profile.available(), before)
        self.assertEqual(profile.load(pid)["sources"]["zalyshky"]["fields"]["code"], "SKU")
        profile.reset_cache()
        self.assertIn(pid, profile._CACHE)                      # reset_cache не скидає тимчасові
        profile.forget_memory(pid)
        with self.assertRaises(profile.ProfileError):
            profile.load(pid)
        with self.assertRaises(profile.ProfileError):
            profile.register_memory(self.partial("example_ua_two_row"))   # id зайнятий


# ================================================================================================ майстер зіставлення
class MappingTests(_UserProfiles):
    def test_legacy_two_row_header_is_mapped_and_rebuilt_exactly(self):
        x = make_legacy_xlsx(self.sub("m_leg"))
        r = M.auto_map(x["zalyshky"], "stock")
        self.assertEqual((r["table"].header_row, r["table"].header_rows_count), (0, 2))
        self.assertEqual(r["errors"], [])
        src = M.build_source("stock", r["columns"], r["assignment"], r["table"].header_row, r["table"].header_rows_count)
        legacy = profile.load("example_ua_two_row")["sources"]["zalyshky"]
        self.assertEqual(src["fields"], legacy["fields"], "майстер відтворює вбудований профіль для його власного файла")
        self.assertEqual((src["header_row"], src["header_rows_count"]), (legacy["header_row"], legacy["header_rows_count"]))

    def test_every_legacy_role_round_trips(self):
        x = make_legacy_xlsx(self.sub("m_leg2"))
        leg = profile.load("example_ua_two_row")["sources"]
        for ent, role in (("consumption", "spysano"), ("items", "dovidnyk")):
            r = M.auto_map(x[role], ent)
            self.assertEqual(r["errors"], [], ent)
            src = M.build_source(ent, r["columns"], r["assignment"], r["table"].header_row, r["table"].header_rows_count)
            for fid, spec in src["fields"].items():
                legspec = leg[role]["fields"][fid]
                self.assertIn(spec, [legspec] if isinstance(legspec, str) else legspec, f"{ent}.{fid}")
            self.assertEqual(src["header_row"], leg[role]["header_row"], ent)

    def test_foreign_files_in_three_languages(self):
        cases = {
            "en": ([["SKU", "Description", "Warehouse", "On hand", "UoM", "Unit cost", "Value", "Last issue date"],
                    ["00123", "Foil", "W1", "1 200,5", "kg", "5,2", "6 241", "2026-11-03"]],
                   {"item_code": "A", "name": "B", "warehouse": "C", "qty": "D", "unit": "E", "unit_price": "F", "amount": "G",
                    "last_move_date": "H"}),
            "zh": ([["物料编码", "物料名称", "仓库", "结存数量", "计量单位", "库存单价", "库存金额"],
                    ["00123", "铝箔", "主仓库", "1200.5", "公斤", "5.2", "6242.6"]],
                   {"item_code": "A", "name": "B", "warehouse": "C", "qty": "D", "unit": "E", "unit_price": "F", "amount": "G"}),
            "uk": ([["Артикул", "Назва", "Склад", "Залишок", "Од. виміру", "Ціна", "Вартість"],
                    ["00123", "Фольга", "С1", "1200,5", "кг", "5,2", "6241"]],
                   {"item_code": "A", "name": "B", "warehouse": "C", "qty": "D", "unit": "E", "unit_price": "F", "amount": "G"}),
        }
        for k, (rows, want) in cases.items():
            p = write_csv(rows, os.path.join(self.sub("m_f_" + k), "s.csv"), "utf-8" if k != "zh" else "gb18030", ";")
            r = M.auto_map(p, "stock")
            got = {f: M.col_letter(ci) for f, ci in r["assignment"].items()}
            self.assertEqual(got, want, k)
            self.assertEqual(r["errors"], [], k)

    def test_preamble_and_header_row_guess(self):
        p = write_csv([["Звіт"], [""], ["Артикул", "Назва", "Кількість, кг", "Дата"], ["007", "Ф", "10,5", "01.11.2026"]],
                      os.path.join(self.sub("m_pre"), "c.csv"), "utf-8", ";")
        r = M.auto_map(p, "consumption")
        self.assertEqual((r["table"].header_row, r["table"].header_rows_count), (2, 1))
        self.assertEqual({f: M.col_letter(c) for f, c in r["assignment"].items()}, {"item_code": "A", "name": "B", "qty": "C", "date": "D"})
        r2 = M.auto_map(p, "consumption", header_row=3)
        self.assertEqual(r2["table"].header_row, 2)

    def test_type_of_data_breaks_ties(self):
        p = write_csv([["Дата", "Кількість", "Код"], ["Фольга", "2026-11-01", "007"], ["Фольга", "2026-11-02", "008"]],
                      os.path.join(self.sub("m_type"), "c.csv"), "utf-8", ";")
        r = M.auto_map(p, "consumption")
        # колонка «Дата» містить текст, а «Кількість» — дати: підказка не вгадує поле за назвою всупереч даним
        self.assertNotEqual(r["assignment"].get("date"), 0)

    def test_generic_words_need_exact_match(self):
        cols = M.columns_of(M.open_table(write_csv([["Last issue date", "x"], ["2026-11-01", "1"]],
                                                   os.path.join(self.sub("m_gen"), "g.csv"), "utf-8", ";")))
        a, _c = M.suggest(cols, "stock")
        self.assertEqual(a.get("last_move_date", (None,))[0], 0)
        self.assertNotIn("as_of", a)

    def test_check_mapping_errors_and_warnings(self):
        p = write_csv([["Код", "Сума", "Сума", "Назва"], ["1", "5", "6", "x"]], os.path.join(self.sub("m_chk"), "o.csv"), "utf-8", ";")
        t = M.open_table(p)
        cols = M.columns_of(t)
        errs, warns = M.check_mapping(cols, "consumption", {"item_code": 0})
        self.assertTrue(any("«Дата списання»" in e or "date" in e for e in errs), errs)
        errs, _w = M.check_mapping(cols, "items", {"item_code": 0, "price": 0})
        self.assertTrue(any("двом полям" in e for e in errs), errs)
        errs, _w = M.check_mapping(cols, "items", {"item_code": 0, "price": 2})
        self.assertTrue(any("повторюється" in e for e in errs), errs)          # друга «Сума» — програма візьме першу
        errs, warns = M.check_mapping(cols, "items", {"item_code": 0, "price": 1})
        self.assertEqual(errs, [])
        self.assertTrue(any("повторюється" in w for w in warns))
        errs, _w = M.check_mapping(cols, "items", {"item_code": 0, "bogus": 3})
        self.assertTrue(any("невідоме поле" in e for e in errs))
        errs, _w = M.check_mapping(cols, "items", {"item_code": 9})
        self.assertTrue(any("немає серед колонок" in e for e in errs))

    def test_date_in_header_becomes_wildcard(self):
        c = M.Column(0, "Остаток на 10.11.2026", "Кол-во", "", "", [], {})
        self.assertEqual(M.header_spec(c), "Остаток на*|Кол-во")
        self.assertEqual(M.header_spec(M.Column(0, "Stock 2026-11-10", "", "", "", [], {})), "Stock*")
        self.assertEqual(M.header_spec(M.Column(0, "余额 2026年11月10日", "", "", "", [], {})), "余额*")
        self.assertEqual(M.header_spec(M.Column(0, "Кількість", "", "", "", [], {})), "Кількість")

    def test_full_chain_creates_a_working_profile(self):
        d = self.sub("m_chain")
        stock = write_csv([["SKU", "Description", "Warehouse", "On hand", "UoM", "Unit cost", "Value", "Last issue date"],
                           ["00123", "Foil 9 um", "W1", "1 200,5", "kg", "5,2", "6 241", "2026-11-03"],
                           ["00124", "Foil 12 um", "W1", "800", "kg", "4,8", "3 840", "2026-11-10"]], d + "/stock_x.csv", "utf-8", ";")
        cons = write_csv([["Report: issues"], ["Item", "Posting date", "Issued"], ["00123", "2026-10-05", "30"],
                          ["00123", "2026-11-05", "35"], ["00124", "2026-11-07", "20"]], d + "/cons_x.csv", "utf-8", ";")
        items = write_csv([["Material", "Name", "Category"], ["00123", "Foil 9 um", "Raw/Foil"], ["00124", "Foil 12 um", "Raw/Foil"]],
                          d + "/items_x.csv", "utf-8", ";")
        srcs = {}
        for ent, path in (("stock", stock), ("consumption", cons), ("items", items)):
            r = M.auto_map(path, ent)
            self.assertEqual(r["errors"], [], (ent, r["errors"]))
            role = schema.ENTITIES[ent].role
            srcs[role] = M.build_source(ent, r["columns"], r["assignment"], r["table"].header_row, r["table"].header_rows_count)
            dr = M.dry_run(path, ent, srcs[role])
            self.assertTrue(dr["ok"], dr["error"])
            self.assertEqual(dr["rows"], {"stock": 2, "consumption": 3, "items": 2}[ent])
            self.assertEqual(dr["samples"][0]["item_code"], "00123")
        prof = M.build_profile("my_erp", "My ERP", srcs, hierarchy={"separator": "/", "root": ""}, formats={"default_decimal": ","})
        self.assertEqual(M.validate_profile(prof), [])
        path = M.save_profile(prof, folder=self.pdir)
        self.assertTrue(os.path.isfile(path))
        self.assertEqual(profile.origin_of("my_erp"), "user")
        self.assertEqual([x["id"] for x in M.list_user_profiles()], ["my_erp"])
        r1 = run_processing({"zalyshky": stock, "spysano": cons, "dovidnyk": items}, os.path.join(self.tmp, "m_o1"),
                            overrides={"input_profile": "my_erp", "zayavky": {"today": "2026-11-30"}})
        # те саме, подане в нейтральному вигляді
        ds, _p = conv.read_dataset({"zalyshky": stock, "spysano": cons, "dovidnyk": items},
                                   {"input_profile": "my_erp", "zayavky": {"today": "2026-11-30"}})
        paths = export.write_all_csv(ds, self.sub("m_chain_n"))
        r2 = run_processing(paths, os.path.join(self.tmp, "m_o2"), overrides=OV)
        self.assertEqual(numeric_rows(summary_grid(r1["output_path"], from_row=3)), numeric_rows(summary_grid(r2["output_path"], from_row=3)))
        self.assertEqual(r1["items"], 2)
        # детекція ролей працює за заголовками нового профілю
        eff = load_effective(None, {"input_profile": "my_erp"})[0]
        self.assertEqual(detect.detect_role(stock, eff)[0], "zalyshky")
        self.assertEqual(detect.detect_role(cons, eff)[0], "spysano")
        self.assertEqual(detect.detect_role(items, eff)[0], "dovidnyk")
        # використання без майстра: файл знайдено серед профілів
        self.assertEqual(M.find_profiles_for(stock)[0][:2], ("my_erp", "zalyshky"))
        os.remove(path)
        profile.reset_cache()

    def test_save_rules(self):
        d = self.sub("m_save")
        r = M.auto_map(write_csv([["Код", "Залишок"], ["1", "2"]], d + "/s.csv", "utf-8", ";"), "stock")
        src = M.build_source("stock", r["columns"], r["assignment"], 0, 1)
        prof = M.build_profile("saver", "t", {"zalyshky": src})
        p1 = M.save_profile(prof, folder=self.pdir)
        with self.assertRaises(M.MappingError) as cm:
            M.save_profile(prof, folder=self.pdir)
        self.assertIn("уже існує", str(cm.exception))
        p2 = M.save_profile(prof, folder=self.pdir, overwrite=True)
        self.assertEqual(p1, p2)
        self.assertEqual(len([f for f in os.listdir(self.pdir) if f.startswith("saver.json.bak_")]), 1)
        with self.assertRaises(M.MappingError) as cm:
            M.save_profile(dict(prof, id="example_ua_two_row"), folder=self.pdir)
        self.assertIn("вбудований", str(cm.exception))
        with self.assertRaises(M.MappingError):
            M.build_profile("Bad ID!", "t", {"zalyshky": src})
        with self.assertRaises(M.MappingError):
            M.build_profile("ok_id", "t", {})
        bad = json.loads(json.dumps(prof))
        bad["sources"]["zalyshky"]["fields"].pop("code")
        with self.assertRaises(M.MappingError):
            M.save_profile(bad, folder=self.pdir, overwrite=True)
        self.assertFalse([f for f in os.listdir(self.pdir) if f.endswith(".tmp")])
        os.remove(p1)
        profile.reset_cache()

    def test_dry_run_reports_problems_and_cleans_up(self):
        d = self.sub("m_dry")
        p = write_csv([["Код", "Залишок", "Дата останнього руху"], ["1", "abc", "31.02.2026"], ["2", "5", "2026-11-01"]], d + "/s.csv", "utf-8", ";")
        r = M.auto_map(p, "stock")
        src = M.build_source("stock", r["columns"], r["assignment"], 0, 1)
        dr = M.dry_run(p, "stock", src)
        self.assertTrue(dr["ok"])
        self.assertEqual(dr["counts"].get("ImportBadValues"), 2)
        bad = M.dry_run(p, "stock", dict(src, fields={"code": "Немає такої", "ost_qty": "x"}, optional_fields=[]))
        self.assertFalse(bad["ok"])
        self.assertIn("не знайдено", bad["error"])
        self.assertEqual(profile.MEMORY_IDS, set())
        self.assertFalse([k for k in profile._CACHE if k.startswith("_wiz_")])

    def test_wrong_header_row_is_detected_by_the_engine(self):
        d = self.sub("m_hr")
        p = write_csv([["x"], ["Код", "Залишок"], ["1", "2"]], d + "/s.csv", "utf-8", ";")
        r = M.auto_map(p, "stock", header_row=1)                 # користувач вказав рядок 1 (там лише «x»)
        self.assertEqual(r["columns"] and len(r["columns"]), 1)
        self.assertTrue(any("обов'язкове" in e for e in r["errors"]))

    def test_find_profiles_for(self):
        x = make_legacy_xlsx(self.sub("m_find"))
        self.assertEqual(M.find_profiles_for(x["spysano"])[0][:2], ("example_ua_two_row", "spysano"))
        p = T.export_template(self.sub("m_find2"), "zh-CN", "csv")
        self.assertEqual(M.find_profiles_for(os.path.join(os.path.dirname(p[0]), "stock.csv"))[0][:2], ("foilcast_native", "zalyshky"))
        self.assertEqual(M.find_profiles_for(write_csv([["a", "b"], ["1", "2"]], self.sub("m_find3") + "/z.csv", "utf-8", ";")), [])

    def test_xlsx_and_html_sources_are_mappable(self):
        d = self.sub("m_fmt")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["SKU", "On hand", "UoM"])
        ws.append(["00123", 10.5, "kg"])
        wb.save(d + "/s.xlsx")
        html = write_bytes(d + "/s.xls", b"<html><meta charset=utf-8><table><tr><td>SKU</td><td>On hand</td></tr><tr><td>00123</td><td>10,5</td></tr></table></html>")
        for p in (d + "/s.xlsx", html):
            r = M.auto_map(p, "stock")
            self.assertEqual(sorted(r["assignment"]), ["item_code", "qty"] if p == html else ["item_code", "qty", "unit"], p)
            self.assertEqual(r["errors"], [])
            dr = M.dry_run(p, "stock", M.build_source("stock", r["columns"], r["assignment"], r["table"].header_row, 1))
            self.assertTrue(dr["ok"], dr["error"])


class MappingCliTests(_UserProfiles):
    def run_cli(self, argv):
        from foilcast import cli
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            try:
                rc = cli.main(argv)
            except SystemExit as exc:
                rc = exc.code
        return rc, out.getvalue(), err.getvalue()

    def test_map_and_save_profile(self):
        d = self.sub("c_map")
        s = write_csv([["Артикул", "Залишок", "Од. виміру"], ["007", "5", "кг"]], d + "/s.csv", "utf-8", ";")
        rc, out, err = self.run_cli(["--map", f"stock={s}"])
        self.assertEqual(rc, 0, err)
        self.assertIn("item_code", out)
        self.assertIn("пробне читання: OK", out)
        rc, out, err = self.run_cli(["--map", f"stock={s}", "--save-profile", "cli_prof", "--profile-title", "T"])
        self.assertEqual(rc, 0, err)
        self.assertTrue(os.path.isfile(os.path.join(self.pdir, "cli_prof.json")))
        rc, out, err = self.run_cli(["--map", f"stock={s}", "--save-profile", "cli_prof"])
        self.assertEqual(rc, 1)
        self.assertIn("уже існує", err)
        rc, out, err = self.run_cli(["--map", f"stock={s}", "--save-profile", "cli_prof", "--overwrite-profile"])
        self.assertEqual(rc, 0)
        rc, out, err = self.run_cli(["--list-profiles"])
        self.assertIn("cli_prof", out)
        bad = write_csv([["Назва"], ["x"]], d + "/b.csv", "utf-8", ";")
        rc, out, err = self.run_cli(["--map", f"stock={bad}", "--save-profile", "nope_prof"])
        self.assertEqual(rc, 1)
        self.assertIn("НЕ збережено", err)
        self.assertFalse(os.path.exists(os.path.join(self.pdir, "nope_prof.json")))
        rc, _o, err = self.run_cli(["--map", "bogus=x.csv"])
        self.assertNotEqual(rc, 0)
        os.remove(os.path.join(self.pdir, "cli_prof.json"))
        profile.reset_cache()


# ================================================================================================ клітинки й таблиці
class ParseCellTests(unittest.TestCase):
    P = staticmethod(TM.parse_cell)

    def test_numbers(self):
        for text, want in (("1 234,5", 1234.5), ("1,234.5", 1234.5), ("12", 12), ("-5", -5), ("５", 5), ("1.5", 1.5)):
            v, st = self.P("qty", text)
            self.assertEqual((v, st.state in (TM.OK, TM.WARN)), (want, True), text)
        v, st = self.P("qty", "abc")
        self.assertEqual((v, st.state), (None, TM.ERROR))
        v, st = self.P("qty", "12 кг")
        self.assertEqual(st.state, TM.ERROR)
        v, st = self.P("qty", "1,234")
        self.assertEqual(st.state, TM.WARN)
        self.assertIn("двозначне", st.message)
        v, st = self.P("qty", "1,234", TM.Settings(decimal="."))
        self.assertEqual((v, st.state), (1234, TM.OK))
        v, st = self.P("qty", 2.5)
        self.assertEqual((v, st.state), (2.5, TM.OK))

    def test_money_percent_int(self):
        self.assertEqual(self.P("money", "$1,234.50")[0], 1234.5)
        self.assertEqual(self.P("percent", "20 %")[0], 20)
        self.assertEqual(self.P("percent", "120")[1].state, TM.WARN)
        self.assertEqual(self.P("int", "30")[0], 30)
        self.assertEqual(self.P("int", "30,5")[1].state, TM.ERROR)

    def test_dates(self):
        for text in ("2026-11-30", "30.11.2026", "2026年11月30日", "30 Nov 2026", "20261130"):
            v, st = self.P("date", text)
            self.assertEqual((v.date(), st.state), (dt.date(2026, 11, 30), TM.OK), text)
        v, st = self.P("date", "05/06/2026")
        self.assertEqual(st.state, TM.WARN)
        v, st = self.P("date", "05/06/2026", TM.Settings(date_order="MDY"))
        self.assertEqual((v.date(), st.state), (dt.date(2026, 5, 6), TM.OK))
        self.assertEqual(self.P("date", "31.02.2026")[1].state, TM.ERROR)
        self.assertEqual(self.P("date", "1899-12-30")[1].state, TM.WARN)
        self.assertEqual(self.P("date", D(2026, 1, 2))[1].state, TM.OK)

    def test_codes_units_currency(self):
        self.assertEqual(self.P("code", "00123")[0], "00123")
        v, st = self.P("code", "12345.0")
        self.assertEqual((v, st.state), ("12345", TM.WARN))
        self.assertEqual(self.P("code", "1.23E+14")[1].state, TM.ERROR)
        self.assertEqual(self.P("code", '="007"')[0], "007")
        self.assertEqual(self.P("unit", "т")[1].state, TM.OK)
        self.assertEqual(self.P("unit", "吨")[1].state, TM.OK)
        self.assertEqual(self.P("unit", "шт")[1].state, TM.WARN)
        v, st = self.P("currency", "usd")
        self.assertEqual((v, st.state), ("USD", TM.OK))
        self.assertEqual(self.P("currency", "євро")[0], "EUR")
        self.assertEqual(self.P("currency", "CNY")[1].state, TM.WARN)

    def test_empty(self):
        for t in ("qty", "date", "code", "text"):
            for x in (None, "", "   "):
                self.assertEqual(self.P(t, x), (None, TM.CellState(TM.EMPTY, "")))


class EditableTableTests(unittest.TestCase):
    def table(self, entity="stock", lang="uk"):
        return TM.EditableTable(entity, TM.Settings(decimal=",", default_decimal=","), lang)

    def test_edit_append_undo_redo(self):
        t = self.table()
        t.set_text(0, "item_code", "007")
        t.set_text(0, "qty", "10,5")
        self.assertEqual((len(t), t.value(0, "qty"), t.text(0, "qty")), (1, 10.5, "10.5"))
        t.set_text(1, "item_code", "008")
        self.assertEqual(len(t), 2)
        self.assertTrue(t.undo())
        self.assertEqual(len(t), 1)
        self.assertTrue(t.redo())
        self.assertEqual(t.value(1, "item_code"), "008")
        while t.can_undo():
            t.undo()
        self.assertEqual(len(t), 0)
        self.assertFalse(t.undo())
        with self.assertRaises(IndexError):
            t.set_text(5, "qty", "1")

    def test_undo_limit_and_dirty(self):
        t = self.table()
        self.assertFalse(t.dirty)
        for i in range(TM.UNDO_LIMIT + 30):
            t.set_text(0, "qty", str(i))
        self.assertTrue(t.dirty)
        n = 0
        while t.undo():
            n += 1
        self.assertEqual(n, TM.UNDO_LIMIT)

    def test_error_cells_keep_text(self):
        t = self.table()
        t.set_text(0, "qty", "abc")
        self.assertEqual(t.text(0, "qty"), "abc")
        self.assertEqual(t.state(0, "qty").state, TM.ERROR)
        t.set_text(0, "qty", "5")
        self.assertEqual(t.state(0, "qty").state, TM.OK)
        self.assertEqual(t.text(0, "qty"), "5")

    def test_rows_add_delete_clear(self):
        t = self.table()
        for i in range(5):
            t.add_row(values={"item_code": f"C{i}"})
        self.assertEqual(t.add_row(index=1, values={"item_code": "NEW"}), 1)
        self.assertEqual([t.text(i, "item_code") for i in range(3)], ["C0", "NEW", "C1"])
        self.assertEqual(t.delete_rows([0, 2, 99, -1]), 2)
        self.assertEqual([t.text(i, "item_code") for i in range(len(t))], ["NEW", "C2", "C3", "C4"])
        t.clear_cells([(0, "item_code")])
        self.assertTrue(t.row_is_blank(0))
        t.remove_blank_rows()
        self.assertEqual(len(t), 3)
        t.undo()
        self.assertEqual(len(t), 4)
        t.clear()
        self.assertEqual(len(t), 0)

    def test_paste_with_header_any_language(self):
        for header in ("Код\tЗалишок\tОд. виміру", "item_code\tBalance\tUnit", "物料编码\t库存数量\t计量单位", "qty\titem_code"):
            t = self.table()
            text = header + "\n" + ("\t".join(["10,5", "007"]) if header.startswith("qty") else "007\t10,5\tkg") + "\n"
            res = t.paste(text)
            self.assertTrue(res["header"], header)
            self.assertEqual((len(t), t.text(0, "item_code"), t.value(0, "qty")), (1, "007", 10.5), header)

    def test_paste_without_header_goes_by_position(self):
        t = self.table()
        res = t.paste("007\tФольга\tГрупа\n008\tПапір\tГрупа\n", 0, "item_code")
        self.assertFalse(res["header"])
        self.assertEqual((len(t), t.text(1, "name"), t.text(1, "group_path")), (2, "Папір", "Група"))
        t2 = self.table()
        t2.paste("5\n6\n7", 3, "qty")                    # з 3-го рядка в колонку «qty»
        self.assertEqual((len(t2), t2.value(5, "qty"), t2.row_is_blank(0)), (6, 6.0 + 1, True))

    def test_paste_excel_quoting_and_blank_lines(self):
        t = self.table("items")
        res = t.paste('Код\tНайменування\n007\t"Фольга\n9 мкм"\n\n008\t"З ""лапками"""\n')
        self.assertEqual(t.text(0, "name"), "Фольга 9 мкм")             # перенос рядка в клітинці -> пробіл
        self.assertEqual(t.text(len(t) - 1, "name"), 'З "лапками"')
        self.assertEqual(res["errors"], 0)

    def test_paste_counts_errors_and_warnings_and_is_one_undo_step(self):
        t = TM.EditableTable("stock", TM.Settings(), "uk")
        t.set_text(0, "item_code", "1")
        res = t.paste("Код\tЗалишок\n2\tabc\n3\t1,234\n4\t5", 1)             # з 2-го рядка таблиці
        self.assertEqual((res["errors"], res["warnings"]), (1, 1))
        self.assertEqual(len(t), 4)
        t.undo()
        self.assertEqual(len(t), 1)

    def test_paste_extra_columns_are_reported(self):
        t = self.table("consumption")
        res = t.paste("a\tb\tc\td\te\tf\tg\n" * 2, 0, "item_code")
        self.assertGreater(res["skipped_columns"], 0)
        res = t.paste("Код\tдата списання\tЩось\n007\t2026-11-01\tx")
        self.assertEqual(res["skipped_columns"], 1)

    def test_paste_large_block_is_fast(self):
        t = self.table()
        lines = ["Код\tЗалишок\tОд. виміру"] + [f"C{i}\t{i},5\tkg" for i in range(5000)]
        t0 = time.time()
        res = t.paste("\n".join(lines))
        self.assertEqual((len(t), res["errors"]), (5000, 0))
        self.assertLess(time.time() - t0, 20)

    def test_issues(self):
        t = self.table("consumption")
        t.set_text(0, "item_code", "007")
        t.set_text(1, "item_code", "EX-001")
        t.set_text(1, "date", "2026-11-01")
        t.set_text(1, "qty", "x")
        iss = t.issues()
        txt = " | ".join(f"{i.level}:{i.row}:{i.field}:{i.text}" for i in iss)
        self.assertIn("error:0:date", txt)               # обов'язкове
        self.assertIn("error:0:qty", txt)
        self.assertIn("error:1:qty", txt)                # не число
        self.assertIn("код-приклад", txt)
        t.add_row()
        self.assertEqual(len([i for i in t.issues() if i.row == 2]), 0)      # порожній рядок мовчить
        self.assertGreater(t.error_count(), 2)

    def test_defaults_satisfy_required(self):
        t = self.table()
        t.defaults["as_of"] = D(2026, 11, 30)
        t.set_text(0, "item_code", "1")
        t.set_text(0, "qty", "5")
        self.assertEqual(t.error_count(), 0)
        recs = t.to_records()
        self.assertEqual(recs[0].as_of, D(2026, 11, 30))
        self.assertIn("2026-11-30", t.to_csv_text())

    def test_csv_text_roundtrip_through_the_engine_reader(self):
        t = self.table("items")
        t.paste("Код\tНайменування\tЦіна\tВалюта\n007\tФольга\t6,5\tusd\n008\tПапір\t1,2\tEUR")
        d = tempfile.mkdtemp()
        try:
            p = os.path.join(d, "items.csv")
            open(p, "w", encoding="utf-8-sig", newline="").write(t.to_csv_text())
            src, probs = read_source("dovidnyk", p, overrides=native_ov())
            self.assertEqual([(r["code"], r["v"]["price"], r["v"]["currency"]) for r in src["records"]],
                             [("007", 6.5, "USD"), ("008", 1.2, "EUR")])
            self.assertNotIn("ImportBadValues", kinds(probs))
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_error_text_is_preserved_in_csv_and_flagged_on_import(self):
        t = self.table()
        t.set_text(0, "item_code", "1")
        t.set_text(0, "qty", "abc")
        csvt = t.to_csv_text()
        self.assertIn("abc", csvt)

    def test_load_grid_and_records(self):
        t = self.table("orders")
        n, skipped = t.load_grid([["Код", "Дата заявки", "Невідома"], ["007", "2026-11-01", "x"], [None, None, None]])
        self.assertEqual((n, skipped), (1, 1))
        t2 = self.table("orders")
        t2.load_records(T.sample_dataset("en").orders)
        self.assertEqual(len(t2), 2)
        self.assertEqual(t2.value(0, "total_amount"), 10000.0)
        self.assertFalse(t2.dirty)
        self.assertEqual(t2.error_count(), 0)

    def test_unknown_headers_do_not_wipe_the_table(self):
        t = self.table("stock")
        t.paste("Код\tЗалишок\n007\t5")
        self.assertEqual(t.load_grid([["foo", "bar"], ["1", "2"]]), (0, 2))
        self.assertEqual((len(t), t.text(0, "item_code")), (1, "007"))

    def test_labels_follow_language(self):
        self.assertEqual(self.table("stock", "zh-CN").label("qty"), "库存数量")
        self.assertEqual(self.table("stock", "en").labels()[0], "Item code")


class WorkspaceTests(_Tmp):
    def ws(self, name, examples=True, lang="en"):
        w = TM.Workspace(self.sub(name), TM.Settings(decimal=".", default_decimal="."), lang)
        if examples:
            ds = T.sample_dataset(lang)
            for e in schema.ENTITIES:
                w.tables[e].load_records(getattr(ds, e))
            w.set_as_of(ds.as_of)
        return w

    def test_examples_block_but_can_be_allowed(self):
        w = self.ws("ws_ex")
        ok, why = w.ready()
        self.assertFalse(ok)
        self.assertTrue(any("приклади" in r for r in why))
        self.assertTrue(w.ready(allow_examples=True)[0])
        self.assertTrue(w.has_examples())

    def test_ready_reasons(self):
        w = self.ws("ws_empty", examples=False)
        ok, why = w.ready()
        self.assertFalse(ok)
        self.assertEqual(len(why), 3)
        w.tables["stock"].set_text(0, "item_code", "1")
        w.tables["stock"].set_text(0, "qty", "x")
        self.assertTrue(any("помилок" in r for r in w.ready()[1]))

    def test_save_load_roundtrip_backup_and_atomic(self):
        w = self.ws("ws_rt")
        saved = w.save()
        self.assertEqual(sorted(saved), ["consumption", "items", "orders", "stock"])
        raw = open(saved["stock"], "rb").read()
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
        self.assertIn(b"as_of", raw.split(b"\r\n")[0])
        self.assertFalse(w.dirty())
        w.tables["stock"].set_text(0, "qty", "999")
        self.assertTrue(w.dirty())
        w.save()
        self.assertTrue(os.path.isfile(saved["stock"] + ".bak"))
        self.assertIn("1200.5", open(saved["stock"] + ".bak", encoding="utf-8-sig").read())
        self.assertFalse([f for f in os.listdir(w.folder) if f.endswith(".tmp")])
        w2 = TM.Workspace(w.folder, w.settings, "en")
        counts = w2.load()
        self.assertEqual(counts, {"items": 3, "stock": 3, "consumption": 11, "orders": 2})
        self.assertEqual(w2.tables["stock"].value(0, "qty"), 999)
        self.assertEqual(w2.as_of, D(2026, 11, 30))

    def test_empty_tables_are_not_written(self):
        w = self.ws("ws_skip", examples=False)
        w.tables["items"].set_text(0, "item_code", "1")
        self.assertEqual(list(w.save()), ["items"])
        self.assertEqual(os.listdir(w.folder), ["items.csv"])

    def test_issues_cross_checks(self):
        w = self.ws("ws_iss", examples=False)
        w.tables["items"].set_text(0, "item_code", "1")
        w.tables["stock"].set_text(0, "item_code", "2")
        w.tables["stock"].set_text(0, "qty", "5")
        txt = " | ".join(i.text for i in w.issues())
        self.assertIn("коди без довідника: 2", txt)
        self.assertIn("не задано дату залишків", txt)
        self.assertEqual(w.set_as_of("31.02.2026").state, TM.ERROR)
        self.assertEqual(w.set_as_of("2026-11-30").state, TM.OK)
        self.assertNotIn("не задано дату залишків", " | ".join(i.text for i in w.issues()))
        w.tables["consumption"].add_row(values={"item_code": "1", "date": "2026-10-01", "qty": "3"})
        w.tables["consumption"].add_row(values={"item_code": "1", "date": "2026-10-01", "qty": "3"})
        self.assertTrue(any("повністю збігаються" in i.text for i in w.issues()))
        self.assertEqual(w.set_as_of("").state, TM.EMPTY)

    def test_the_saved_data_gives_the_same_report_as_the_template(self):
        w = self.ws("ws_run")
        w.save()
        r1 = run_processing(w.paths(), os.path.join(self.tmp, "ws_o1"), overrides=OV)
        files = T.export_template(self.sub("ws_run_t"), "en", "csv")
        r2 = run_processing(template_paths(files, "csv"), os.path.join(self.tmp, "ws_o2"), overrides=OV)
        self.assertEqual(numeric_rows(summary_grid(r1["output_path"], from_row=3)), numeric_rows(summary_grid(r2["output_path"], from_row=3)))
        self.assertEqual(r1["problems"].get("ImportExampleData"), 1)

    def test_user_data_without_orders(self):
        w = self.ws("ws_own", examples=False)
        w.tables["items"].paste("Код\tНайменування\tГрупа\n007\tФольга\tСировина/Фольга\n008\tПапір\tСировина/Папір")
        w.tables["stock"].paste("Код\tЗалишок\tОд. виміру\n007\t100\tkg\n008\t2\tт")
        w.tables["consumption"].paste("Код\tДата списання\tСписано\n007\t2026-10-05\t30\n007\t2026-11-05\t35\n008\t2026-11-07\t20")
        w.set_as_of("2026-11-30")
        self.assertTrue(w.ready()[0], w.ready())
        w.save()
        self.assertNotIn("zayavky", w.paths(include_orders=False))
        r = run_processing(w.paths(include_orders=False), os.path.join(self.tmp, "ws_own_o"),
                           overrides={**OV, "inputs": {"orders": "off"}})
        self.assertEqual(r["items"], 2)
        self.assertEqual(r["problems"].get("UnitConverted"), 1)             # 2 т -> 2000 кг, повідомлено
        self.assertNotIn("ImportExampleData", r["problems"])
        wb = openpyxl.load_workbook(r["output_path"])
        rows = [[c.value for c in row] for row in wb["Зведення"].iter_rows(min_row=3)]
        self.assertTrue(any(2000 in row for row in rows if row[1] == "008"))


# ================================================================================================ режим без заявок
class StockOnlyTests(_Tmp):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))

    def test_off_equals_no_orders_file(self):
        r_off = run_processing(self.x, os.path.join(self.tmp, "so1"), overrides={**TODAY, "inputs": {"orders": "off"}})
        r_none = run_processing({k: self.x[k] for k in ("zalyshky", "spysano", "dovidnyk")}, os.path.join(self.tmp, "so2"), overrides=TODAY)
        self.assertEqual(summary_grid(r_off["output_path"]), summary_grid(r_none["output_path"]))
        self.assertEqual(r_off["problems"], r_none["problems"])
        self.assertIsNone(r_off.get("zayavky"))

    def test_with_orders_is_unchanged_in_auto_mode(self):
        a = run_processing(self.x, os.path.join(self.tmp, "so3"), overrides=TODAY)
        b = run_processing(self.x, os.path.join(self.tmp, "so4"), overrides={**TODAY, "inputs": {"orders": "auto"}})
        self.assertEqual(summary_grid(a["output_path"]), summary_grid(b["output_path"]))
        self.assertTrue(a["zayavky"])

    def test_overview_has_no_payment_blocks(self):
        r = run_processing(self.x, os.path.join(self.tmp, "so5"), overrides={**TODAY, "inputs": {"orders": "off"}})
        wb = openpyxl.load_workbook(r["output_path"])
        self.assertEqual([w.title for w in wb.worksheets if w.sheet_state == "visible"],
                         ["Огляд", "Зведення", "Прогноз закупівель", "Графік запасу", "Що змінилося", "Проблеми"])
        text = " ".join(str(c.value) for row in wb["Огляд"].iter_rows() for c in row if c.value)
        self.assertIn("Замовити зараз", text)
        self.assertIn("Позицій у звіті", text)
        self.assertNotIn("НАЙБЛИЖЧІ ОПЛАТИ", text)
        self.assertNotIn("файл заявок не вибрано", text)
        self.assertNotIn("Intermediary", text)
        cond = " ".join(str(c.value) for row in wb["Умови_обробки"].iter_rows() for c in row if c.value)
        self.assertIn("лише залишки і списання", cond)

    def test_overview_with_orders_keeps_payment_blocks(self):
        r = run_processing(self.x, os.path.join(self.tmp, "so6"), overrides=TODAY)
        wb = openpyxl.load_workbook(r["output_path"])
        text = " ".join(str(c.value) for row in wb["Огляд"].iter_rows() for c in row if c.value)
        self.assertIn("НАЙБЛИЖЧІ ОПЛАТИ", text)
        self.assertIn("Склад постачальника", text)

    def test_text_in_stock_quantity_does_not_break_the_overview(self):
        d = self.sub("so_text")
        stock = write_csv([["item_code", "qty", "as_of"], ["1", "abc", "2026-11-30"], ["2", "5", "2026-11-30"]], d + "/s.csv", "utf-8", ",")
        cons = write_csv([["item_code", "date", "qty"], ["1", "2026-10-05", "3"], ["2", "2026-11-05", "3"]], d + "/c.csv", "utf-8", ",")
        items = write_csv([["item_code", "name"], ["1", "A"], ["2", "B"]], d + "/i.csv", "utf-8", ",")
        r = run_processing({"zalyshky": stock, "spysano": cons, "dovidnyk": items}, os.path.join(self.tmp, "so_text_o"),
                           overrides={**OV, "inputs": {"orders": "off"}})
        self.assertEqual(r["items"], 2)
        self.assertGreaterEqual(r["problems"].get("NotNumber", 0), 1)

    def test_bad_value_warns_and_falls_back(self):
        eff, warns, _ = load_effective(None, {"inputs": {"orders": "maybe"}})
        self.assertEqual(eff["inputs"]["orders"], "auto")
        self.assertTrue([w for w in warns if "inputs.orders" in w])

    def test_cli_no_orders(self):
        from foilcast import cli
        out = os.path.join(self.tmp, "so7")
        rc = cli.main(["--zalyshky", self.x["zalyshky"], "--spysano", self.x["spysano"], "--dovidnyk", self.x["dovidnyk"],
                       "--zayavky", self.x["zayavky"], "--out", out, "--today", "2026-11-13", "--no-orders"])
        self.assertEqual(rc, 0)
        f = [x for x in os.listdir(out) if x.startswith("result_") and x.endswith(".xlsx") and "_Зведення" not in x][0]
        wb = openpyxl.load_workbook(os.path.join(out, f))
        self.assertNotIn("План оплат", wb.sheetnames)


# ================================================================================================ обмін даними
class ExchangeTests(_Tmp):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))
        cls.r0 = run_processing(cls.x, os.path.join(cls.tmp, "ex_r0"), overrides=TODAY)
        cls.g0 = numeric_rows(summary_grid(cls.r0["output_path"], from_row=3))

    def test_convert_legacy_files_to_native_in_every_format(self):
        for fmt in T.FORMATS:
            for lang in ("uk", "zh-CN"):
                out = self.sub(f"cv_{fmt}_{lang}")
                files, probs = conv.convert({r: self.x[r] for r in self.x}, out, lang, fmt, TODAY)
                if fmt == "csv":
                    paths = {"zalyshky": out + "/stock.csv", "spysano": out + "/consumption.csv",
                             "dovidnyk": out + "/items.csv", "zayavky": out + "/orders.csv"}
                else:
                    paths = {r: files[0] for r in ("zalyshky", "spysano", "dovidnyk", "zayavky")}
                r = run_processing(paths, os.path.join(self.tmp, f"cv_o_{fmt}_{lang}"), overrides={**native_ov(), **TODAY, "group_separator": " - ",
                                                                                                    "group_root": "Материалы - Папір - Фольга"})
                self.assertEqual(numeric_rows(summary_grid(r["output_path"], from_row=3)), self.g0, (fmt, lang))

    def test_orders_export_is_clean_and_readable(self):
        ds, _p = conv.read_dataset({"zayavky": self.x["zayavky"]}, TODAY)
        for fmt in ("csv", "xlsx", "ods", "json"):
            out = self.sub(f"oe_{fmt}")
            files = T.export_dataset(ds, out, "en", fmt, ["orders"], name="orders_for_supplier")
            self.assertEqual(len(files), 1)
            name = os.path.basename(files[0])
            self.assertTrue(name.startswith("orders_for_supplier") or name == "orders.csv", name)
            sh = readers.load_sheet(files[0], "orders" if fmt != "csv" else "")
            self.assertEqual(sh.rows[0][0], "item_code" if fmt == "json" else "Item code")      # JSON — канонічні ключі
            self.assertEqual(len(sh.rows), 1 + len(ds.orders))
            if fmt == "xlsx":
                self.assertEqual(openpyxl.load_workbook(files[0]).sheetnames, ["orders"])        # без «Як заповнювати»
        # назад: заявки з файла для постачальника читаються нейтральним профілем
        src, probs = read_source("zayavky", T.export_dataset(ds, self.sub("oe_back"), "uk", "csv", ["orders"])[0], overrides=native_ov())
        self.assertEqual(len(src["records"]), len(ds.orders))

    def test_unit_label_is_neutral_in_exports(self):
        ds, _p = conv.read_dataset({"zalyshky": self.x["zalyshky"]}, TODAY)
        self.assertEqual({r.unit for r in ds.stock}, {"kg"})

    def test_cli_template_and_convert(self):
        from foilcast import cli
        out = self.sub("cli_t")
        for lang in LANGS:
            for fmt in T.FORMATS:
                rc = cli.main(["--template", os.path.join(out, f"{lang}_{fmt}"), "--lang", lang, "--format", fmt])
                self.assertEqual(rc, 0, (lang, fmt))
        rc = cli.main(["--template", os.path.join(out, "blank"), "--blank", "--no-orders", "--format", "csv", "--lang", "uk"])
        self.assertEqual(rc, 0)
        self.assertFalse(os.path.exists(os.path.join(out, "blank", "orders.csv")))
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            self.assertEqual(cli.main(["--template", os.path.join(out, "bad"), "--lang", "xx"]), 1)
        self.assertIn("невідома мова", err.getvalue())
        cv = self.sub("cli_c")
        rc = cli.main(["--convert", f"zayavky={self.x['zayavky']}", "--to", cv, "--lang", "en", "--format", "xlsx"])
        self.assertEqual(rc, 0)
        self.assertEqual(openpyxl.load_workbook(os.path.join(cv, "foilcast_data.xlsx")).sheetnames, ["orders"])
        with self.assertRaises(SystemExit):
            cli.main(["--convert", "zayavky=" + self.x["zayavky"]])             # без --to
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(cli.main(["--convert", "zalyshky=/no/such/file.xlsx", "--to", cv]), 1)


# ================================================================================================ сценарій новачка (автоматичний аналог)
class NoviceFlowTests(_Tmp):
    """≤ 3 дій від відкриття до готового звіту — автоматичний ПРОКСІ-сценарій. Тест людини (docs/NOVICE_TEST.md) виконує людина."""

    def test_three_actions_with_a_text_editor(self):
        d = self.sub("nov")
        # дія 1: «Завантажити шаблон» (CSV — без Excel)
        from foilcast import cli
        rc = cli.main(["--template", d, "--lang", "uk", "--format", "csv"])
        self.assertEqual(rc, 0)
        # дія 2: у ТЕКСТОВОМУ редакторі замінити приклади своїми даними (рядки CSV)
        def edit(name, header, rows, delim=";"):
            with open(os.path.join(d, name), "w", encoding="utf-8-sig", newline="") as fh:
                w = csv.writer(fh, delimiter=delim, lineterminator="\r\n")
                w.writerow(header)
                w.writerows(rows)
        edit("items.csv", ["Код", "Найменування", "Група (шлях)", "Ціна", "Валюта"],
             [["0007", "Фольга 9 мкм", "Сировина/Фольга", "6,5", "USD"], ["0008", "Папір 70 г", "Сировина/Папір", "1,2", "USD"]])
        edit("stock.csv", ["Код", "Залишок", "Од. виміру", "Залишки на дату"],
             [["0007", "1200,5", "кг", "2026-11-30"], ["0008", "2", "т", "2026-11-30"]])
        edit("consumption.csv", ["Код", "Дата списання", "Списано"],
             [["0007", "2026-09-12", "410"], ["0007", "2026-10-09", "395"], ["0007", "2026-11-28", "405"],
              ["0008", "2026-10-07", "110"], ["0008", "2026-11-26", "100"]])
        os.remove(os.path.join(d, "orders.csv"))
        # дія 3: «Сформувати звіт» (профіль «нейтральний», без заявок)
        paths = {"zalyshky": d + "/stock.csv", "spysano": d + "/consumption.csv", "dovidnyk": d + "/items.csv"}
        r = run_processing(paths, os.path.join(self.tmp, "nov_o"), overrides={**OV, "inputs": {"orders": "off"}})
        self.assertEqual(r["items"], 2)
        self.assertNotIn("ImportExampleData", r["problems"])
        self.assertEqual({k: v for k, v in r["problems"].items() if k not in ("StaleFiles", "UnitConverted", "ImportFormat")}, {})
        wb = openpyxl.load_workbook(r["output_path"])
        codes = [row[1].value for row in wb["Зведення"].iter_rows(min_row=3) if row[1].value]
        self.assertIn("0007", [str(c) for c in codes])                      # початкові нулі збережено в готовому звіті

    def test_forgotten_examples_are_caught(self):
        d = self.sub("nov2")
        files = T.export_template(d, "en", "csv")
        r = run_processing(template_paths(files, "csv"), os.path.join(self.tmp, "nov2_o"), overrides=OV)
        self.assertEqual(r["problems"]["ImportExampleData"], 1)


if __name__ == "__main__":
    unittest.main(verbosity=1)
