"""Доробка фази 5 (0.6.1): публічне API tr(), CJK-шрифт для HTML, інструмент перевірки zh-CN носієм мови, позначка чернетки.
Дані — синтетичні. Запуск: python tests/phase5b_test.py   (GUI-частина — tests/gui_phase5_test.py)"""
import base64
import json
import os
import re
import shutil
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "tools"))
from tests._isolate import isolate  # noqa: E402
isolate()

from foilcast import htmlfont, i18n  # noqa: E402
import i18n_extract as X  # noqa: E402
import zh_review as ZR  # noqa: E402


class TrApiTests(unittest.TestCase):
    def tearDown(self):
        i18n.set_language("uk", "both")

    def test_tr_follows_the_report_language_and_tr_ui_the_interface(self):
        i18n.set_language("en", "report")
        i18n.set_language("zh-CN", "ui")
        self.assertEqual(i18n.tr("Сформувати звіт"), "Create report")
        self.assertEqual(i18n.tr_ui("Сформувати звіт"), "生成报告")
        self.assertEqual(i18n.tr("Сформувати звіт"), i18n._L("Сформувати звіт"))

    def test_named_parameters_and_plurals(self):
        i18n.set_language("uk", "both")
        self.assertIn("5", i18n.tr_n("plural.orders", 5))
        forms = {i18n.tr_n("plural.orders", n).replace(str(n), "#") for n in (1, 2, 5)}
        self.assertEqual(len(forms), 3)                                  # українська: 3 форми
        i18n.set_language("zh-CN", "both")
        self.assertEqual(len({i18n.tr_n("plural.orders", n).replace(str(n), "#") for n in (1, 2, 5)}), 1)
        i18n.set_language("en", "both")
        self.assertEqual(len({i18n.tr_ui_n("plural.orders", n).replace(str(n), "#") for n in (1, 2, 5)}), 2)

    def test_engine_api_works_without_qt(self):
        """tr() не імпортує PySide6 (engine працює без GUI)."""
        import subprocess
        code = ("import sys; sys.path.insert(0, %r); from foilcast import i18n; i18n.set_language('en','both');"
                "print(i18n.tr('Сформувати звіт')); print('PySide6' in sys.modules)") % ROOT
        out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=60).stdout.split()
        self.assertEqual(out[-1], "False")


class HtmlFontTests(unittest.TestCase):
    def test_font_is_embedded_as_data_uri(self):
        css = htmlfont.font_face_css()
        m = re.search(r"base64,([A-Za-z0-9+/=]+)\)", css)
        self.assertTrue(m)
        with open(htmlfont.font_path(), "rb") as fh:
            self.assertEqual(base64.b64decode(m.group(1)), fh.read())
        self.assertIn("Open Font License", css)                            # примітка ліцензії OFL у сторінці
        self.assertIn(htmlfont.FAMILY, htmlfont.FONT_STACK)

    def test_page_is_self_contained(self):
        p = htmlfont.page("测试 <x>", "<p>库存</p>", "zh-CN")
        self.assertIn('<html lang="zh-Hans-CN">', p)
        self.assertIn('<meta charset="utf-8">', p)
        self.assertIn("测试 &lt;x&gt;", p)
        self.assertNotRegex(p, r"(src|href)=[\"']https?://")              # без мережевих ресурсів
        self.assertNotIn("@import", p)
        self.assertEqual(htmlfont.page("t", "b", embed_font=False).count("base64"), 0)

    def test_font_covers_every_chinese_character_of_the_catalogs(self):
        """Без Qt: таблиця cmap вбудованого шрифту містить усі китайські символи каталогів (те саме для GUI і HTML)."""
        try:
            from fontTools.ttLib import TTFont
        except ImportError:
            self.skipTest("fontTools немає — покриття перевіряє tests/gui_phase5_test.py через Qt")
        cmap = TTFont(htmlfont.font_path()).getBestCmap()
        chars = set()
        for d, _ds, fs in os.walk(os.path.join(ROOT, "foilcast", "locales")):
            for f in fs:
                if f.endswith(".json"):
                    with open(os.path.join(d, f), encoding="utf-8") as fh:
                        chars.update(ch for ch in fh.read() if "\u4e00" <= ch <= "\u9fff")
        self.assertEqual(sorted(ch for ch in chars if ord(ch) not in cmap), [])


class DraftMarkTests(unittest.TestCase):
    def test_every_zh_catalog_is_marked_as_a_draft(self):
        with open(os.path.join(ROOT, "foilcast", "locales", "strings", "zh_CN.json"), encoding="utf-8") as fh:
            meta = json.load(fh)["_meta"]
        self.assertEqual(meta["status"], "draft")
        self.assertIn("母语者", meta["note"])
        for p in ("README.zh-CN.md", "docs/USER_GUIDE.zh-CN.md"):
            with open(os.path.join(ROOT, p), encoding="utf-8") as fh:
                self.assertIn("母语者", fh.read(), p)

    def test_meta_is_not_a_translation_and_survives_sync(self):
        self.assertNotIn("_meta", i18n.catalog("zh-CN"))
        self.assertIn("_meta", X.load("zh-CN"))
        self.assertEqual(list(X.load("zh-CN"))[0], "_meta")


class ReviewToolTests(unittest.TestCase):
    """Експорт книги → «перекладач» ставить OK / правки → імпорт. Каталог і стан — у тимчасових копіях."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="foilcast_zhrev_")
        self.cat = {k: v for k, v in X.load("zh-CN").items()}
        self._load, self._save, self._state = X.load, X.save, ZR.STATE
        store = {"zh-CN": dict(self.cat), "en": X.load("en")}
        X.load = lambda lang: dict(store[lang])
        X.save = lambda lang, data: store.__setitem__(lang, dict(data))
        self.store = store
        ZR.STATE = os.path.join(self.tmp, "state.json")
        ZR.load_state = lambda path=None: (lambda p: {} if not os.path.isfile(p) else
                                           {k: v for k, v in json.load(open(p, encoding="utf-8")).items() if not k.startswith("_")})(ZR.STATE)
        ZR.save_state = (lambda orig: lambda state, path=None: orig(state, ZR.STATE))(ZR.save_state)

    def tearDown(self):
        X.load, X.save, ZR.STATE = self._load, self._save, self._state
        import importlib
        importlib.reload(ZR)
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_round_trip(self):
        import openpyxl
        path = os.path.join(self.tmp, "review.xlsx")
        n = ZR.export(path)
        self.assertGreater(n, 1500)
        wb = openpyxl.load_workbook(path)
        self.assertEqual(wb.sheetnames, ["README", "Review", "Glossary"])
        self.assertGreater(wb["Glossary"].max_row, 10)
        ws = wb["Review"]
        rows = {ws.cell(r, 2).value: r for r in range(2, ws.max_row + 1)}
        r_ok = rows["Сформувати звіт"]
        ws.cell(r_ok, 6, "x")
        src_ph = next(k for k in rows if "{" in k and "@@" not in k and len(k) < 80)
        ws.cell(rows[src_ph], 5, "错误的译文")                          # без плейсхолдера — має бути відхилено
        r_fix = rows["Скасувати"]
        ws.cell(r_fix, 5, "取消操作")
        wb.save(path)
        res = ZR.import_review(path, "tester")
        self.assertEqual((res["ok"], res["fixed"], len(res["errors"])), (1, 1, 1))
        self.assertIn("плейсхолдери", res["errors"][0][2][0])
        self.assertEqual(self.store["zh-CN"]["Скасувати"], "取消操作")
        self.assertEqual(self.store["zh-CN"][src_ph], self.cat[src_ph])   # помилкова правка не застосована
        st = ZR.status(state=ZR.load_state(), zh=self.store["zh-CN"])
        self.assertEqual((st["reviewed"], st["stale"]), (2, 0))
        # текст змінили після перевірки — знову неперевірений
        zh2 = dict(self.store["zh-CN"], **{"Скасувати": "取消"})
        self.assertEqual(ZR.status(state=ZR.load_state(), zh=zh2)["stale"], 1)
        # повторний експорт «лише неперевірені» не містить перевірених
        p2 = os.path.join(self.tmp, "pending.xlsx")
        self.assertEqual(ZR.export(p2, only_pending=True), n - 2)

    def test_translation_checks(self):
        self.assertEqual(ZR.check_translation("{n} днів @@INT@@", "{n} 天 @@INT@@"), [])
        self.assertTrue(ZR.check_translation("{n} днів", "天"))
        self.assertTrue(ZR.check_translation("@@INT@@", "中间商"))
        self.assertTrue(ZR.check_translation("x", "  "))
        self.assertEqual(ZR.text_id("Скасувати"), ZR.text_id("Скасувати"))
        self.assertEqual(len(ZR.text_id("a")), 12)


if __name__ == "__main__":
    unittest.main(verbosity=1)
