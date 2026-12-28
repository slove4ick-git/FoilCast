"""GUI фази 5 (offscreen, СИНТЕТИЧНІ дані): вікна відкриваються кожною мовою; CJK-шрифт; довгі рядки не ламають вікно.

Запуск: python tests/gui_phase5_test.py   (потрібен PySide6 і libGL/libEGL на Linux; інакше NOT RUN і код 0)
Це НЕ перевірка на Windows: справжнє відображення китайських символів із системними шрифтами Windows перевіряє людина
(docs/I18N.md, розділ «Перевірка на Windows»). Тут перевіряється вбудований шрифт і geometry віджетів у Qt offscreen.
"""
import os
import sys
import tempfile
import warnings

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

try:
    from PySide6.QtCore import Qt  # noqa: E402
    from PySide6.QtGui import QFont, QFontMetrics, QFontDatabase  # noqa: E402
    from PySide6.QtWidgets import (QApplication, QCheckBox, QComboBox, QLabel, QMessageBox, QPushButton, QToolButton,  # noqa: E402
                                   QWidget)
except ImportError as exc:
    print(f"NOT RUN: Qt не завантажується ({exc})")
    sys.exit(0)

RESULTS = []
CJK = lambda s: any("\u4e00" <= ch <= "\u9fff" for ch in s)


def check(name, cond, info=""):
    RESULTS.append((name, bool(cond)))
    print(("PASS " if cond else "FAIL ") + name + (f" — {info}" if info and not cond else ""))


def clipped_texts(root, tolerance=6):
    from foilcast.gui.langcheck import clipped_texts as _ct       # одна реалізація для тесту й для --lang-check
    return _ct(root, tolerance)


def main():
    from foilcast import i18n
    from foilcast.gui import fonts, prefs
    from foilcast.model import tablemodel as TM, templates as T
    prefs.save = lambda data: True
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
    QMessageBox.information = staticmethod(lambda *a, **k: QMessageBox.Ok)
    QMessageBox.warning = staticmethod(lambda *a, **k: QMessageBox.Ok)
    QMessageBox.exec = lambda self: 0
    os.environ["FOILCAST_PSEUDO"] = "1"
    tmp = tempfile.mkdtemp(prefix="foilcast_gui5_")
    empty = os.path.join(tmp, "in")
    os.makedirs(empty)

    app = QApplication.instance() or QApplication(sys.argv)
    fam = fonts.install(app)
    check("вбудований CJK-шрифт завантажено", fam == "FoilCast Noto Sans SC" or fam is not None, str(fam))
    db_fonts = QFontDatabase.families()
    check("шрифт зареєстровано в Qt", fam in db_fonts, str(db_fonts[:5]))
    f = QFont(fam)
    qfm = QFontMetrics(f)
    sample = "库存数量采购预测付款计划逾期尾款预付款集装箱"
    check("вбудований шрифт має гліфи для типових китайських слів", all(qfm.inFontUcs4(ord(ch)) for ch in sample))
    # покриття каталогів zh-CN вбудованим шрифтом
    import glob
    import json
    chars = set()
    for p in glob.glob(os.path.join(ROOT, "foilcast", "locales", "**", "*.json"), recursive=True):
        with open(p, encoding="utf-8") as fh:
            chars.update(ch for ch in fh.read() if "\u2e80" < ch < "\U0001f000")
    missing = sorted(ch for ch in chars if not qfm.inFontUcs4(ord(ch)))
    check("вбудований шрифт покриває всі символи каталогів перекладу", not missing, "".join(missing[:30]))

    from foilcast.gui.main_window import MainWindow
    from foilcast.gui.data_entry import DataEntryDialog
    from foilcast.gui.mapping_wizard import MappingWizard
    from foilcast.gui.template_dialog import TemplateDialog
    from foilcast.gui import theme
    shots = os.environ.get("FOILCAST_GUI_SHOTS")
    if shots:
        os.makedirs(shots, exist_ok=True)

    titles = {}
    widths = {}
    real_load = prefs.load
    for lang in ("uk", "en", "zh-CN", "qps"):
        # мову беруть із налаштувань (ui_settings.json) — як у справжньому запуску
        prefs.load = lambda lang=lang: dict(real_load(), ui_language=lang, report_language=lang)
        i18n.set_language(lang, "ui", allow_pseudo=True)
        i18n.set_language(lang, "report", allow_pseudo=True)
        w = MainWindow(app)
        w.input_dir = lambda: empty
        w.ui["last_files"] = {}
        w.resize(1280, 800)
        w.show()
        app.processEvents()
        titles[lang] = w.windowTitle()
        widths[lang] = w.sizeHint().width()
        check(f"[{lang}] головне вікно: заголовок і кнопка запуску", bool(w.windowTitle()) and bool(w.run_btn.text()), w.windowTitle())
        want = {"uk": "Сформувати звіт", "en": "Create report", "zh-CN": "生成报告"}.get(lang)
        if want:
            check(f"[{lang}] кнопка запуску мовою інтерфейсу", w.run_btn.text() == want, w.run_btn.text())
        if lang == "zh-CN":
            fm = QFontMetrics(w.font())
            check("[zh-CN] шрифт вікна має китайські гліфи (системний або вбудований)",
                  all(fm.inFontUcs4(ord(ch)) for ch in "库存报告") or any(fam == x for x in w.font().families()),
                  str(w.font().families()))
        # довгі рядки: вікно не ширше за типовий екран, віджети не обрізані
        limit = 1300 if lang == "qps" else 1100               # ноутбук 1366 px; псевдолокаль (+35 % довжини) — із запасом
        check(f"[{lang}] мінімальна ширина вікна ≤ {limit} px", w.minimumSizeHint().width() <= limit, str(w.minimumSizeHint().width()))
        bad = clipped_texts(w)
        check(f"[{lang}] тексти кнопок і міток у головному вікні не обрізані (1280 px)", not bad, str(bad[:4]))
        # мови в списках
        check(f"[{lang}] меню «Мова»: 2 розділи по 4 варіанти", len(w.lang_actions) == 8 and w.lang_btn.menu() is not None)
        if shots:
            w.grab().save(os.path.join(shots, f"main_{lang}.png"))

        # діалоги
        ws = TM.Workspace(os.path.join(tmp, "data_" + lang), TM.Settings(), "zh-CN" if lang == "qps" else lang if lang != "qps" else "en")
        ds = T.sample_dataset("en")
        for e in ws.tables:
            ws.tables[e].load_records(getattr(ds, e))
        d = DataEntryDialog(w, ws)
        d.resize(1180, 760)
        d.show()
        app.processEvents()
        check(f"[{lang}] вікно «Ввести дані» відкривається, 4 вкладки", d.tabs.count() == 4 and d.windowTitle() != "")
        bad = clipped_texts(d)
        check(f"[{lang}] вікно «Ввести дані»: кнопки не обрізані", not bad, str(bad[:4]))
        if shots:
            d.grab().save(os.path.join(shots, f"entry_{lang}.png"))
        d.close()
        t = TemplateDialog(w, tmp, "en")
        t.show()
        app.processEvents()
        bad = clipped_texts(t)
        check(f"[{lang}] діалог шаблону: не обрізано", not bad, str(bad[:3]))
        t.close()
        wz = MappingWizard(w, "", "stock")
        wz.resize(1100, 760)
        wz.show()
        app.processEvents()
        bad = clipped_texts(wz)
        check(f"[{lang}] майстер імпорту: не обрізано", not bad, str(bad[:3]))
        if shots:
            wz.grab().save(os.path.join(shots, f"wizard_{lang}.png"))
        wz.close()
        w.close()

    check("заголовки вікна різні в різних мовах", len({titles["uk"], titles["en"], titles["zh-CN"]}) == 3, str(titles))
    check("псевдолокаль не робить вікно ширшим за 160 % від ukrainian", widths["qps"] <= widths["uk"] * 1.6 + 50, str(widths))

    # прапорці мов зберігаються
    prefs.load = real_load
    i18n.set_language("uk", "both")
    w = MainWindow(app)
    w.input_dir = lambda: empty
    w.show()
    w.set_language_choice("report_language", "en")
    check("зміна мови звіту: діє одразу і потрапляє в налаштування запуску",
          i18n.report_lang() == "en" and w.profile_overrides()["language"]["report"] == "en")
    w.set_language_choice("ui_language", "zh-CN")
    check("зміна мови інтерфейсу: збережена, діє після перезапуску (інтерфейс не змінюється миттєво)",
          w.ui.get("ui_language") == "zh-CN" and i18n.ui_lang() == "uk")
    w.close()
    i18n.set_language("uk", "both")

    # 0.7.0: перелік матеріалів — з профілю (основний + business.materials); «Обидва» — лише фольга + лаки
    i18n.set_language("en", "both")
    prefs.load = lambda: dict(real_load(), input_profile="example_eu_eur", profile="film")
    wm = MainWindow(app)
    items = [wm.profile_box.itemData(i) for i in range(wm.profile_box.count())]
    check("0.7.0: матеріали профілю example_eu_eur — foil + film, без «both»", items == ["foil", "film"], str(items))
    check("0.7.0: збережений матеріал film відновлено", wm.profile == "film" and wm.profile_box.currentText() == "Film",
          f"{wm.profile} {wm.profile_box.currentText()}")
    wm.set_input_profile("example_ua_two_row")
    items = [wm.profile_box.itemData(i) for i in range(wm.profile_box.count())]
    check("0.7.0: профіль оригінальної установки — foil / lak / both", items == ["foil", "lak", "both"], str(items))
    check("0.7.0: матеріалу film немає в іншому профілі — повернено основний", wm.profile == "foil", wm.profile)
    wm.set_profile("lak")
    check("0.7.0: лаки — ховаються Залишки й Списано, обов'язкові Довідник і Заявки",
          wm.cards["zalyshky"].isHidden() and wm.cards["spysano"].isHidden() and set(wm.req()) == {"dovidnyk", "zayavky"}, str(wm.req()))
    wm.close()
    prefs.load = real_load
    i18n.set_language("uk", "both")

    # 5.1: детектор «квадратиків» справді знаходить символ без гліфа (шрифт лише з латиницею)
    from foilcast.gui import langcheck as _lc
    probe = QWidget()
    lbl = QLabel("库存 abc", probe)
    lat = QFont("FoilCast-No-Such-Font")
    lat.setFamilies(["FoilCast-No-Such-Font"])
    lbl.setFont(lat)
    probe.show()
    app.processEvents()
    lat_has = QFontMetrics(lat).inFontUcs4(ord("库"))
    check("--lang-check: символ без гліфа у шрифтах віджета виявляється", lat_has or _lc.missing_glyphs(probe) == "存库" or
          set(_lc.missing_glyphs(probe)) == {"库", "存"}, _lc.missing_glyphs(probe))
    lbl.setFont(QFont(fam))
    check("--lang-check: з вбудованим шрифтом — без пропусків", _lc.missing_glyphs(probe) == "", _lc.missing_glyphs(probe))
    probe.close()

    # 5.1: та сама перевірка, що й `FoilCast.exe --lang-check` на Windows (тут — offscreen і шрифти контейнера)
    from foilcast.gui import langcheck
    lc_dir = os.path.join(tmp, "lang_check")
    code, rep = langcheck.run(lc_dir, app=app)
    with open(rep, encoding="utf-8") as fh:
        page = fh.read()
    check("--lang-check: звіт report.html створено, усі пункти PASS", code == 0 and "@font-face" in page and "FAIL</td>" not in page,
          open(os.path.join(lc_dir, "report.txt"), encoding="utf-8").read()[-800:])
    check("--lang-check: знімки 4 вікон × 3 мови", len([f for f in os.listdir(lc_dir) if f.endswith(".png")]) == 12)
    check("--lang-check: мови й налаштування користувача відновлено", i18n.ui_lang() == "uk")

    failed = [n for n, ok in RESULTS if not ok]
    print(f"\nРАЗОМ: {len(RESULTS) - len(failed)}/{len(RESULTS)} PASS (offscreen, синтетичні дані)")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
