"""Перевірка мов на ЦЬОМУ комп'ютері (`FoilCast.exe --lang-check`, 08_lang_check.bat): план фази 5, п. 5 і 9.

Відкриває головне вікно, «Ввести дані», майстер імпорту й «Налаштування» кожною мовою (uk / en / zh-CN) зі СПРАВЖНІМИ шрифтами
системи і перевіряє:
  * кожен китайський символ видимих текстів є хоча б в одному шрифті, який Qt використає для віджета (немає «квадратиків»);
  * тексти кнопок і міток не обрізані; мінімальна ширина головного вікна вміщується в екран 1366 px;
Результат — logs/lang_check_<дата>/: знімки вікон (PNG), report.html (з вбудованим шрифтом — китайський текст видно в будь-якому
браузері) і report.txt. Код виходу 0 — усе PASS, 1 — є FAIL. Дані — синтетичні; файли input/, output/, settings.json не змінюються.

Це автоматична частина перевірки. Чи ПРАВИЛЬНИЙ китайський переклад — вирішує носій мови (docs/I18N.md, tools/zh_review.py)."""
import datetime as dt
import html
import os
import sys
import tempfile

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QFontMetrics
from PySide6.QtWidgets import QApplication, QCheckBox, QLabel, QMessageBox, QPushButton, QToolButton, QWidget

LANGS = ("uk", "en", "zh-CN")
_CJK = lambda ch: "\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" or "\uff00" <= ch <= "\uffef"


def visible_texts(root):
    """[(віджет, текст)] видимих кнопок, прапорців і міток."""
    out = []
    for w in [root] + root.findChildren(QWidget):
        if not w.isVisible():
            continue
        if isinstance(w, (QPushButton, QToolButton, QCheckBox, QLabel)):
            t = w.text()
            if t and not (isinstance(w, QLabel) and w.textFormat() == Qt.RichText):
                out.append((w, t))
        if w is root and w.windowTitle():
            out.append((w, w.windowTitle()))
    return out


def clipped_texts(root, tolerance=6):
    """Віджети з текстом, що не вміщується у свою ширину (без переносу). -> [(клас, текст, потрібно, є)]."""
    bad = []
    for w in root.findChildren(QWidget):
        if not w.isVisible() or w.width() <= 0 or type(w).__name__ == "HelpButton":
            continue
        text = ""
        if isinstance(w, (QPushButton, QToolButton, QCheckBox)):
            text = w.text()
        elif isinstance(w, QLabel) and not w.wordWrap() and w.textFormat() != Qt.RichText and not w.pixmap():
            text = w.text()
        if not text or "\n" in text:
            continue
        need = QFontMetrics(w.font()).horizontalAdvance(text.replace("&", ""))
        have = w.width() - (20 if isinstance(w, (QPushButton, QToolButton)) else 0)
        if need > have + tolerance and w.width() <= w.sizeHint().width() + tolerance:
            bad.append((type(w).__name__, text[:40], need, have))
    return bad


def missing_glyphs(root):
    """Китайські символи видимих текстів, яких немає в ЖОДНОМУ шрифті з родин віджета (Qt тоді покаже «квадратик»). -> рядок символів."""
    miss = set()
    cache = {}
    for w, text in visible_texts(root):
        fams = tuple(w.font().families() or [w.font().family()])
        for ch in {c for c in text if _CJK(c)}:
            key = (fams, ch)
            if key not in cache:
                cache[key] = any(QFontMetrics(QFont(f)).inFontUcs4(ord(ch)) for f in fams)
            if not cache[key]:
                miss.add(ch)
    return "".join(sorted(miss))


class _Checks:
    def __init__(self):
        self.rows = []                 # (мова, назва, ok, деталі)

    def add(self, lang, name, ok, info=""):
        self.rows.append((lang, name, bool(ok), "" if ok else str(info)))
        return ok


def _quiet_dialogs():
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
    QMessageBox.information = staticmethod(lambda *a, **k: QMessageBox.Ok)
    QMessageBox.warning = staticmethod(lambda *a, **k: QMessageBox.Ok)
    QMessageBox.critical = staticmethod(lambda *a, **k: QMessageBox.Ok)


def run(out_dir=None, langs=LANGS, app=None):
    """Виконує перевірку. -> (код виходу, шлях до report.html)."""
    from foilcast import htmlfont, i18n
    from foilcast.engine.settings import app_root
    from foilcast.gui import fonts, prefs
    _quiet_dialogs()
    app = app or QApplication.instance() or QApplication(sys.argv)
    fam = fonts.install(app)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = out_dir or os.path.join(app_root(), "logs", "lang_check_" + stamp)
    os.makedirs(out_dir, exist_ok=True)
    ck = _Checks()
    ck.add("—", "Вбудований CJK-шрифт завантажено в Qt", bool(fam), "шрифт не знайдено або не завантажено (assets/fonts)")
    screen = app.primaryScreen()
    ck.add("—", "Платформа Qt / екран", True)
    env = f"{app.platformName()}, {screen.size().width()}×{screen.size().height()} @ {screen.devicePixelRatio():g}" if screen else app.platformName()

    real_load, real_save = prefs.load, prefs.save
    prefs.save = lambda data: True                       # налаштування користувача не змінюються
    tmp = tempfile.mkdtemp(prefix="foilcast_langcheck_")
    empty = os.path.join(tmp, "in")
    os.makedirs(empty)
    old = (i18n.ui_lang(), i18n.report_lang())
    shots = {}
    try:
        from foilcast.gui.data_entry import DataEntryDialog
        from foilcast.gui.extras import SettingsDialog
        from foilcast.gui.main_window import MainWindow
        from foilcast.gui.mapping_wizard import MappingWizard
        from foilcast.model import tablemodel as TM, templates as T
        for lang in langs:
            prefs.load = lambda lang=lang: dict(real_load(), ui_language=lang, report_language=lang)
            i18n.set_language(lang, "ui")
            i18n.set_language(lang, "report")
            w = MainWindow(app)
            w.input_dir = lambda: empty
            w.ui["last_files"] = {}
            w.resize(1280, 800)
            w.show()
            app.processEvents()
            windows = [("main", w)]
            ck.add(lang, "Головне вікно: мінімальна ширина ≤ 1366 px", w.minimumSizeHint().width() <= 1366, w.minimumSizeHint().width())
            ws = TM.Workspace(os.path.join(tmp, "data_" + lang), TM.Settings(), lang)
            ds = T.sample_dataset(lang if lang in ("uk", "en", "zh-CN") else "en")
            for e in ws.tables:
                ws.tables[e].load_records(getattr(ds, e))
            d = DataEntryDialog(w, ws)
            d.resize(1180, 760)
            d.show()
            wz = MappingWizard(w, "", "stock")
            wz.resize(1100, 760)
            wz.show()
            sd = SettingsDialog(w)
            sd.show()
            app.processEvents()
            windows += [("entry", d), ("wizard", wz), ("settings", sd)]
            for name, win in windows:
                miss = missing_glyphs(win)
                ck.add(lang, f"{name}: усі китайські символи мають гліф у шрифтах вікна", not miss, miss[:60])
                bad = clipped_texts(win)
                ck.add(lang, f"{name}: тексти кнопок і міток не обрізані", not bad, bad[:4])
                png = os.path.join(out_dir, f"{name}_{lang}.png")
                win.grab().save(png)
                shots.setdefault(lang, []).append((name, os.path.basename(png)))
            for _n, win in reversed(windows):
                win.close()
            app.processEvents()
    except Exception as exc:                                           # noqa: BLE001 — звіт має з'явитися навіть після збою
        import traceback
        ck.add("—", "Перевірка завершилась без збою", False, f"{type(exc).__name__}: {exc}\n{traceback.format_exc()}")
    finally:
        prefs.load, prefs.save = real_load, real_save
        i18n.set_language(old[0], "ui")
        i18n.set_language(old[1], "report")

    failed = [r for r in ck.rows if not r[2]]
    summary = f"{len(ck.rows) - len(failed)}/{len(ck.rows)} PASS"
    lines = [f"FoilCast — перевірка мов ({stamp}), {env}", f"РАЗОМ: {summary}", ""]
    lines += [f"{'PASS' if ok else 'FAIL'} [{lang}] {name}" + (f" — {info}" if info else "") for lang, name, ok, info in ck.rows]
    with open(os.path.join(out_dir, "report.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    rows = "".join(f"<tr><td>{html.escape(lang)}</td><td>{html.escape(name)}</td>"
                   f"<td class='{'pass' if ok else 'fail'}'>{'PASS' if ok else 'FAIL'}</td><td>{html.escape(info)}</td></tr>"
                   for lang, name, ok, info in ck.rows)
    imgs = "".join(f"<h2>{html.escape(lang)}</h2>" + "".join(f"<h3>{html.escape(n)}</h3><img src='{html.escape(p)}' alt='{html.escape(n)} {html.escape(lang)}'>"
                                                          for n, p in items) for lang, items in shots.items())
    body = (f"<h1>FoilCast — перевірка мов / language check / 语言检查</h1><p>{html.escape(env)} — <b>{summary}</b></p>"
            "<p>Перевірте знімки очима: китайський текст без «квадратиків», нічого не налазить одне на одне. "
            "Правильність перекладу оцінює носій мови (tools/zh_review.py).</p>"
            f"<p lang='zh-Hans-CN'>示例：库存、采购预测、付款计划、逾期、尾款、预付款、集装箱。</p>"
            f"<table><tr><th>Мова</th><th>Перевірка</th><th>Статус</th><th>Деталі</th></tr>{rows}</table>{imgs}")
    rep = os.path.join(out_dir, "report.html")
    with open(rep, "w", encoding="utf-8") as fh:
        fh.write(htmlfont.page("FoilCast — language check", body, "uk"))
    print("\n".join(lines))
    print(f"\nЗвіт: {rep}")
    return (1 if failed else 0), rep


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    out = None
    if "--out" in argv and argv.index("--out") + 1 < len(argv):
        out = argv[argv.index("--out") + 1]
    code, _rep = run(out)
    return code
