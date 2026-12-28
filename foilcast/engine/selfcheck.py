"""1.23.0: самоперевірка зібраної програми без вікна: FoilCast.exe --selftest (або python run_foilcast.py --selftest).

Перевіряє в середовищі запуску (EXE або python): імпорти, ресурси поруч із програмою (settings.json, шаблон
виключень), обробку СИНТЕТИЧНИХ даних для профілів «Фольга» і «Лаки», підсумковий план оплат (фольга + лаки) і —
якщо в збірці є Qt-платформа offscreen — створення головного вікна без показу на екрані.
Звіт: logs/selftest_<дата>.txt (і консоль для FoilCast_DEBUG.exe). Код виходу: 0 — усе PASS, 1 — є FAIL.
Робочі файли пишуться в тимчасову папку; input/, output/, settings.json і ui_settings.json не змінюються.
"""
import datetime as dt
import os
import shutil
import sys
import tempfile
import traceback

RESULTS = []


def _check(name, fn):
    try:
        res = fn()
        ok, info = (res if isinstance(res, tuple) else (bool(res), ""))
        status = "PASS" if ok else "FAIL"
    except Exception as exc:  # noqa: BLE001 — будь-яка помилка перевірки = FAIL з причиною
        status, info = "FAIL", f"{type(exc).__name__}: {exc}"
        info += " | " + traceback.format_exc(limit=3).replace("\n", " / ")
    RESULTS.append((status, name, info))
    return status == "PASS"


def _skip(name, why):
    RESULTS.append(("NOT RUN", name, why))


# ---------------------------------------------------------------- синтетичні дані (без пакета tests)
def _synth(d):
    import openpyxl
    from . import zayavky_file as zf
    D = dt.datetime
    os.makedirs(d, exist_ok=True)
    g = "Материалы - Selfcheck - Тест"
    p = {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Внутренний код ТМЦ", "Наименование", "Группа ТМЦ", "Дата последнего движения",
               "Дата последнего прихода", "Ед.изм.", "Остаток на 10.11.2026", None, None, "Зарезервировано", None,
               "Свободный остаток", None])
    ws.append([None] * 6 + ["Кол-во", "Цена", "Стоимость", "Кол-во", "Стоимость", "Кол-во", "Стоимость"])
    for c in range(1, 7):
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
    for rng in ("G1:I1", "J1:K1", "L1:M1"):
        ws.merge_cells(rng)
    ws.append([99001, "Selfcheck фольга", g, D(2026, 11, 1), D(2026, 10, 1), "кг", 100, 5, 500, 0, 0, 100, 500])
    p["zalyshky"] = os.path.join(d, "zal.xlsx")
    wb.save(p["zalyshky"])
    wb = openpyxl.Workbook()
    ws = wb.active
    for _ in range(4):
        ws.append(["Звіт"])
    ws.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
    for m in (8, 9, 10):
        ws.append([D(2026, m, 15), 99001, "Selfcheck фольга", 300, g])
    p["spysano"] = os.path.join(d, "sp.xlsx")
    wb.save(p["spysano"])
    wb = openpyxl.Workbook()
    ws = wb.active
    for _ in range(3):
        ws.append(["Номенклатура"])
    ws.append(["Внутренний код ТМЦ", "Наименование", "Группа ТМЦ", "Цена продажная", "Валюта продажной цены",
               "Дней с последнего прихода", "Дней с последнего движения"])
    ws.append([99001, "Selfcheck фольга", g, 6.5, "USD", 40, 9])
    ws.append([99101, "Selfcheck лак", "Материалы - Selfcheck - Лаки", 20, "EUR", 10, 9])
    p["dovidnyk"] = os.path.join(d, "dov.xlsx")
    wb.save(p["dovidnyk"])

    def zfile(path, profile, rows, cols):
        w = openpyxl.Workbook()
        a = w.active
        a.title = zf.SHEET
        a.append(["Заявки"])
        a.append([c[1] for c in cols])
        keys = [c[0] for c in cols]
        for r in rows:
            a.append([r.get(k) for k in keys])
        s = w.create_sheet(zf.SUPPLIERS)
        s.append([c[1] for c in zf.SUP_COLS])
        w.save(path + ".src.xlsx")
        zf.build(path + ".src.xlsx", path, 10, profile=profile)
        os.remove(path + ".src.xlsx")

    p["zayavky"] = os.path.join(d, "zay.xlsx")
    zfile(p["zayavky"], "foil", [{"A": D(2026, 11, 1), "B": 99001, "C": "Selfcheck фольга", "D": 1000, "F": 10000}],
          zf.COLS)
    p["zayavky_lak"] = os.path.join(d, "zay_lak.xlsx")
    zfile(p["zayavky_lak"], "lak", [{"A": D(2026, 11, 1), "B": 99101, "C": "Selfcheck лак", "D": 50, "F": 1000}],
          zf.LAK_COLS)
    return p


def main(argv=None):
    from . import VERSION, terms
    from .settings import app_root, load_effective
    from foilcast import i18n
    i18n.set_language("uk", "both")              # звіт самоперевірки — українською (її перевірки порівнюють тексти)
    root = app_root()
    frozen = bool(getattr(sys, "frozen", False))
    tmp = tempfile.mkdtemp(prefix="foilcast_selfcheck_")
    RESULTS.clear()
    _check("Версія і корінь програми", lambda: (bool(VERSION), f"v{VERSION}, {root}"))
    _check("settings.json поруч із програмою читається",
           lambda: (os.path.isfile(os.path.join(root, "settings.json"))
                    and not [w for w in load_effective()[1] if terms.kind_of(w) in ("settings_unreadable", "settings_missing")],
                    "; ".join(load_effective()[1])))

    def _prof():
        from . import profile
        eff = load_effective()[0]
        pid = eff.get("input_profile") or profile.DEFAULT_ID
        errs = profile.validate(profile.load(pid), pid)
        return not errs, f"{profile.describe(pid)} ({profile.origin_of(pid)}); профілів: {len(profile.available())}" \
            + (("; " + "; ".join(errs[:3])) if errs else "")
    _check("Профіль вхідного формату (foilcast/profiles) читається й коректний", _prof)

    def _cat():
        langs = terms.languages()
        base = terms.label("sheet.summary")
        return bool(langs) and base != "sheet.summary" and terms.is_label("sheet.summary", base), \
            f"мови: {', '.join(langs)}; «{base}»"
    _check("Каталог мов (foilcast/locales) читається", _cat)

    def _tpl():
        from . import exceptions
        eff = load_effective()[0]
        pth = eff.get("exceptions_file") or "templates/exceptions.xlsx"
        pth = pth if os.path.isabs(pth) else os.path.join(root, pth)
        _r, warn = exceptions.load(pth, eff.get("exceptions_sheet", "Виключені групи"))
        return os.path.isfile(pth) and not warn, warn or pth
    _check("Шаблон виключень (templates/exceptions.xlsx) читається", _tpl)
    ctx = {}
    _check("Синтетичні вхідні файли (фольга, лаки)", lambda: bool(ctx.setdefault("p", _synth(os.path.join(tmp, "in")))))
    p = ctx.get("p")
    out = os.path.join(tmp, "out")
    if p:
        from . import exceptions, run_processing
        exf = os.path.join(tmp, "exceptions_selfcheck.xlsx")
        exceptions.write_template(exf)
        ov = {"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf, "only_with_activity": True,
              "language": {"report": "uk"}}       # самоперевірка очікує українські тексти, незалежно від мови системи

        def _foil():
            r = run_processing({k: p[k] for k in ("zalyshky", "spysano", "dovidnyk", "zayavky")}, out, overrides=ov)
            ctx["foil"] = r
            import openpyxl
            wb = openpyxl.load_workbook(r["output_path"], read_only=True)
            need = ("overview", "summary", "payment_plan", "payments_list", "problems")
            return all(terms.has_sheet(wb, sid) for sid in need), os.path.basename(r["output_path"])
        _check("Обробка «Фольга» (Залишки + Списано + Довідник + Заявки)", _foil)

        def _lak():
            r = run_processing({"dovidnyk": p["dovidnyk"], "zayavky": p["zayavky_lak"]}, out,
                               overrides={**ov, "profile": "lak"})
            ctx["lak"] = r
            return terms.material_of_filename(os.path.basename(r["output_path"])) == "lak", os.path.basename(r["output_path"])
        _check("Обробка «Лаки» (Довідник + Заявки лаків)", _lak)

        def _summary():
            r = ctx.get("lak") or {}
            path = r.get("payplan_summary")
            if not path or not os.path.isfile(path):
                return False, "файл не створено"
            from . import payplan_summary
            ps = payplan_summary.read_payments(ctx["foil"]["output_path"]) if ctx.get("foil") else []
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True)
            pay_ws = terms.get_sheet(wb, "payments")
            mats = {terms.material_id(row[0]) for row in pay_ws.iter_rows(min_row=2, values_only=True)} if pay_ws else set()
            return {"foil", "lak"} <= mats and bool(ps), os.path.basename(path)
        _check("Підсумковий план оплат: фольга + лаки", _summary)

        def _import():
            # 3.0: канонічний імпорт: CSV у GB18030, китайські дати (2026年11月13日), одиниця «吨» -> кг, нейтральний профіль
            import datetime as _dt
            import openpyxl
            from foilcast.model import export, records
            D = _dt.datetime
            g = "原料/纸/铝箔"
            ds = records.Dataset(
                items=[records.Item("00123", "铝箔 9微米", g, 6.5, "USD")],
                stock=[records.StockRow("00123", 2, "铝箔 9微米", g, D(2026, 11, 1), D(2026, 10, 1), "吨", 5000, 10000,
                                        0, 0, 2, 10000, D(2026, 11, 10))],
                consumption=[records.ConsumptionRow("00123", D(2026, 10, 7), 500, "铝箔 9微米", g)],
                as_of=D(2026, 11, 10))
            paths = export.write_all_csv(ds, os.path.join(tmp, "imp_in"), encoding="gb18030", date_format="%Y年%m月%d日")
            r = run_processing(paths, os.path.join(tmp, "imp_out"),
                               overrides={"input_profile": "foilcast_native", "zayavky": {"today": "2026-11-13"},
                                          "exceptions_file": exf, "only_with_activity": True})
            wb = openpyxl.load_workbook(r["output_path"], read_only=True)
            ws = terms.get_sheet(wb, "summary")
            text = " ".join(str(c) for row in ws.iter_rows(values_only=True) for c in row if c is not None)
            ok = "铝箔 9微米" in text and "00123" in text and "2000" in text and r["problems"].get("UnitConverted") == 1
            return ok, os.path.basename(r["output_path"])
        _check("Імпорт CSV (GB18030, нейтральний профіль, т -> кг)", _import)

        def _fmt():
            # 3.1: формат за вмістом: HTML-таблиця під розширенням .xls і CSV під .xlsx читаються правильно
            from . import readers
            html = os.path.join(tmp, "fmt_html.xls")
            with open(html, "w", encoding="utf-8") as fh:
                fh.write("<html><meta charset=utf-8><table><tr><td>item_code</td><td>qty</td></tr>"
                         "<tr><td>00123</td><td>1 234,5</td></tr></table></html>")
            csv_ = os.path.join(tmp, "fmt_csv.xlsx")
            with open(csv_, "w", encoding="utf-8") as fh:
                fh.write("item_code;qty\n00123;5\n")
            a, b = readers.load_sheet(html), readers.load_sheet(csv_)
            ok = (a.fmt, b.fmt) == ("html", "csv") and a.rows[1] == ["00123", "1 234,5"] and b.rows[1] == ["00123", "5"] \
                and "format_by_content" in a.meta["flags"] and "format_by_content" in b.meta["flags"]
            return ok, f"{a.fmt} / {b.fmt}"
        _check("Формат за вмістом (HTML під .xls, CSV під .xlsx)", _fmt)

        def _tpl4():
            # 4.0: шаблон (китайська, CSV) -> звіт у нейтральному форматі; приклади позначено критичним попередженням
            from foilcast.model import templates
            d = os.path.join(tmp, "tpl4")
            files = templates.export_template(d, "zh-CN", "csv", encoding="gb18030")
            paths = {"zalyshky": d + "/stock.csv", "spysano": d + "/consumption.csv", "dovidnyk": d + "/items.csv",
                     "zayavky": d + "/orders.csv"}
            r = run_processing(paths, os.path.join(tmp, "tpl4_out"),
                               overrides={"input_profile": "foilcast_native", "zayavky": {"today": "2026-11-30"},
                                          "exceptions_file": exf})
            return r["items"] == 3 and r["problems"].get("ImportExampleData") == 1, f"{len(files)} файлів; позицій {r['items']}"
        _check("Шаблон (zh-CN, GB18030) -> звіт; приклади EX-… позначено", _tpl4)

        def _wizard():
            # 4.0: майстер зіставлення (без Qt): чужі заголовки -> профіль у пам'яті -> пробне читання
            from foilcast.importers import mapping
            f = os.path.join(tmp, "wiz_stock.csv")
            with open(f, "w", encoding="utf-8") as fh:
                fh.write("SKU;On hand;UoM\n00123;1 200,5;kg\n00124;800;kg\n")
            r = mapping.auto_map(f, "stock")
            src = mapping.build_source("stock", r["columns"], r["assignment"], r["table"].header_row, r["table"].header_rows_count)
            dr = mapping.dry_run(f, "stock", src)
            return not r["errors"] and dr["ok"] and dr["rows"] == 2, f"поля: {', '.join(sorted(r['assignment']))}"
        _check("Майстер зіставлення колонок: підказка + пробне читання", _wizard)

        def _stock_only():
            r = run_processing({k: p[k] for k in ("zalyshky", "spysano", "dovidnyk", "zayavky")}, os.path.join(tmp, "so_out"),
                               overrides={**ov, "inputs": {"orders": "off"}})
            return r.get("zayavky") is None, "заявки проігноровано"
        _check("Режим «лише залишки і списання»", _stock_only)

        def _lang5():
            # 5.0: однакові числа в звітах трьома мовами; назви аркушів мовою звіту; мови не перемішуються
            from foilcast import i18n
            import openpyxl as _ox
            outs = {}
            for lang in ("uk", "en", "zh-CN"):
                r = run_processing({k: p[k] for k in ("zalyshky", "spysano", "dovidnyk", "zayavky")}, os.path.join(tmp, "l5_" + lang),
                                   overrides={**ov, "language": {"report": lang}})
                outs[lang] = (r, _ox.load_workbook(r["output_path"]).sheetnames)
            i18n.set_language("uk", "report")
            same = outs["en"][0]["items"] == outs["uk"][0]["items"] == outs["zh-CN"][0]["items"] and \
                outs["en"][0]["problems"] == outs["uk"][0]["problems"] == outs["zh-CN"][0]["problems"]
            first = {lang: terms.label_in("sheet.overview", lang) for lang in outs}        # назва за ідентифікатором мови
            ok = same and all(outs[lang][1][0] == first[lang] for lang in outs) and len(set(first.values())) == 3 \
                and all(len(n) <= 31 for lang in outs for n in outs[lang][1])
            return ok, f"аркуші: {outs['uk'][1][0]} / {outs['en'][1][0]} / {outs['zh-CN'][1][0]}"
        _check("Звіти трьома мовами (uk / en / zh-CN): однакові результати, назви аркушів", _lang5)

        def _lang5_catalogs():
            import json as _j
            from foilcast import i18n
            base = i18n._LOCALES                       # той самий каталог, що читає програма (у EXE — _internal)
            ok = all(os.path.isfile(os.path.join(base, "strings", f)) for f in ("en.json", "zh_CN.json")) and \
                i18n.t_lang("Позицій у звіті", "en") == "Items in the report" and i18n.t_lang("Позицій у звіті", "zh-CN") == "报告中的物料数"
            return ok, "каталоги strings/ читаються"
        _check("Каталоги перекладів читаються (en, zh-CN)", _lang5_catalogs)
    plat_dir = None
    try:
        import PySide6
        base = getattr(sys, "_MEIPASS", None)
        cands = [os.path.join(os.path.dirname(PySide6.__file__), "plugins", "platforms"),
                 os.path.join(os.path.dirname(PySide6.__file__), "Qt", "plugins", "platforms")]   # 1.33.3: інша розкладка пакета
        if base:
            cands.insert(0, os.path.join(base, "PySide6", "plugins", "platforms"))
        plat_dir = next((c for c in cands if os.path.isdir(c) and any(
            f.lower().startswith(("qoffscreen", "libqoffscreen")) for f in os.listdir(c))), None)
    except ImportError as exc:
        _skip("Головне вікно (offscreen)", f"PySide6 недоступний: {exc}")
    if plat_dir and os.name != "nt":
        # 1.33.3: на Linux без системних бібліотек Qt (libGL тощо) вікно не завантажити — це середовище, а не дефект програми
        try:
            import PySide6.QtWidgets  # noqa: F401
        except ImportError as exc:
            _skip("Головне вікно (offscreen)", f"Qt не завантажується в цьому середовищі: {exc}")
            plat_dir = None
    if plat_dir:
        def _gui():
            os.environ["QT_QPA_PLATFORM"] = "offscreen"
            if os.name == "nt" and os.path.isdir(os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")):
                os.environ.setdefault("QT_QPA_FONTDIR", os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"))
            from PySide6.QtWidgets import QApplication
            from foilcast.gui import prefs
            prefs.save = lambda data: True        # не писати ui_settings.json
            app = QApplication.instance() or QApplication(["FoilCast", "--selftest"])
            from foilcast.gui.main_window import MainWindow
            w = MainWindow(app)
            empty = os.path.join(tmp, "empty_input")
            os.makedirs(empty, exist_ok=True)
            w.input_dir = lambda: empty
            app.processEvents()
            # 1.33.3: з 1.31.0 є п'ята картка «Заявки лаків» (видима лише в режимі «Обидва») — SSOT: gui.main_window.SOURCES
            from foilcast.gui.main_window import SOURCES
            want = [row[0] for row in SOURCES]
            hidden = {sid: c.isHidden() for sid, c in w.cards.items()}
            ok = (list(w.cards) == want and want[:4] == ["zalyshky", "spysano", "dovidnyk", "zayavky"]
                  and hidden.get("zayavky_lak") is True and not any(v for k, v in hidden.items() if k != "zayavky_lak"))
            info = f"карток: {len(w.cards)} ({', '.join(w.cards)}); «zayavky_lak» прихована: {hidden.get('zayavky_lak')}"
            w.close()
            app.processEvents()
            return ok, info
        _check("Головне вікно (offscreen, без показу)", _gui)
    elif "PySide6" in sys.modules:
        _skip("Головне вікно (offscreen)", "у збірці немає Qt-платформи offscreen — перевірте вікно вручну")
    n_fail = sum(1 for s, *_ in RESULTS if s == "FAIL")
    lines = [f"FoilCast {VERSION} --selftest {dt.datetime.now():%d.%m.%Y %H:%M:%S}",
             f"Середовище: {'EXE (PyInstaller)' if frozen else 'python ' + sys.version.split()[0]}; корінь: {root}",
             "Дані: СИНТЕТИЧНІ (тимчасова папка, вхідні й вихідні файли користувача не змінюються)", ""]
    lines += [f"{s:8} {n}" + (f" — {i}" if i else "") for s, n, i in RESULTS]
    lines += ["", f"РАЗОМ: {sum(1 for s, *_ in RESULTS if s == 'PASS')}/{len(RESULTS)} PASS, FAIL {n_fail}, "
                  f"NOT RUN {sum(1 for s, *_ in RESULTS if s == 'NOT RUN')}"]
    text = "\n".join(lines)
    report = None
    try:
        logs = os.path.join(root, "logs")
        os.makedirs(logs, exist_ok=True)
        report = os.path.join(logs, f"selftest_{dt.datetime.now():%Y%m%d_%H%M%S}.txt")
        with open(report, "w", encoding="utf-8") as fh:
            fh.write(text + "\n")
    except OSError:
        report = None
    try:
        print(text)
        if report:
            print(f"Звіт: {report}")
    except Exception:  # noqa: BLE001 — віконний EXE без консолі
        pass
    shutil.rmtree(tmp, ignore_errors=True)
    return 1 if n_fail else 0
