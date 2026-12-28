"""GUI фази 4 (offscreen, СИНТЕТИЧНІ дані): шаблони, ввід даних, майстер імпорту, режим без заявок, інтеграція з головним вікном.

Запуск: python tests/gui_phase4_test.py
Потрібен PySide6 і системні бібліотеки Qt (на Linux — libGL/libEGL). Якщо Qt не завантажується — друкує NOT RUN і завершується
кодом 0 (як самоперевірка програми). Це НЕ перевірка на Windows: вигляд, мишa, перетягування файлів і справжній буфер обміну
Windows тут не перевіряються; буфер обміну — буфер Qt у режимі offscreen.
"""
import os
import shutil
import sys
import tempfile
import warnings

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
if os.name == "nt" and os.path.isdir(os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")):
    os.environ.setdefault("QT_QPA_FONTDIR", os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"))
warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

try:
    from PySide6.QtCore import Qt  # noqa: E402
    from PySide6.QtGui import QGuiApplication  # noqa: E402
    from PySide6.QtTest import QTest  # noqa: E402
    from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox  # noqa: E402
except ImportError as exc:                                          # Qt недоступний у цьому середовищі
    print(f"NOT RUN: Qt не завантажується ({exc})")
    sys.exit(0)

RESULTS = []


def check(name, cond, info=""):
    RESULTS.append((name, bool(cond)))
    print(("PASS " if cond else "FAIL ") + name + (f" — {info}" if info and not cond else ""))


def main():
    from foilcast.engine import profile
    from foilcast.gui import prefs
    from foilcast.importers import mapping as M
    from foilcast.model import schema, tablemodel as TM, templates as T
    from tests.import_test import make_legacy_xlsx, write_csv

    tmp = tempfile.mkdtemp(prefix="foilcast_gui4_")
    prefs.save = lambda data: True                                   # не писати ui_settings.json
    pdir = os.path.join(tmp, "profiles")
    os.makedirs(pdir)
    profile.user_dir = lambda: pdir                                  # профілі майстра — у тимчасову папку
    profile.reset_cache()
    # діалоги, що блокують: відповіді задаються тестом
    answers = {"question": QMessageBox.Yes}
    QMessageBox.question = staticmethod(lambda *a, **k: answers["question"])
    msgs = []
    QMessageBox.information = staticmethod(lambda *a, **k: msgs.append(("info", a[2] if len(a) > 2 else "")) or QMessageBox.Ok)
    QMessageBox.warning = staticmethod(lambda *a, **k: msgs.append(("warn", a[2] if len(a) > 2 else "")) or QMessageBox.Ok)
    QMessageBox.critical = staticmethod(lambda *a, **k: msgs.append(("crit", a[2] if len(a) > 2 else "")) or QMessageBox.Ok)
    QMessageBox.exec = lambda self: 0

    app = QApplication.instance() or QApplication(sys.argv)
    from foilcast.gui.data_entry import DataEntryDialog, SheetModel
    from foilcast.gui.main_window import MainWindow, Worker
    from foilcast.gui.mapping_wizard import MappingWizard
    from foilcast.gui.template_dialog import TemplateDialog

    empty_input = os.path.join(tmp, "empty_input")
    os.makedirs(empty_input)
    w = MainWindow(app)
    w.input_dir = lambda: empty_input
    w.ui["last_files"] = {}
    w.show()
    app.processEvents()

    # ------------------------------------------------------------------ головне вікно
    check("формат даних: legacy і нейтральний, типово legacy", [w.format_box.itemData(i) for i in range(w.format_box.count())][:2]
          == ["example_ua_two_row", "foilcast_native"] and w.input_profile == "example_ua_two_row")
    check("меню «Дані» має 4 дії", [a.text() for a in w.data_btn.menu().actions()] == [
        "Ввести дані вручну…", "Завантажити шаблон…", "Майстер імпорту файла…", "Експортувати заявки…"])
    check("профіль-перевизначення без режиму (формат даних + мова звіту)", w.profile_overrides() ==
          {"input_profile": "example_ua_two_row", "language": {"report": w.ui.get("report_language", "auto")}}, str(w.profile_overrides()))
    w.orders_chk.setChecked(True)
    app.processEvents()
    check("режим «лише залишки і списання»: картку заявок сховано, перевизначення inputs.orders=off",
          w.cards["zayavky"].isHidden() and w.profile_overrides().get("inputs") == {"orders": "off"} and w.orders_off)
    check("у цьому режимі обов'язкові картки — лише 3", [s for s in w.req()] == ["zalyshky", "spysano", "dovidnyk"])
    w.orders_chk.setChecked(False)
    app.processEvents()
    check("вимкнення режиму повертає картку заявок", not w.cards["zayavky"].isHidden() and "inputs" not in w.profile_overrides())

    # ------------------------------------------------------------------ шаблон
    tdir = os.path.join(tmp, "tmpl")
    dlg = TemplateDialog(w, tdir, "uk")
    made = {}
    for lang in ("uk", "en", "zh-CN"):
        for fmt in ("xlsx", "csv", "ods", "json"):
            dlg.lang.setCurrentIndex(dlg.lang.findData(lang))
            dlg.fmt.setCurrentIndex(dlg.fmt.findData(fmt))
            dlg.folder.setText(os.path.join(tdir, f"{lang}_{fmt}"))
            made[(lang, fmt)] = dlg.make()
    check("діалог шаблону створює всі 12 комбінацій мова × формат", all(made[k] and all(os.path.isfile(f) for f in made[k]) for k in made),
          str({k: bool(v) for k, v in made.items() if not v}))
    again = dlg.make()
    check("повторне створення не перезаписує (суфікс _2)", again and again[0] != made[("zh-CN", "json")][0] and "_2" in again[0])
    dlg.orders.setChecked(False)
    dlg.folder.setText(os.path.join(tdir, "no_orders"))
    dlg.fmt.setCurrentIndex(dlg.fmt.findData("csv"))
    f2 = dlg.make()
    check("без «Заявок» таблиці orders немає", f2 and "orders.csv" not in [os.path.basename(x) for x in f2])
    check("текст результату вказує видалити приклади", "EX-" in dlg.result.text())

    # ------------------------------------------------------------------ ввід даних
    ws = TM.Workspace(os.path.join(tmp, "data"), TM.Settings(), "uk")
    d = DataEntryDialog(w, ws)
    d.show()
    app.processEvents()
    m = d.models["stock"]
    v = d.views["stock"]
    check("4 вкладки: залишки, списання, довідник, заявки", [d.tabs.tabText(i) for i in range(d.tabs.count())]
          == ["Залишки", "Списання", "Довідник", "Заявки та оплати"])
    check("типово видно обов'язкові й поширені колонки", m.names == ["item_code", "name", "unit", "qty", "unit_price", "amount", "as_of"])
    check("зайвий порожній рядок унизу", m.rowCount() == 1)
    m.setData(m.index(0, 0), "0007")
    check("друк у зайвому рядку створює рядок і новий зайвий", len(ws.tables["stock"]) == 1 and m.rowCount() == 2)
    m.setData(m.index(0, m.names.index("qty")), "abc")
    from PySide6.QtCore import Qt as _Qt
    bad = m.data(m.index(0, m.names.index("qty")), _Qt.BackgroundRole)
    check("помилкова клітинка підсвічена, підказка пояснює", bad is not None and m.data(m.index(0, m.names.index("qty")), _Qt.ToolTipRole) == "не число")
    m.setData(m.index(0, m.names.index("qty")), "1 234,5")
    check("виправлення знімає підсвітку і нормалізує запис", m.data(m.index(0, m.names.index("qty")), _Qt.BackgroundRole) is None
          and m.index(0, m.names.index("qty")).data() == "1234.5")
    check("код «0007» лишається текстом", m.index(0, 0).data() == "0007")
    QGuiApplication.clipboard().setText("Код\tЗалишок\tОд. виміру\n0008\t2\tт\n0009\t5,5\tkg\n")
    v.setCurrentIndex(m.index(1, 0))
    res = v.paste_clipboard()
    check("вставка з буфера: заголовок розпізнано, 2 рядки", res and res["header"] and res["rows"] == 2 and len(ws.tables["stock"]) == 3, str(res))
    QTest.keyClick(v, Qt.Key_Z, Qt.ControlModifier)
    check("Ctrl+Z скасовує вставку цілком", len(ws.tables["stock"]) == 1)
    QTest.keyClick(v, Qt.Key_Y, Qt.ControlModifier)
    check("Ctrl+Y повертає", len(ws.tables["stock"]) == 3)
    v.setCurrentIndex(m.index(1, 0))
    v.selectRow(1)
    QTest.keyClick(v, Qt.Key_Delete)
    check("Delete очищає виділені клітинки", ws.tables["stock"].row_is_blank(1) or ws.tables["stock"].value(1, "item_code") is None)
    QTest.keyClick(v, Qt.Key_Z, Qt.ControlModifier)
    v.selectAll()
    v.copy_selection()
    check("Ctrl+C копіює виділене як TSV", QGuiApplication.clipboard().text().count("\t") >= 2 and "0007" in QGuiApplication.clipboard().text())
    v.clearSelection()
    v.selectRow(2)
    d._del_rows("stock")
    check("«Видалити рядки» видаляє рядки виділених клітинок", len(ws.tables["stock"]) == 2)
    d.asof.setText("2026-11-30")
    d._asof_changed()
    check("дата залишків підставляється в as_of", ws.as_of is not None and ws.tables["stock"].defaults.get("as_of") is not None)
    d.asof.setText("31.02.2026")
    d._asof_changed()
    check("помилкова дата залишків підсвічена", "ffc7ce" in d.asof.styleSheet())
    d.asof.setText("2026-11-30")
    d._asof_changed()
    d.refresh_issues()
    check("панель зауважень показує вимоги до формування", "немає даних: списання" in d.summary.text(), d.summary.text())
    d.lang_box.setCurrentIndex(d.lang_box.findData("zh-CN"))
    check("мова заголовків перемикається (中文)", m.headerData(3, Qt.Horizontal) == "库存数量 *")
    d.lang_box.setCurrentIndex(d.lang_box.findData("uk"))
    d.all_cols.setChecked(True)
    check("«Усі колонки» показує всі поля", m.columnCount() == len(schema.ENTITIES["stock"].fields))
    d.all_cols.setChecked(False)
    # заповнити решту й сформувати
    d.models["consumption"].paste("Код\tДата списання\tСписано\n0007\t2026-10-05\t30\n0007\t2026-11-05\t35\n0008\t2026-11-07\t20", QModelIndex_(d, "consumption"))
    d.models["items"].paste("Код\tНайменування\tГрупа (шлях)\n0007\tФольга\tСировина/Фольга\n0008\tПапір\tСировина/Папір\n0009\tІнше\tСировина/Папір",
                            QModelIndex_(d, "items"))
    d.refresh_issues()
    check("після заповнення можна формувати", d._ready, d.summary.text())
    saved = d.save()
    check("«Зберегти» пише CSV у папку даних", saved and all(os.path.isfile(p) for p in saved.values()) and not ws.dirty())
    check("dirty після збереження скинуто, закриття не питає", d._confirm_close())
    ws.tables["items"].set_text(0, "name", "Зміна")
    check("незбережені зміни → закриття питає (і не закриває без відповіді)", d._confirm_close() is False)
    d.save()

    # імпорт у таблицю та експорт
    tcsv = T.export_template(os.path.join(tmp, "imp_t"), "en", "csv")
    n = d.import_file("consumption", os.path.join(tmp, "imp_t", "consumption.csv"), append=False)
    check("імпорт CSV шаблону в таблицю (11 рядків прикладу)", n == 11 and len(ws.tables["consumption"]) == 11, str(n))
    n2 = d.import_file("consumption", os.path.join(tmp, "imp_t", "consumption.csv"), append=True)
    check("імпорт «додати в кінець»", len(ws.tables["consumption"]) == 22)
    odd = write_csv([["foo", "bar"], ["1", "2"]], os.path.join(tmp, "odd.csv"), "utf-8", ",")
    msgs.clear()
    d.import_file("stock", odd, append=False)
    check("файл із чужими заголовками — підказка про майстер, таблиця не пошкоджена", any("Майстер" in m_[1] for m_ in msgs))
    d.models["consumption"].undo()
    out = {}
    for fmt in ("csv", "xlsx", "ods", "json"):
        out[fmt] = d.export_table("stock", os.path.join(tmp, f"exp_stock.{fmt}"), lang="en")
    check("експорт таблиці в 4 формати", all(out[f] and os.path.isfile(out[f][0]) for f in out))
    from foilcast.engine import readers
    sh = readers.load_sheet(out["csv"][0])
    check("експорт не змінює мову таблиці в інтерфейсі", ws.tables["stock"].lang == "uk" and m.headerData(0, Qt.Horizontal) == "Код *")
    check("експортований CSV має підписи вибраної мови", sh.rows[0][0] == "Item code" and sh.rows[1][0] == "0007", str(sh.rows[:2]))

    # «Зберегти й сформувати»: приклади блокують, свої дані проходять
    ws2 = TM.Workspace(os.path.join(tmp, "data2"), TM.Settings(), "en")
    ds = T.sample_dataset("en")
    for e in schema.ENTITIES:
        ws2.tables[e].load_records(getattr(ds, e))
    ws2.set_as_of(ds.as_of)
    d2 = DataEntryDialog(w, ws2)
    answers["question"] = QMessageBox.No
    msgs.clear()
    check("приклади шаблону не формуються без підтвердження", d2.save_and_generate() is False and not d2.generate)
    answers["question"] = QMessageBox.Yes
    check("свідомий демо-запуск дозволено", d2.save_and_generate() is True and d2.generate and ws2.paths())
    ws3 = TM.Workspace(os.path.join(tmp, "data3"), TM.Settings(), "uk")
    d3 = DataEntryDialog(w, ws3)
    msgs.clear()
    check("порожні таблиці: формувати не можна, причини названо", d3.save_and_generate() is False and any("немає даних" in m_[1] for m_ in msgs))

    # ------------------------------------------------------------------ головне вікно + ввід
    ran = {}
    w.start = lambda: ran.setdefault("start", True)
    w.use_workspace(ws)
    check("«Сформувати з введених даних»: формат нейтральний, картки заповнені", w.input_profile == "foilcast_native"
          and all(w.cards[s].path for s in ("zalyshky", "spysano", "dovidnyk")) and ran.get("start"))
    paths = {k: c.path for k, c in w.cards.items() if c.path}
    worker = Worker(paths, os.path.join(tmp, "out"), {"only_with_activity": True, **w.profile_overrides()})
    res = {}
    worker.done.connect(lambda r: res.setdefault("ok", r))
    worker.failed.connect(lambda m_: res.setdefault("err", m_))
    worker.run()
    check("звіт із введених даних формується (Worker)", "ok" in res and res["ok"]["items"] >= 2, str(res.get("err")))

    # ------------------------------------------------------------------ книга-шаблон у вікні
    w2 = MainWindow(app)
    w2.input_dir = lambda: empty_input
    w2.show()
    wb = T.export_template(os.path.join(tmp, "wb"), "zh-CN", "xlsx")[0]
    w2.assign_files([wb])
    app.processEvents()
    check("книга-шаблон займає всі 4 картки; формат даних переключено на нейтральний (за пропозицією)",
          all(w2.cards[s].path == os.path.normpath(wb) for s in ("zalyshky", "spysano", "dovidnyk", "zayavky")), str({k: bool(c.path) for k, c in w2.cards.items()}))
    check("формат даних тепер нейтральний", w2.input_profile == "foilcast_native")
    inp = os.path.join(tmp, "input_wb")
    T.export_template(inp, "en", "xlsx")
    w3 = MainWindow(app)
    w3.input_dir = lambda: inp
    w3.show()
    w3.load_from_input()
    app.processEvents()
    check("книга в папці input знаходиться автоматично, формат даних нейтральний", w3.input_profile == "foilcast_native"
          and all(w3.cards[s].path for s in ("zalyshky", "spysano", "dovidnyk", "zayavky")))
    w3.run_precheck()
    check("перевірка перед запуском працює з нейтральним форматом (картки без помилок читання)",
          not w3.precheck_failed and not any(r.get("error") for k, r in w3.precheck_result.items() if k != "_global"),
          str({k: r.get("error") for k, r in w3.precheck_result.items() if k != "_global"}))
    w3.orders_chk.setChecked(True)
    check("файл заявок не потрібен у режимі без заявок", w3.paths().get("zayavky") == "" and all(w3.cards[s].path for s in w3.req()))

    # ------------------------------------------------------------------ експорт заявок з головного вікна
    x = make_legacy_xlsx(os.path.join(tmp, "legacy"))
    w4 = MainWindow(app)
    w4.input_dir = lambda: empty_input
    w4.show()
    w4.cards["zayavky"].set_path(x["zayavky"])
    target = os.path.join(tmp, "orders_for_supplier.xlsx")
    QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (target, ""))
    files = w4.export_orders()
    import openpyxl
    check("експорт заявок із головного вікна в XLSX (канонічні колонки, без Excel)", files and openpyxl.load_workbook(files[0]).sheetnames == ["orders"]
          and openpyxl.load_workbook(files[0])["orders"].max_row == 5, str(files))
    w4.cards["zayavky"].set_path("")
    msgs.clear()
    check("без файла заявок експорт пояснює, що робити", w4.export_orders() == [] and any("Заявки" in m_[1] for m_ in msgs))

    # ------------------------------------------------------------------ майстер імпорту
    foreign = write_csv([["SKU", "Description", "Warehouse", "On hand", "UoM", "Unit cost", "Value", "Last issue date"],
                         ["00123", "Foil 9 um", "W1", "1 200,5", "kg", "5,2", "6 241", "2026-11-03"],
                         ["00124", "Foil 12 um", "W1", "800", "kg", "4,8", "3 840", "2026-11-10"]], os.path.join(tmp, "foreign_stock.csv"), "utf-8", ";")
    wz = MappingWizard(w, foreign, "stock")
    wz.show()
    check("майстер: файл прочитано, автопідказка зіставила всі колонки", wz.load_file() and len(wz.cols) == 8 and len(wz.assign) == 8
          and wz.assign["qty"] == 3 and not wz.errors, str(wz.assign))
    wz.set_field(3, None)
    check("зняття поля з колонки показує помилку обов'язкового поля", any("qty" in e or "Залишок" in e for e in wz.errors))
    wz.set_field(3, "qty")
    wz.set_field(6, "qty")
    check("те саме поле в іншій колонці переносить призначення (колонка D стає «не використовувати»)", wz.assign["qty"] == 6
          and wz.map_table.cellWidget(3, 3).currentData() in ("", None))
    wz.set_field(3, "qty")
    wz.set_field(6, "amount")
    res = wz.dry_run()
    check("пробне читання: прочитано 2 рядки", res and res["ok"] and res["rows"] == 2, str(res and res["error"]))
    check("add_source додає таблицю в профіль", wz.add_source() and "zalyshky" in wz.sources)
    wz.pid.setText("gui_erp")
    wz.ptitle.setText("GUI test ERP")
    path_saved = wz.save()
    check("профіль збережено в папку профілів і видно завантажувачу", path_saved and os.path.isfile(path_saved)
          and profile.origin_of("gui_erp") == "user")
    answers["question"] = QMessageBox.No
    check("повторне збереження питає про перезапис; «Ні» — не збережено", wz.save() is None)
    answers["question"] = QMessageBox.Yes
    check("«Так» перезаписує зі збереженням копії .bak", wz.save() is not None and any(f.startswith("gui_erp.json.bak_") for f in os.listdir(pdir)))
    # нестандартний заголовок на 2-му рядку: ручна зміна рядка заголовка
    pre = write_csv([["Звіт"], [""], ["Артикул", "Залишок"], ["007", "5"]], os.path.join(tmp, "pre.csv"), "utf-8", ";")
    wz2 = MappingWizard(w, pre, "stock")
    wz2.load_file()
    check("імовірний рядок заголовка визначено (3)", wz2.hrow.value() == 3 and wz2.hcnt.value() == 1)
    wz2.hrow.setValue(1)
    check("ручна зміна рядка заголовка перебудовує колонки (рядок 1 — лише «Звіт» → помилки)", len(wz2.cols) == 1 and wz2.errors)
    wz2.hrow.setValue(3)
    check("повернення рядка 3 відновлює підказку", len(wz2.assign) == 2 and not wz2.errors)
    # через головне вікно
    w.open_wizard = MainWindow.open_wizard.__get__(w)
    w._fill_formats()
    check("збережений профіль з'являється у списку «Формат даних»", w.format_box.findData("gui_erp") >= 0)

    # ------------------------------------------------------------------ скріншоти для ручного огляду (необов'язково)
    shots = os.environ.get("FOILCAST_GUI_SHOTS")
    if shots:
        os.makedirs(shots, exist_ok=True)
        d2.show()
        d2.resize(1180, 760)
        dlg.show()
        wz.resize(1100, 760)
        for name, widget in (("main", w), ("data_entry", d), ("data_entry_orders", d2), ("template", dlg), ("wizard", wz)):
            widget.show()
            app.processEvents()
            widget.grab().save(os.path.join(shots, name + ".png"))
        d2.tabs.setCurrentIndex(3)
        app.processEvents()
        d2.grab().save(os.path.join(shots, "data_entry_orders.png"))
        wz.stack.setCurrentIndex(1)
        app.processEvents()
        wz.grab().save(os.path.join(shots, "wizard.png"))

    for win in (w, w2, w3, w4):
        win.close()
    shutil.rmtree(tmp, ignore_errors=True)
    failed = [n for n, ok in RESULTS if not ok]
    print(f"\nРАЗОМ: {len(RESULTS) - len(failed)}/{len(RESULTS)} PASS (offscreen, синтетичні дані)")
    return 1 if failed else 0


def QModelIndex_(dialog, entity):
    return dialog.models[entity].index(0, 0)


if __name__ == "__main__":
    sys.exit(main())
