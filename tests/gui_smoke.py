"""Smoke-тест GUI (offscreen, СИНТЕТИЧНІ дані). Запуск: python tests/gui_smoke.py

Не замінює ручну перевірку на Windows: діалоги, перетягування мишею та вигляд не перевіряються.
"""
import datetime as dt
import openpyxl
import os
import shutil
import sys
import tempfile
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
# 1.20.1: offscreen-плагін Qt шукає шрифти в PySide6/lib/fonts (їх там немає) — на Windows беремо системні
if os.name == "nt" and os.path.isdir(os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")):
    os.environ.setdefault("QT_QPA_FONTDIR", os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"))
import warnings  # noqa: E402
warnings.filterwarnings("ignore", message="Print area cannot be set to Defined name")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()   # 1.20.1: вікно налаштувань читає settings.json з типовим purchase_forecast (як selftest)

from PySide6.QtCore import QTimer  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from foilcast.gui import prefs  # noqa: E402
from tests import synth  # noqa: E402

RESULTS = []


def check(name, cond, info=""):
    RESULTS.append((name, bool(cond)))
    print(("PASS " if cond else "FAIL ") + name + (f" — {info}" if info and not cond else ""))


def main():
    prefs.save = lambda data: True  # не писати ui_settings.json під час тесту
    tmp = tempfile.mkdtemp(prefix="foilcast_gui_")
    p = synth.make_all(os.path.join(tmp, "in"))
    empty_input = os.path.join(tmp, "empty_input")
    os.makedirs(empty_input)
    app = QApplication.instance() or QApplication(sys.argv)
    from foilcast.gui.main_window import MainWindow
    w = MainWindow(app)
    w.input_dir = lambda: empty_input
    w.ui["last_files"] = {}
    w.show()
    app.processEvents()
    check("4 картки файлів (+ «Заявки лаків» лише для «Обидва»)", list(w.cards) == ["zalyshky", "spysano", "dovidnyk", "zayavky",
                                                                    "zayavky_lak"] and w.cards["zayavky_lak"].isHidden())
    check("картка «Заявки та оплати» необов'язкова", not w.cards["zayavky"].required)
    check("роль файлів показана міткою, перемикача фільтра немає",
          w.cards["zalyshky"].role_tag.text() == "Обов'язковий"
          and w.cards["zayavky"].role_tag.text() == "Необов'язковий"
          and not hasattr(w, "only_active"))
    check("кнопка запуску вимкнена без файлів", not w.run_btn.isEnabled())
    w.assign_files([p["zalyshky"], p["spysano"], p["dovidnyk"]])
    app.processEvents()
    check("3 обов'язкові файли -> запуск доступний", w.run_btn.isEnabled())
    check("підказка: без «Заявки та оплати»", "без «Заявки та оплати»" in w.ready_lbl.text())
    ok = w.place_file("zayavky", p["zayavky"])
    check("place_file: Заявки в свою картку приймається мовчки", ok and w.cards["zayavky"].path == p["zayavky"])
    check("картка Заявок у стані ok", w.cards["zayavky"].property("state") == "ok")
    w.cards["zayavky"].set_path("")
    w.assign_files(list(p.values()))
    check("assign_files: 4 ролі розпізнано", all(c.path for c in w.cards.values() if not c.isHidden()))
    w.cards["spysano"].set_path("")
    check("без обов'язкового файла запуск вимкнено", not w.run_btn.isEnabled())
    w.cards["spysano"].set_path(p["spysano"])
    w.out_lbl.setText(os.path.join(tmp, "out"))

    w.ui["auto_update_zayavky"] = False     # старі перевірки — на файлі як є (синтетика старого формату)
    w.ui["precheck_always"] = True          # старі перевірки вікна «Перевір перед формуванням»; метрика 1.33.0 — в кінці

    def schedule_preflight_choice(prefix, before_click=None):
        state = {"found": False, "text": "", "details": "", "default": "", "attempts": 0}

        def choose():
            state["attempts"] += 1
            dialog = app.activeModalWidget()
            if isinstance(dialog, QMessageBox) and dialog.windowTitle() == "Оновити файл заявок?":
                state["update_offer"] = True
                nb = next((b for b in dialog.buttons() if b.text().startswith("Ні, сформувати")), None)
                (nb or dialog).click() if nb else dialog.reject()
                QTimer.singleShot(20, choose)
                return
            if dialog is not None and dialog.windowTitle() == "Перевір перед формуванням":
                state["found"] = True
                state["text"] = dialog.info.text()
                state["details"] = dialog.details_text()
                state["default"] = next((b.text() for b in (dialog.back_btn, dialog.go_btn) if b.isDefault()), "")
                state["groups"] = [dialog.tree.topLevelItem(i).text(0) for i in range(dialog.tree.topLevelItemCount())]
                button = next((b for b in (dialog.back_btn, dialog.go_btn, dialog.open_btn)
                               if b.text().startswith(prefix)), None)
                if button:
                    if before_click:
                        before_click()
                    button.click()
                    return
                dialog.reject()
                return
            if state["attempts"] >= 250:
                return
            QTimer.singleShot(20, choose)

        QTimer.singleShot(0, choose)
        return state

    cancelled_preflight = schedule_preflight_choice("Повернутися до файлів")
    w.start()
    check("перед запуском показано файли, дати й контрольні підсумки",
          cancelled_preflight["found"] and "контрольні підсумки" in cancelled_preflight["text"]
          and "дані станом на" in cancelled_preflight["text"]
          and "Звіт включає лише позиції із залишком, списанням або заявкою."
          in cancelled_preflight["text"], cancelled_preflight["text"])
    check("критичні зауваження вимагають явного підтвердження",
          "валюта файла" in cancelled_preflight["details"]
          and " → " in cancelled_preflight["details"] and "ZCurrencyMismatch" not in cancelled_preflight["details"]
          and [g.split(" (")[0] for g in cancelled_preflight.get("groups", [])] == ["Треба виправити", "Варто перевірити",
                                                                                     "Для інформації"]
          and cancelled_preflight["default"] == "Повернутися до файлів", cancelled_preflight["details"])
    check("«Повернутися до файлів» скасовує формування", w.thread is None)

    changed_source = os.path.join(tmp, "changed_during_confirmation.xlsx")
    shutil.copy(p["zalyshky"], changed_source)
    w.cards["zalyshky"].set_path(changed_source)
    def touch_source():
        stamp = time.time() + 5
        os.utime(changed_source, (stamp, stamp))
    changed_preflight = schedule_preflight_choice(
        "Продовжити попри зауваження", before_click=touch_source)
    w.start()
    check("зміна файла під час підтвердження блокує запуск",
          changed_preflight["found"] and w.thread is None and "змінився після перевірки" in w.banner.text.text())

    w.cards["zalyshky"].set_path(p["zalyshky"])
    accepted_preflight = schedule_preflight_choice("Продовжити попри зауваження")
    w.start()
    check("явне підтвердження дозволяє продовжити", accepted_preflight["found"] and w.thread is not None)
    check("фільтр активних позицій завжди застосований у GUI",
          w.worker is not None and w.worker.overrides.get("only_with_activity") is True)
    t0 = time.time()
    while w.thread is not None and time.time() - t0 < 120:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    check("обробка завершилась (worker/thread прибрано)", w.thread is None and w.worker is None)
    check("результат створено", bool(w.last_output) and os.path.isfile(w.last_output))
    check("1.23.0: кнопка «План оплат: фольга + лаки» показана, файл існує",
          w.plan_btn.isVisible() and bool(w.last_plan) and os.path.isfile(w.last_plan), str(w.last_plan))
    check("картка результату показана", w.result_card.isVisible())
    check("лічильник партій заповнено", w.st_batches.value.text() == "7")
    check("кнопки знову доступні", w.run_btn.isEnabled() and w.multi_btn.isEnabled())
    check("C2: рядок «З попереднього звіту» у картці результату", bool(w.changes_lbl.text()))
    dlg = w.show_history()
    app.processEvents()
    from foilcast.engine import VERSION
    txt = dlg.findChild(type(w.log_view)).toPlainText()
    check("«Історія версій»: вікно з поточною версією і датою релізу",
          txt.startswith(f"Версія {VERSION} — реліз ") and f"Версія {VERSION}" in txt)
    dlg.close()
    # --- 1.9.0: A1–A8 ---
    from PySide6.QtWidgets import QFileDialog
    from foilcast.gui import extras
    from foilcast.engine import settings as S
    check("A8: іконка вікна є", not w.windowIcon().isNull())
    check("A7: кнопки «?» є на картках, параметрах і плитках", len(w.findChildren(extras.HelpButton)) >= 10)
    k = w.k_overdue.value.text()
    check("A6: плитки головних цифр заповнені після обробки",
          k != "—" and w.k_orders.value.text() != "—" and w.k_deficit.value.text() != "—", )
    check("A6: «Оплатити протерміновано» = 1000+800+900+1800+3000 (1.16.0: залишок 90002 = оплата 60% 01.09 + 60 "
          "= 31.10) = 7 500 $ (синтетика)", k == "7 500 $", k)
    inp = os.path.join(tmp, "input")
    os.makedirs(inp)
    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        shutil.copy(p[sid], os.path.join(inp, f"{sid}.xlsx"))
    open(os.path.join(inp, "~$lock.xlsx"), "w").close()
    for c in w.cards.values():
        c.set_path("")
    w.input_dir = lambda: inp
    ok = w.load_from_input(announce=True)
    check("A1: з папки input підставлено 4 файли", ok and all(c.path for c in w.cards.values() if not c.isHidden()))
    check("A1: банер показує автоматично вибрані файли й перевірку перед запуском",
          w.banner.action.text() == "Перевірити й сформувати"
          and not w.banner.action.isHidden() and "Вибрано у папці input" in w.banner.text.text(), )
    w.run_precheck()
    zc = w.cards["zayavky"].check.text()
    check("A5: перевірка перед запуском — Залишки «✔ 2 позицій…»", w.cards["zalyshky"].check.text().startswith("✔ 2 поз"),
          )
    check("A5: Заявки — партії і ⚠ зауваження (дати, формули)", "партій" in zc and "⚠" in zc, )
    check("A5: підказка біля «Сформувати» про зауваження", "зауважень у файлах" in w.ready_lbl.text())
    # A2: запам'ятовування
    w.ui["last_files"] = {"zalyshky": p["zalyshky"], "spysano": p["spysano"], "dovidnyk": p["dovidnyk"]}
    for c in w.cards.values():
        c.set_path("")
    w.input_dir = lambda: os.path.join(tmp, "немає")
    w.startup_files()
    check("A2: файли минулого запуску підставлено", w.cards["zalyshky"].path == p["zalyshky"]
          and not w.cards["zayavky"].path and w.banner.action.text() == "Сформувати")
    # A3: налаштування
    tj = os.path.join(tmp, "settings_test.json")
    shutil.copy(os.environ["FOILCAST_SETTINGS_PATH"], tj)
    real_save = S.save_user
    extras.S.save_user = lambda v, _p=None: real_save(v, tj)
    dlg = extras.SettingsDialog(w)
    dlg.editors[("lead_times", "production_days")].setValue(45)
    for i, v in enumerate((40, 60, 0)):
        dlg.editors[("purchase_forecast", "shares", i)].setValue(v)
    dlg.save()
    import json
    sj = json.load(open(tj, encoding="utf-8"))
    check("A3: «Зберегти» записує зміни в settings.json", sj["lead_times"]["production_days"] == 45
          and sj["purchase_forecast"]["shares"] == [40.0, 60.0, 0.0])
    dlg2 = extras.SettingsDialog(w)
    check("1.15.0: у «Налаштуваннях» — «Оплата залишку після відправлення з порту» = 20",
          dlg2.editors[("lead_times", "rest_after_port_days")].value() == 20)
    dlg2.editors[("purchase_forecast", "shares", 0)].setValue(50)
    check("A3: сума часток ≠ 100 — підсвічено", "має бути 100" in dlg2.sum_lbl.text())
    dlg2.reset()
    check("1.22.0: «Налаштування» — «Націнка Intermediary, %» = 5", ("markup", "default_pct") in dlg2.editors
          and abs(dlg2.editors[("markup", "default_pct")].value() - 5) < 1e-9)
    check("A3: «Повернути типові» — 50 / 20/60/20", dlg2.editors[("lead_times", "production_days")].value() == 50
          and dlg2.editors[("purchase_forecast", "shares", 1)].value() == 60)
    dlg2.reject()
    # 1.17.0 етап 2: метод прогнозу — вибір зі списку, залежні поля, збереження
    dlg4 = extras.SettingsDialog(w)
    m_ed = dlg4.editors[("purchase_forecast", "method")]
    check("1.17.0: «Метод прогнозу» — список із 3 методів, типово «Середнє…»",
          m_ed.count() == 3 and m_ed.value() == "avg" and m_ed.currentText().startswith("Середнє"))
    check("1.17.0: для «Середнє» поля минулого року неактивні",
          not dlg4.editors[("purchase_forecast", "ly_years")].isEnabled()
          and not dlg4.editors[("purchase_forecast", "season_window")].isEnabled())
    m_ed.setValue("ly_season")
    app.processEvents()
    check("1.17.0: «Сезон минулого року» — поля активні, фактор тиражу неактивний (вимкнено), пояснення під списком",
          dlg4.editors[("purchase_forecast", "season_window")].isEnabled()
          and dlg4.editors[("purchase_forecast", "trend", "months")].isEnabled()
          and dlg4.editors[("purchase_forecast", "avg_months")].isEnabled()
          and not dlg4.editors[("purchase_forecast", "outlier_cap", "factor")].isEnabled()
          and "сусідніми" in dlg4.method_lbl.text())
    dlg4.save()
    sj4 = json.load(open(tj, encoding="utf-8"))
    check("1.17.0: «Зберегти» записує method = ly_season і перемикачі як true/false",
          sj4["purchase_forecast"]["method"] == "ly_season"
          and sj4["purchase_forecast"]["trend"]["enabled"] is True
          and sj4["purchase_forecast"]["outlier_cap"]["enabled"] is False)
    dlg6 = extras.SettingsDialog(w)
    sdb = dlg6.editors[("purchase_forecast", "stock_days_basis")]
    setting_order = list(dlg6.editors)
    position = setting_order.index
    check("налаштування розташовані за порядком: метод → параметри прогнозу → закупівля → страховий запас",
          position(("purchase_forecast", "method")) < position(("purchase_forecast", "avg_months"))
          < position(("purchase_forecast", "season_window"))
          < position(("purchase_forecast", "horizon_months"))
          < position(("purchase_forecast", "review_months"))
          < position(("purchase_forecast", "safety_months"))
          < position(("purchase_forecast", "safety_basis"))
          < position(("purchase_forecast", "stock_days_basis"))
          < position(("purchase_forecast", "show_legacy_stock_days")))
    check("1.17.0 етап 3: «Запасу вистачить, днів рахувати» — типово «За прогнозом уперед», є «За середнім (як 1.16)»",
          sdb.value() == "forecast" and sdb.count() == 2 and sdb.currentText().startswith("За прогнозом")
          and dlg6.editors[("purchase_forecast", "safety_basis")].value() == "avg"
          and dlg6.editors[("purchase_forecast", "show_legacy_stock_days")].value() is True)
    legacy_days = dlg6.editors[("purchase_forecast", "show_legacy_stock_days")]
    sdb.setValue("history")
    app.processEvents()
    check("додаткові дні за середнім неактивні, коли обрано історичний спосіб",
          not legacy_days.isEnabled())
    sdb.setValue("forecast")
    safety_months = dlg6.editors[("purchase_forecast", "safety_months")]
    safety_basis = dlg6.editors[("purchase_forecast", "safety_basis")]
    safety_months.setValue(0)
    app.processEvents()
    check("база страхового запасу неактивна, коли страховий запас нульовий",
          not safety_basis.isEnabled())
    safety_months.setValue(1)
    app.processEvents()
    check("база страхового запасу знову активна при ненульовому запасі",
          safety_basis.isEnabled())
    check("1.18.0 Ф3: «Одна заявка — на скільки місяців наперед» — типово 2, межі 1–6",
          dlg6.editors[("purchase_forecast", "review_months")].value() == 2
          and dlg6.editors[("purchase_forecast", "review_months")].maximum() == 6)
    lv6 = dlg6.editors[("purchase_forecast", "level")]
    check("1.17.0 етап 5: «Прогноз закупівель рахувати» — типово «Для кожного коду окремо», є «За специфікацією»",
          lv6.value() == "code" and lv6.count() == 2 and lv6.currentText().startswith("Для кожного коду"))
    bte = dlg6.editors[("purchase_forecast", "backtest", "enabled")]
    btm = dlg6.editors[("purchase_forecast", "backtest", "months")]
    check("1.17.0 етап 6: «Перевіряти точність методів» = Так, «місяців» = 3; вимкнути — поле місяців неактивне",
          bte.value() is True and btm.value() == 3 and btm.isEnabled())
    bte.setValue(False)
    app.processEvents()
    check("1.17.0 етап 6: перевірку вимкнено — «Перевірка точності: місяців» неактивне", not btm.isEnabled())
    dlg6.reject()
    dlg5 = extras.SettingsDialog(w)
    dlg5.reset()
    check("1.17.0: «Повернути типові» — метод «Середнє»", dlg5.editors[("purchase_forecast", "method")].value() == "avg")
    dlg5.reject()
    extras.S.save_user = real_save
    # 1.20.1: вікно «Попередження…» — перелік, галочки, збереження (без запису в settings.json пакета)
    from foilcast.engine import problem_info as _PI
    saved_vis = {}
    real_vis = extras.S.save_problems_visibility
    extras.S.save_problems_visibility = lambda v, _p=None: saved_vis.update(v) or "test"
    try:
        pd = extras.ProblemsDialog(w)
        n_rows = pd.table.rowCount()
        check("1.20.1: «Попередження…» — у таблиці всі коди з каталогу, усі галочки типово ввімкнені",
              n_rows == len(_PI.catalog()) and n_rows > 30
              and all(pd.values()[k] == {"app": True, "file": True} for k in pd.kinds), str(n_rows))
        i_ = pd.kinds.index("ZLeadByFolder")
        pd._info_file_only()
        check("1.20.1: «Інфо — лише у файлі» знімає «У програмі» для ⚪ і лишає «У файлі»",
              pd.values()["ZLeadByFolder"] == {"app": False, "file": True}
              and pd.values()["ZBadCurrency"] == {"app": True, "file": True})
        pd.save()
        check("1.20.1: «Зберегти» передає значення галочок", saved_vis.get("ZLeadByFolder") == {"app": False, "file": True}
              and len(saved_vis) == n_rows and i_ >= 0)
        pd2 = extras.ProblemsDialog(w)
        pd2._set_all(False)
        check("1.20.1: «Показувати всі» / зняття всіх — галочки змінюються",
              all(v == {"app": False, "file": False} for v in pd2.values().values()))
        pd2.reject()
    finally:
        extras.S.save_problems_visibility = real_vis
    # A4: оновити файл заявок
    w.cards["zayavky"].set_path(p["zayavky"])
    dst = os.path.join(tmp, "zay_new.xlsx")
    orig = QFileDialog.getSaveFileName
    QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (dst, "Excel (*.xlsx)"))
    try:
        w.update_zayavky_file()
    finally:
        QFileDialog.getSaveFileName = orig
    check("A4: «Оновити файл заявок» створив новий файл і підставив його", os.path.isfile(dst)
          and w.cards["zayavky"].path == os.path.normpath(dst))
    import openpyxl
    nwb = openpyxl.load_workbook(dst)
    from foilcast.engine import zayavky_file as _zf
    check("A4: у новому файлі є «Постачальник» і лист «Постачальники» (розкладка 1.20.0)",
          "Постачальники" in nwb.sheetnames
          and nwb.active[f"{_zf.L['V']}2"].value == "Постачальник"
          and nwb.active[f"{_zf.L['N']}2"].value == "Дата відправлення з порту (фактична)"
          and nwb.active[f"{_zf.L['pl_fact']}2"].value == "Фактична дата прибуття в Польщу",
          f"{nwb.active[_zf.L['V'] + '2'].value} / {nwb.active[_zf.L['N'] + '2'].value}")
    # 1.21.0: Матеріал «Лаки» — потрібні лише Довідник і Заявки; Залишки / Списано сховано
    saved_paths = {k: c.path for k, c in w.cards.items()}
    w.set_profile("lak")
    app.processEvents()
    check("1.21.0: «Лаки» — картки Залишки / Списано сховано, обов'язкові Довідник і Заявки",
          w.cards["zalyshky"].isHidden() and w.cards["spysano"].isHidden()
          and set(w.req()) == {"dovidnyk", "zayavky"} and w.cards["zayavky"].required
          and w.paths()["zalyshky"] == "")
    check("1.21.0: «Лаки» — з Довідником і Заявками запуск доступний",
          (not w.cards["dovidnyk"].path or not w.cards["zayavky"].path) or w.run_btn.isEnabled())
    w.set_profile("foil")
    app.processEvents()
    check("1.21.0: «Фольга» — картки знову видно, Залишки обов'язкові",
          not w.cards["zalyshky"].isHidden() and w.cards["zalyshky"].required
          and {k: c.path for k, c in w.cards.items()} == saved_paths)

    # --- 1.12.0: D1–D3 у вікні ---
    from foilcast.engine import reference
    real_create = reference.create
    ref_tmp = os.path.join(tmp, "ref")
    reference.create = lambda paths, key_path=None, **kw: real_create(paths, ref_tmp, key_path=key_path)
    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        w.cards[sid].set_path(p[sid])
    msg = w.create_reference()
    reference.create = real_create
    check("D3: «Створити еталон з поточних файлів» (з вікна)", msg.startswith("✔ Еталон створено")
          and os.path.isfile(os.path.join(ref_tmp, "digest.json")), msg)
    dlg3 = extras.SettingsDialog(w)
    check("D3: у «Налаштуваннях» — кнопки еталона", dlg3.ref_make.text().startswith("Створити еталон"))
    dlg3.reject()
    w.run_precheck()
    check("D1: у журналі — дата звіту з залишків", "Дата звіту: 10.11.2026" in w.log_view.toPlainText())

    # --- 1.31.0: «Обидва» — звіт фольги, звіт лаків і спільний план оплат за один запуск ---
    from foilcast.engine import zayavky_file as zf
    lw = openpyxl.Workbook()
    la = lw.active
    la.title = zf.SHEET
    la.append(["З"])
    la.append([c[1] for c in zf.LAK_COLS])
    la.append([dict(A=dt.datetime(2026, 10, 1), B=90001, C="Лак", D=100, F=900).get(c[0]) for c in zf.LAK_COLS])
    lsrc = os.path.join(tmp, "lak_src.xlsx")
    lw.save(lsrc)
    lak_file = os.path.join(tmp, "lak.xlsx")
    zf.build(lsrc, lak_file, 10, profile="lak")
    w.set_profile("both")
    check("1.31.0: «Обидва» — картка «Заявки лаків» видима й обов'язкова",
          not w.cards["zayavky_lak"].isHidden() and w.cards["zayavky_lak"].required
          and w.cards["zayavky"].title == "Заявки фольги")
    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        w.cards[sid].set_path(p[sid])
    w.cards["zayavky_lak"].set_path("")
    w.assign_files([lak_file])
    check("1.31.0: файл лаків розпізнано в «Заявки лаків»", w.cards["zayavky_lak"].path == os.path.normpath(lak_file),
          w.cards["zayavky_lak"].path)
    both = schedule_preflight_choice("Продовжити")
    w.start()
    t0 = time.time()
    while w.thread is not None and time.time() - t0 < 180:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    check("1.31.0: «Обидва» — два звіти, кнопка «Звіт лаків», підсумок «Готово (Фольга)… Готово (Лаки)…»",
          both["found"] and w.last_lak_output and os.path.isfile(w.last_lak_output) and w.lak_btn.isVisibleTo(w)
          and "Готово (Фольга):" in w.summary_lbl.text() and "Готово (Лаки):" in w.summary_lbl.text(),
          w.summary_lbl.text())
    check("1.31.0: після формування — кнопки «Відкрити звіт», «План оплат», «Проблеми»",
          w.open_btn.text() == "Відкрити звіт" and w.plan_btn.text() == "План оплат"
          and w.problems_btn.text() == "Проблеми" and bool(w.last_plan))
    check("1.31.0: велика кнопка «Сформувати звіт»", w.run_btn.text() == "Сформувати звіт" and "min-height: 44px" in w.run_btn.styleSheet())
    dlg4 = extras.SettingsDialog(w)
    from PySide6.QtWidgets import QTabWidget
    tw = dlg4.findChild(QTabWidget)
    check("1.31.0: налаштування — вкладки «Основне» і «Розширене»",
          tw is not None and [tw.tabText(i) for i in range(tw.count())] == ["Основне", "Розширене"])
    dlg4.reject()
    w.set_profile("foil")

    # --- 1.33.0: метрика «від відкриття до плану оплат — не більше 3 дій» (запуск → «Сформувати звіт» → «План оплат») ---
    seen = {"dialogs": []}

    def watch():
        d_ = app.activeModalWidget()
        if d_ is not None:
            seen["dialogs"].append(d_.windowTitle())
            d_.reject()
        if w.thread is not None or not seen.get("started"):
            QTimer.singleShot(20, watch)

    w.ui["precheck_always"] = False
    w.ui["auto_update_zayavky"] = True
    w.set_profile("foil")
    import shutil as _sh
    z_copy = os.path.join(tmp, "metric_zayavky.xlsx")
    _sh.copy(p["zayavky"], z_copy)
    w.assign_files([v for k_, v in p.items() if k_ != "zayavky"] + [z_copy])
    w.out_lbl.setText(os.path.join(tmp, "out_metric"))
    # синтетичні файли мають критичне «дати розходяться» (системна дата пізніша) — імітуємо чисті файли:
    # прибираємо рівень 1 з результату перевірки (інші рівні лишаються)
    _orig_pre = w.run_precheck

    def _clean_pre(*a, **k):
        r_ = _orig_pre(*a, **k)
        for res_ in (w.precheck_result or {}).values():
            if isinstance(res_, dict):
                (res_.get("severity") or {}).pop(1, None)
                res_["items"] = [i_ for i_ in res_.get("items", []) if i_.get("level") != 1]
                res_.pop("error", None)
        return r_
    w.run_precheck = _clean_pre
    QTimer.singleShot(0, watch)
    w.start()
    seen["started"] = True
    t0 = time.time()
    while w.thread is not None and time.time() - t0 < 180:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    check("1.33.0: «Сформувати звіт» без жодного вікна-запитання (критичних зауважень немає) → звіт готовий",
          not seen["dialogs"] and w.last_output and os.path.isfile(w.last_output), str(seen["dialogs"]))
    from foilcast.engine import zayavky_file as _zf
    check("1.33.0: файл заявок старого формату оновлено без запитання, копія в «Резервні копії»",
          _zf.needs_update(z_copy) is None and os.path.isdir(os.path.join(tmp, "Резервні копії"))
          and any(f_.startswith("metric_zayavky") for f_ in os.listdir(os.path.join(tmp, "Резервні копії"))))
    check("1.33.0: кнопка «План оплат» видима одразу після формування (3-тя дія)", w.plan_btn.isVisibleTo(w))
    w.run_precheck = _orig_pre
    # --- 1.33.1: «Новий файл заявок…» — порожній файл для нового користувача ---
    from PySide6.QtWidgets import QFileDialog as _FD
    from foilcast.engine import zayavky_file as _zf2
    new_path = os.path.join(tmp, "новий_файл_заявок.xlsx")
    _real_save = _FD.getSaveFileName
    _FD.getSaveFileName = staticmethod(lambda *a, **k: (new_path, ""))
    try:
        w.set_profile("foil")
        w.cards["zayavky"].set_path("")
        got = w.new_zayavky_file()
    finally:
        _FD.getSaveFileName = _real_save
    check("1.33.1: «Новий файл заявок…» — файл створено, підставлено в картку, формат актуальний",
          got == new_path and os.path.isfile(new_path) and w.cards["zayavky"].path == new_path
          and _zf2.needs_update(new_path) is None and w.new_btn.text().startswith("Новий файл заявок"))

    # --- 1.33.2: вікно перевірки показує повний текст (перенос по словах), а не обрізане «…» ---
    from foilcast.gui.precheck_dialog import PrecheckDialog as _PD
    long_what = "Заявки: суми частин без суми замовлення — не в плані оплат; внесіть суму замовлення або очистіть суми частин"
    pd_ = _PD("тест", [{"group": "Треба виправити", "level": 1, "what": long_what, "where": "файл «заявки та оплати 4.xlsx», аркуш «Зведена таблиця по заявкам», рядок 3",
                        "todo": "Внесіть «Сума по замовленню».", "text": "x", "path": None, "sheet": None, "row": 3}], w, critical=1)
    pd_.resize(900, 420)
    pd_.show()
    app.processEvents()
    leaf_ = pd_.tree.topLevelItem(0).child(0)
    lb_ = pd_.tree.itemWidget(leaf_, 0)
    check("1.33.2: вікно перевірки — повний текст у колонці «Що сталося» (QLabel із переносом, без обрізання)",
          lb_ is not None and lb_.text() == long_what and lb_.wordWrap() and leaf_.sizeHint(0).height() > 30,
          str(leaf_.sizeHint(0)))
    pd_.close()

    # --- 1.33.3: вбудована самоперевірка (--selftest): головне вікно, 5 карток (регресія: «карток: 5» = FAIL у 1.33.2) ---
    from foilcast.engine import selfcheck
    selfcheck.RESULTS.clear()
    rc_ = selfcheck.main([])
    win_ = [x for x in selfcheck.RESULTS if x[1].startswith("Головне вікно")]
    check("1.33.3: --selftest — «Головне вікно (offscreen)» PASS із 5 картками, код 0, без FAIL",
          rc_ == 0 and win_ and win_[0][0] == "PASS" and "zayavky_lak" in win_[0][2]
          and not [x for x in selfcheck.RESULTS if x[0] == "FAIL"], str(selfcheck.RESULTS[-3:]))

    w.set_scale(125)
    check("масштаб 125 %", w.ui["scale"] == 125)
    w.close()
    n_fail = sum(1 for _, ok in RESULTS if not ok)
    print(f"\nРАЗОМ: {len(RESULTS) - n_fail}/{len(RESULTS)} PASS (offscreen, синтетичні дані)")
    return 1 if n_fail else 0


if __name__ == "__main__":
    sys.exit(main())
