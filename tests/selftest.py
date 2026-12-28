"""Самоперевірка engine на СИНТЕТИЧНИХ даних (без GUI). Запуск: python tests/selftest.py

Перевіряє: автовизначення 4 ролей, правила партій 1.5.1 («У виробництві» / «Склад постачальника» /
«У дорозі»), одну партію в рядку позиції, кілька партій — підсумок + згорнуті рядки, сумісність без 4-го файла,
старі назви колонок (файл 1.4.0).
"""
import re
import datetime as dt
import os
import shutil
import zipfile
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SETTINGS_FULL = os.path.join(ROOT, "tests", "fixtures", "settings_full.json")     # 6.0: повний зліпок налаштувань для перевірок (settings.json пакета — мінімальний)
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

import warnings  # noqa: E402
import openpyxl  # noqa: E402
warnings.filterwarnings("ignore", message="Print area cannot be set")

from foilcast.engine import run_processing, ProcessingError  # noqa: E402
from foilcast.engine.detect import detect_role, validate_role, assign_roles  # noqa: E402
from tests import synth  # noqa: E402

RESULTS = []


def ZC(ref):
    """Клітинка файла заявок за «старою» літерою колонки (формат до 1.19.0) -> фактична адреса у форматі 1.19.0."""
    from foilcast.engine import zayavky_file as _zf
    m = re.match(r"([A-W])(\d+)$", ref)
    return _zf.L[m.group(1)] + m.group(2)


def check(name, cond, info=""):
    RESULTS.append((name, bool(cond), info))
    print(("PASS " if cond else "FAIL ") + name + (f" — {info}" if info and not cond else ""))


ZNAMES = ["Дата заявки", "Орієнтовна дата виготовлення", "Орієнтовна дата поставки", "К-сть по заявці",
          "У виробництві", "Склад постачальника", "У дорозі (пливе)", "У дорозі (їде Європою)",
          "Планова дата поставки в Європу", "Всього", "Загальна вартість (факт / план) (Intermediary - виробник), $",
          "Неоплачено (Intermediary - виробник), $", "1-ша частина (Intermediary - виробник), $", "Планова дата оплати 1-ї частини",
          "Планова дата оплати 2-ї частини", "2-га частина (Intermediary - виробник), $", "Дата завершальної оплати (планова)",
          "Завершальна оплата (Intermediary - виробник), $"]
ZNAMES = ZNAMES + ["Націнка (COMPANY - Intermediary): " + t_[:-3].replace(" (Intermediary - виробник)", "") + ", $"
                   for t_ in ZNAMES if "(Intermediary - виробник)" in t_]



def find_cols(ws):
    """Назва колонки (рядок 2, або рядок 1 для об'єднаних заголовків) -> номер колонки (перша з однаковою)."""
    out = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(2, c).value or ws.cell(1, c).value
        if name and name not in out:
            out[name] = c
    return out


def rows_of(ws, code):
    """(рядок позиції, [рядки партій]) — партії курсивом."""
    item, batches = None, []
    for r in range(4, ws.max_row + 1):
        if str(ws.cell(r, 2).value) == str(code):
            if ws.cell(r, 2).font.i:
                batches.append(r)
            elif item is None:
                item = r
    return item, batches


def main():
    tmp = tempfile.mkdtemp(prefix="foilcast_selftest_")
    p = synth.make_all(os.path.join(tmp, "in"))
    out = os.path.join(tmp, "out")

    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        check(f"detect_role {sid}", detect_role(p[sid])[0] == sid, str(detect_role(p[sid])))
    check("validate_role mismatch (Заявки у картці Довідника)",
          validate_role(p["zayavky"], "dovidnyk")["status"] == "mismatch")
    roles, rest = assign_roles(list(p.values()))
    check("assign_roles 4 файли", set(roles) == {"zalyshky", "spysano", "dovidnyk", "zayavky"} and not rest)

    res3 = run_processing({k: p[k] for k in ("zalyshky", "spysano", "dovidnyk")}, out)
    ws3 = openpyxl.load_workbook(res3["output_path"])["Зведення"]
    check("без Заявок: немає блоку «Заявки та оплати»",
          all(ws3.cell(1, c).value != "Заявки та оплати" for c in range(1, ws3.max_column + 1)))

    res = run_processing(p, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wb = openpyxl.load_workbook(res["output_path"])
    ws = wb["Зведення"]
    summary_path = os.path.splitext(res["output_path"])[0] + "_Зведення.xlsx"
    compact_wb = openpyxl.load_workbook(summary_path)
    compact_ws = compact_wb["Зведення"]
    compact_cols = find_cols(compact_ws)
    hidden_titles = {ws.cell(2, c).value or ws.cell(1, c).value
                     for c in range(1, ws.max_column + 1)
                     if ws.column_dimensions[openpyxl.utils.get_column_letter(c)].hidden}
    excluded_summary = {"Дата заявки", "Орієнтовна дата виготовлення", "Орієнтовна дата поставки",
                        "Запасу вистачить, днів", "Статус", "Загальна вартість (факт / план) (Intermediary - виробник), $",
                        "Неоплачено (Intermediary - виробник), $", "1-ша частина (Intermediary - виробник), $", "Планова дата оплати 1-ї частини",
                        "Планова дата оплати 2-ї частини", "2-га частина (Intermediary - виробник), $",
                        "Дата завершальної оплати (планова)", "Завершальна оплата (Intermediary - виробник), $"}
    check("другий файл: тільки «Зведення», без прихованих і виключених колонок",
          compact_wb.sheetnames == ["Зведення"] and compact_wb.active.title == "Зведення"
          and "Всього" in compact_cols and not (excluded_summary | hidden_titles).intersection(compact_cols)
          and all(not dimension.hidden for dimension in compact_ws.column_dimensions.values())
          and compact_ws["B4"].value == ws["B4"].value
          and compact_ws.cell(3, compact_cols["Всього"]).value
          == f"=SUBTOTAL(9,{openpyxl.utils.get_column_letter(compact_cols['Всього'])}4:"
             f"{openpyxl.utils.get_column_letter(compact_cols['Всього'])}{compact_ws.max_row})")
    cols = find_cols(ws)
    Z = "Заявки та оплати"
    zt = [n for n in sorted(cols, key=cols.get) if n in ZNAMES]
    check("1.22.0: 23 колонки заявок (з «Всього»; «У дорозі» — пливе / їде Європою; 5 колонок націнки Intermediary)",
          len(zt) == 23 and sum(1 for t_ in zt if t_.startswith("Націнка (COMPANY - Intermediary)")) == 5, str(zt))
    check("немає «Прихід», «Кількість фактична», фактичних дат 20%/60%",
          not {"Прихід", "Кількість фактична, кг", "Дата оплати авансу", "Дата оплати 2-ої частини авансу",
               "Залишкова вартість без першого авансу"} & set(zt))
    check("«2-га частина (Intermediary - виробник), $» одразу після планової дати 60%",
          zt.index("2-га частина (Intermediary - виробник), $") == zt.index("Планова дата оплати 2-ї частини") + 1)
    # 1.8.0: порядок колонок як у файлі користувача
    order = [ws.cell(2, c).value or ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    exp_head = ["Группа ТМЦ", "Внутренний код ТМЦ", "Наименование", "Цена продажная", "Валюта продажной цены",
                "Дней с последнего прихода", "Дата последнего прихода", "Дней с последнего движения",
                "Дата последнего движения", "Дата заявки", "Орієнтовна дата виготовлення", "Орієнтовна дата поставки",
                "Ед.изм.", "Остаток на 10.11.2026 Кол-во", "Цена", "Стоимость", "Зарезервировано Кол-во", "Стоимость",
                "Свободный остаток Кол-во", "Стоимость", "К-сть по заявці", "У виробництві", "Склад постачальника",
                "У дорозі (пливе)", "Очікує транспорту для перевезення Європою", "У дорозі (їде Європою)", "Планова дата поставки в Європу",
                "Всього", "Запасу вистачить, днів", "Статус",
                "Загальна вартість (факт / план) (Intermediary - виробник), $",
                "Неоплачено (Intermediary - виробник), $", "1-ша частина (Intermediary - виробник), $", "Планова дата оплати 1-ї частини",
                "Планова дата оплати 2-ї частини", "2-га частина (Intermediary - виробник), $", "Дата завершальної оплати (планова)",
                "Завершальна оплата (Intermediary - виробник), $"]
    order_nomk = [t_ for t_ in order if not str(t_ or "").startswith("Націнка (COMPANY - Intermediary)")]
    check("1.15.1: порядок колонок = файл користувача + «Всього» і статус (без рекомендацій); 1.22.0 — без колонок "
          "націнки", order_nomk[:len(exp_head)] == exp_head, str(order_nomk[:len(exp_head)]))
    check("1.22.0: колонка націнки одразу після кожної грошової колонки",
          all(str(order[i_ + 1]).startswith("Націнка (COMPANY - Intermediary)") for i_, t_ in enumerate(order)
              if "(Intermediary - виробник)" in str(t_)))
    check("1.14.0: блоки «Заявки та оплати», «КОМПАНІЯ», «План оплат» є",
          ws["J1"].value == "Заявки та оплати" and ws["N1"].value == "КОМПАНІЯ"
          and "План оплат" in {ws.cell(1, c).value for c in range(1, ws.max_column + 1)})
    check("1.8.0: приховані O, P, R, T", all(ws.column_dimensions[c].hidden for c in "OPRT")
          and not ws.column_dimensions["N"].hidden)
    check("1.14.0: примітки до всіх заголовків", all((ws.cell(2, c).comment or ws.cell(1, c).comment)
                                                    for c in range(1, ws.max_column + 1) if ws.cell(2, c).value))
    lg_ = [ws.cell(1, c).value for c in range(1, ws.max_column + 1) if str(ws.cell(1, c).value or "").startswith("Легенда")]
    check("1.32.0: «Зведення» — легенда прогнозу вгорі; друк A4 альбомно; закріплені заголовки",
          bool(lg_) and "сірий курсив" in lg_[0].lower() and ws.page_setup.orientation == "landscape"
          and ws.page_setup.paperSize == 9 and ws.freeze_panes == "D3", str(lg_))
    check("є «Склад постачальника», «У виробництві», «У дорозі», «Неоплачено (Intermediary - виробник), $»",
          {"Склад постачальника", "У виробництві", "У дорозі (пливе)", "Неоплачено (Intermediary - виробник), $"} <= set(zt))
    check("1.15.1: у «Зведенні» немає «Рекомендована дія» і «Чому?»",
          not {"Рекомендована дія", "Чому?"} & set(order))
    check("1.15.1: у другому файлі «…_Зведення» теж немає «Рекомендована дія» і «Чому?»",
          not {"Рекомендована дія", "Чому?"} & set(compact_cols))
    col = lambda t: cols[t]
    val = lambda r, t: ws.cell(r, col(t)).value
    D = lambda y, m, d: dt.datetime(y, m, d)
    QTY = ("К-сть по заявці", "У виробництві", "Склад постачальника", "У дорозі (пливе)")
    nq = lambda r: sum(1 for t in QTY if val(r, t) is not None)

    # 90001: одна партія, аванс 20% оплачено -> «У виробництві»
    a, ab = rows_of(ws, 90001)
    check("90001: одна партія — без окремих рядків", a is not None and ab == [], str(ab))
    check("90001: «У виробництві» = 2000, кількість лише в 1 колонці", val(a, "У виробництві") == 2000 and nq(a) == 1)
    check("90001: оплачений аванс 20% — ні суми, ні планової дати",
          val(a, "1-ша частина (Intermediary - виробник), $") is None and val(a, "Планова дата оплати 1-ї частини") is None)
    check("90001: Планова дата 60% = Орієнтовна дата виготовлення 24.11.2026",
          val(a, "Планова дата оплати 2-ї частини") == D(2026, 11, 24))
    check("90001: 2-га частина 6000 (не оплачено)", val(a, "2-га частина (Intermediary - виробник), $") == 6000)
    check("90001: Неоплачено = 10000 − 2000 = 8000", val(a, "Неоплачено (Intermediary - виробник), $") == 8000)
    check("90001: залишки в тому ж рядку", val(a, "Дата заявки") == D(2026, 10, 2)
          and ws.cell(a, cols["Остаток на 10.11.2026 Кол-во"]).value == 100)

    # 90002: три партії — підсумок + згорнуті рядки
    b, bb = rows_of(ws, 90002)
    check("90002: 3 партії згорнуті під позицією", len(bb) == 3 and all(ws.row_dimensions[r].hidden for r in bb))
    check("90002: рівень outline партій = рівень позиції + 1",
          all(ws.row_dimensions[r].outline_level == ws.row_dimensions[b].outline_level + 1 for r in bb))
    b1, b2, b3 = bb
    check("партія 1: заявка 1000, 1-ша частина 1000, планова дата 20% = Дата заявки",
          val(b1, "К-сть по заявці") == 1000 and val(b1, "1-ша частина (Intermediary - виробник), $") == 1000
          and val(b1, "Планова дата оплати 1-ї частини") == D(2026, 10, 1))
    check("партія 2: аванс 60% -> «У дорозі» = 2900 (фактична), лише 1 колонка", val(b2, "У дорозі (пливе)") == 2900
          and nq(b2) == 1)
    check("партія 2: оплачені 20%/60% — сум і дат немає",
          all(val(b2, t) is None for t in ("1-ша частина (Intermediary - виробник), $", "Планова дата оплати 1-ї частини",
                                           "2-га частина (Intermediary - виробник), $", "Планова дата оплати 2-ї частини")))
    check("партія 2: залишок 20% відкритий — сума виводиться", val(b2, "Завершальна оплата (Intermediary - виробник), $") == 3000)
    check("партія 2: Неоплачено = факт 2900×5 − 3000 − 9000 = 2500", val(b2, "Неоплачено (Intermediary - виробник), $") == 2500)
    check("партія 3: виготовлено 30.10 ≤ сьогодні, 60% не оплачено -> «Склад постачальника» = 600",
          val(b3, "Склад постачальника") == 600 and nq(b3) == 1)
    L = openpyxl.utils.get_column_letter(col("У дорозі (пливе)"))
    check("підсумок позиції: SUBTOTAL по партіях", val(b, "У дорозі (пливе)") == f"=SUBTOTAL(9,{L}{b + 1}:{L}{b + 3})")
    check("підсумок позиції: Дата заявки — найраніша (01.07.2026)", val(b, "Дата заявки") == D(2026, 7, 1))
    check("підсумок позиції: Планова дата 20% — найраніша відкрита (01.10.2026)",
          val(b, "Планова дата оплати 1-ї частини") == D(2026, 10, 1))

    # 90003: залишок оплачено -> «У дорозі», оплат не видно; партія з «Прихід» виключена
    v, vb = rows_of(ws, 90003)
    check("90003: партія з «Прихід» виключена — лишилась одна партія", vb == [], str(vb))
    check("90003: «У дорозі» = 500 за майбутньої дати поставки", val(v, "У дорозі (пливе)") == 500 and nq(v) == 1)
    check("90003: залишок оплачено — жодної оплати не видно",
          all(val(v, t) is None for t in ("1-ша частина (Intermediary - виробник), $", "2-га частина (Intermediary - виробник), $",
                                          "Завершальна оплата (Intermediary - виробник), $", "Дата завершальної оплати (планова)",
                                          "Планова дата оплати 1-ї частини", "Планова дата оплати 2-ї частини")))
    check("90003: Неоплачено = 0", val(v, "Неоплачено (Intermediary - виробник), $") == 0)

    # 90004: 2 партії (заглушка + формула без кешу)
    g, gb = rows_of(ws, 90004)
    check("90004: дата-заглушка не виводиться", all(val(r, "Орієнтовна дата виготовлення") is None for r in gb))
    check("90004: формула без кешу -> 20% розраховано від загальної вартості (4500×20%)", val(gb[1], "1-ша частина (Intermediary - виробник), $") == 900)
    check("90004: Неоплачено = Загальна вартість (нічого не оплачено)", val(gb[1], "Неоплачено (Intermediary - виробник), $") == 4500)
    pr = res["problems"]
    check("Проблеми: ZDateStub", pr.get("ZDateStub", 0) >= 1, str(pr))
    check("Проблеми: NoFormulaCache = 2", pr.get("NoFormulaCache", 0) == 2, str(pr))
    check("Проблеми: ZMultiBatch = 2", pr.get("ZMultiBatch", 0) == 2, str(pr))
    check("Проблеми: ZArrived = 1", pr.get("ZArrived", 0) == 1, str(pr))
    check("Проблеми: без EmptyCode", "EmptyCode" not in pr, str(pr))
    check("без засобу «Прихід»: немає перевірки даних; умовне форматування — лише «Запасу вистачить, днів»",
          not ws.data_validations.dataValidation
          and [str(cf.sqref).split(":")[0].rstrip("0123456789") for cf in ws.conditional_formatting]
          == [openpyxl.utils.get_column_letter(cols["Запасу вистачить, днів"])])
    tot = ws.cell(3, col("У дорозі (пливе)")).value
    check("РАЗОМ: SUBTOTAL по «У дорозі»", isinstance(tot, str) and tot.startswith("=SUBTOTAL(9,"))
    cond = {r[0].value: r[1].value for r in wb["Умови_обробки"].iter_rows()}
    check("Умови_обробки: версія з датою релізу", "реліз" in str(cond.get("Програма")))

    # 1.6.0: дата виготовлення не виводиться, коли чекаємо прихід; заливка збірного рядка
    check("1.6.0: партія «У дорозі» — без «Орієнтовна дата виготовлення»",
          val(b2, "Орієнтовна дата виготовлення") is None and val(v, "Орієнтовна дата виготовлення") is None)
    check("1.6.0: збірний рядок (кілька партій) має заливку",
          ws.cell(b, 2).fill.fgColor.rgb.endswith("E4DFEC") and not ws.cell(a, 2).fill.fgColor.rgb.endswith("E4DFEC"))
    # 1.6.0: План оплат
    check("1.6.0: листи «План оплат» і «Оплати_список»", "План оплат" in wb.sheetnames and "Оплати_список" in wb.sheetnames)
    ds = wb["Оплати_список"]
    pays = [[c.value for c in r[:9]] for r in ds.iter_rows(min_row=2)]
    kinds = sorted((p[0], p[2], p[5]) for p in pays)
    exp = sorted([("1-ша частина", 90002, 1000), ("1-ша частина", 90004, 800), ("1-ша частина", 90004, 900),
                  ("2-га частина", 90002, 1800), ("2-га частина", 90001, 6000), ("Завершальна оплата", 90002, 3000),
                  ("Завершальна оплата", 90002, 600), ("Завершальна оплата", 90001, 2000), ("2-га частина", 90002, 3000),
                  ("Завершальна оплата", 90002, 1000), ("2-га частина", 90004, 2400), ("Завершальна оплата", 90004, 800),
                  ("2-га частина", 90004, 2700), ("Завершальна оплата", 90004, 900)])
    check("1.6.0: Оплати_список — лише неоплачені частини", kinds == sorted(exp), str(kinds))
    prio = ["Завершальна оплата", "2-га частина", "1-ша частина"]
    ksort = lambda p: (p[1] is None, p[1] or 0)
    check("1.32.0: Оплати_список: за датою (без дати — в кінці), у даті — за контейнером і видом",
          [k_ for k_ in pays] == sorted(pays, key=ksort) and all(p_[0] in prio for p_ in pays))
    pl = wb["План оплат"]
    dvs = {str(d.sqref): d.formula1 for d in pl.data_validations.dataValidation}
    # 1.32.0: етап 3 — план оплат «прострочено + 14 днів», «Кому платити», лист «Для бухгалтерії»
    from foilcast.engine.terms import ACCOUNTING_SHEET, PAY_TO
    from foilcast.engine.payplan import R_DAYS
    check("1.32.0: «План оплат» — за замовчуванням прострочено + 14 днів", pl.cell(R_DAYS, 2).value == 14,
          str(pl.cell(R_DAYS, 2).value))
    check("1.32.0: «План оплат» — колонка «Кому платити»",
          any(PAY_TO == c_.value for row_ in pl.iter_rows() for c_ in row_))
    acc = wb[ACCOUNTING_SHEET] if ACCOUNTING_SHEET in wb.sheetnames else None
    check("1.32.0: лист «Для бухгалтерії» — A4 альбомно, заголовок «Кому платити», рядки з датами",
          acc is not None and acc.page_setup.orientation == "landscape" and acc.page_setup.paperSize == 9
          and acc.cell(4, 3).value == PAY_TO and str(acc["A1"].value).startswith("ОПЛАТИ ДЛЯ БУХГАЛТЕРІЇ"),
          str(acc and acc["A1"].value))
    check("1.6.0: випадні списки режиму і виду оплат",
          "Протерміновані + оплати на N днів наперед" in dvs.get("B2", "")
          and "1-ша частина + Завершальна оплата" in dvs.get("B4", "") and dvs.get("B4", "").count(",") == 6, str(dvs))
    check("1.6.0: «Сьогодні» = TODAY()", pl["B7"].value == "=TODAY()")

    # 1.6.1
    check("1.6.1: заголовки у $ (без «євро»)", all("євро" not in t for t in zt) and "Загальна вартість (факт / план) (Intermediary - виробник), $" in zt)
    check("1.6.1: Загальна вартість = факт 2900 × 5 = 14500 (партія 2)", val(b2, "Загальна вартість (факт / план) (Intermediary - виробник), $") == 14500)
    pk = res["problems"]
    check("1.12.2: ZCalcMismatch лише для суми, що не відповідає правилам часток",
          pk.get("ZCalcMismatch") == 1, str(pk))
    check("1.6.1: ZNoAdvance (заявка 01.10 без авансу 43 дн.)", pk.get("ZNoAdvance") == 1, str(pk))
    check("1.6.1: ZDateOrder", pk.get("ZDateOrder") == 1, str(pk))
    check("1.6.1: прогноз поставки = max(виготовлення 30.10, сьогодні 13.11) + 60 = 12.01.2027",
          val(b3, "Орієнтовна дата поставки") == D(2027, 1, 12))
    check("1.6.1: прогноз сірим курсивом", ws.cell(b3, col("Орієнтовна дата поставки")).font.color.rgb.endswith("808080"))
    lst = [r for r in wb["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    check("1.6.1: Оплати_список — колонка «Прогноз»", wb["Оплати_список"].cell(1, 12).value == "Прогноз"
          and any(r[11] == "так" for r in lst))

    zal2 = os.path.join(tmp, "in", "zal_arrived.xlsx")
    zwb = openpyxl.load_workbook(p["zalyshky"])
    for r in (4, 5):
        zwb.active.cell(r, 5).value = dt.datetime(2026, 11, 5)
    zwb.save(zal2)
    resa = run_processing({**p, "zalyshky": zal2}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.6.1: ZMaybeArrived (прихід у Залишках 05.11 ≥ поставки 31.10 для партії «У дорозі»)",
          resa["problems"].get("ZMaybeArrived") == 1, str(resa["problems"]))

    # 1.6.2: формула з кешованим порожнім рядком (як зберігає Excel: t="str", <v></v>) — не NoFormulaCache.
    # Фікстура не залежить від того, як openpyxl записав порожній кеш (<v></v> з lxml, <v /> без lxml, або без <v>).
    import zipfile, re as _re
    fz = os.path.join(tmp, "in", "zay_cached_empty.xlsx")
    n_sub = 0
    with zipfile.ZipFile(p["zayavky"]) as zi, zipfile.ZipFile(fz, "w") as zo:
        for n in zi.namelist():
            data = zi.read(n)
            if n == "xl/worksheets/sheet1.xml":
                x, n_sub = _re.subn(
                    r'<c r="E10"((?:\s+(?!t=)[\w:]+="[^"]*")*)(?:\s+t="[^"]*")?\s*>\s*(<f>[^<]*</f>)'
                    r'\s*(?:<v\s*/>|<v>[^<]*</v>)?\s*</c>',
                    r'<c r="E10"\1 t="str">\2<v></v></c>', data.decode("utf-8"))
                data = x.encode("utf-8")
            zo.writestr(n, data)
    from foilcast.engine.readers import formula_cells
    fcs = formula_cells(fz, "Зведена таблиця по заявкам")
    check("1.6.2: фікстура підготовлена (E10 замінено)", n_sub == 1, f"замін: {n_sub}")
    check("1.6.2: кешований порожній рядок формули — не «без кешу»", (9, 4) not in fcs and (9, 6) in fcs,
          str(sorted(fcs)))

    # 1.7.0: частки авансу партії з колонок R:S:T вхідного файла
    import shutil, importlib.util
    spec = importlib.util.spec_from_file_location("bzf", os.path.join(ROOT, "tools", "build_zayavky_file.py"))
    bzf = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(bzf)
    shp = os.path.join(tmp, "in", "zay_shares_src.xlsx")
    swb = openpyxl.Workbook()
    sws = swb.active
    sws.title = bzf.SHEET
    sws.append(["Заявки"])
    sws.append([c[1] for c in bzf.LEGACY_COLS])
    D_ = dt.datetime
    # 90001: 40/60/0, план 1000 кг × 10 $, факт 900 кг, 20% (тут 40%) оплачено, 60% не оплачено
    sws.append([D_(2026, 10, 1), 90001, "Тест фольга А", 1000, None, 10000, None, D_(2026, 10, 5), None, None, None,
                None, 900, None, None, None, None, None, 40, 60, 0])
    # 90002: 30/50/30 — сума 110 -> ZShareSum
    sws.append([D_(2026, 10, 2), 90002, "Тест фольга Б", 100, None, 1000, None, None, None, None, None, None, None,
                None, None, None, None, None, 30, 50, 30])
    # 90003: 40/50/10, план 1000 × 10 $, факт 700 -> залишок −500 (переплата)
    sws.append([D_(2026, 9, 1), 90003, "Тест фольга В", 1000, None, 10000, None, D_(2026, 9, 5), None,
                D_(2026, 10, 20), None, None, 700, None, None, None, None, None, 40, 50, 10])
    swb.save(shp)
    shd = os.path.join(tmp, "in", "zay_shares.xlsx")
    bzf.build(shp, shd, 20)
    cw = openpyxl.load_workbook(shd, data_only=True).active
    check("1.7.0: файл заявок — 1-ша частина = 10000 × 40 % = 4000 (кеш формули)", cw[ZC("G3")].value == 4000)
    check("1.8.0: 40/60/0 — 2-га частина у файлі = 9000 − 4000 = 5000 (як залишок)", cw[ZC("K3")].value == 5000)
    check("1.8.0: 40/60/0 — залишкова сума у файлі = 0", abs(cw[ZC("P3")].value) < 1e-6)
    check("1.12.2: 40/50/10 без факту — 2-га частина = планові 1000 × 50% = 500",
          cw[ZC("K4")].value == 500)
    check("1.12.3: 40/50/10 без факту — залишок = планові 1000 − 300 − 500 = 200",
          cw[ZC("P4")].value == 200)
    check("1.25.0: 40/50/10, факт 700 — 2-га частина = ціна 10 × факт 700 × 50% = 3500",
          cw[ZC("K5")].value == 3500)
    check("1.25.0: 40/50/10, факт 700 — залишок = 7000 − 4000 − 3500 = −500",
          abs(cw[ZC("P5")].value + 500) < 1e-6)
    fw = openpyxl.load_workbook(shd).active
    check("1.7.0/1.26.0/1.31.0: аркуш без захисту (кнопки вигляду), формули позначені locked (суми частин — ні)", not fw.protection.sheet and fw[ZC("E3")].protection.locked and not fw[ZC("G3")].protection.locked
          and not fw[ZC("F3")].protection.locked and not fw[ZC("S3")].protection.locked
          and not fw[ZC("N3")].protection.locked)
    check("1.20.0/1.27.0/1.30.0: таблиця A2:AQ22 з частками і строком від порту в кінці, постачальником після УКТЗЕД",
          fw.tables["Таблиця2"].ref == "A2:AQ22"
          and [c.name for c in fw.tables["Таблиця2"].tableColumns][-4:] == ["1-ша частина авансу, %",
                                                                         "2-га частина авансу, %",
                                                                         "3-тя частина авансу, %",
                                                                         "Оплата залишку від порту, днів"]
          and [c.name for c in fw.tables["Таблиця2"].tableColumns][5:7] == ["УКТЗЕД код", "Постачальник"])
    check("1.9.0: порожні рядки — частки порожні (беруться з постачальника / типові)",
          [fw[ZC("S10")].value, fw[ZC("T10")].value, fw[ZC("U10")].value] == [None, None, None])
    check("1.9.0: формула 1-ї частини: ручна → постачальник → типова",
          "VLOOKUP($G3,Постачальники_умови,5,FALSE)" in fw[ZC("G3")].value and "Частка1_типова" in fw[ZC("G3")].value)
    ress = run_processing({**p, "zayavky": shd}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.7.0: програма читає оновлений файл без NoFormulaCache / ZDateStub",
          "NoFormulaCache" not in ress["problems"] and "ZDateStub" not in ress["problems"], str(ress["problems"]))
    check("1.12.2: engine приймає планову 2-гу частину та фактичний залишок без ZCalcMismatch",
          "ZCalcMismatch" not in ress["problems"], str(ress["problems"]))
    check("1.7.0: ZShareSum для 30/50/30", ress["problems"].get("ZShareSum") == 1, str(ress["problems"]))
    check("1.8.0: ZOverpaid для 90003 (факт 700 < оплачено)", ress["problems"].get("ZOverpaid") == 1,
          str(ress["problems"]))
    wbs = openpyxl.load_workbook(ress["output_path"])
    pls = wbs["План оплат"]
    check("1.25.0: «Переплата / до повернення» = 500 окремим рядком", pls["B11"].value == 500
          and "Переплата" in pls["A11"].value)
    check("1.8.0: переплата не в Оплати_список (немає від'ємних сум)",
          all((r[5] or 0) > 0 for r in wbs["Оплати_список"].iter_rows(min_row=2, values_only=True)))
    pay_chart = pls._charts[0] if pls._charts else None
    check("1.12.4: графік оплат має підписи дат і сітку", pay_chart is not None
          and pay_chart.grouping == "stacked" and pay_chart.x_axis.tickLblPos == "low"
          and pay_chart.x_axis.majorGridlines is not None and pay_chart.y_axis.majorGridlines is not None
          and pay_chart.y_axis.tickLblPos == "nextTo")
    import zipfile as _zipfile
    import xml.etree.ElementTree as _ET
    chart_ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    with _zipfile.ZipFile(ress["output_path"]) as archive:
        chart_styles = sorted(
            int(style.get("val"))
            for name in archive.namelist()
            if name.startswith("xl/charts/chart") and name.endswith(".xml")
            for style in [_ET.fromstring(archive.read(name)).find(chart_ns + "style")]
            if style is not None)
    check("1.12.6: графік оплат — стиль 8, графік запасу — стиль 6", chart_styles == [6, 8],
          str(chart_styles))
    ws_s = openpyxl.load_workbook(ress["output_path"])["Зведення"]
    cs = find_cols(ws_s)
    a_s, _ = rows_of(ws_s, 90001)
    b_s, _ = rows_of(ws_s, 90002)
    rest_forecast = ws_s.cell(b_s, cs["Завершальна оплата (Intermediary - виробник), $"])
    check("1.12.3: прогноз залишку без факту = 200 і позначений сірим курсивом",
          rest_forecast.value == 200 and rest_forecast.font.italic
          and rest_forecast.font.color.rgb.endswith("808080"))
    check("1.21.0: 40/60/0 — 2-га частина завершальна: «Завершальна оплата» = 5000, «2-га частина» порожня",
          ws_s.cell(a_s, cs["Завершальна оплата (Intermediary - виробник), $"]).value == 5000
          and ws_s.cell(a_s, cs["2-га частина (Intermediary - виробник), $"]).value is None)
    check("1.7.0: 1-ша частина 90002 = 1000 × 30 % = 300",
          ws_s.cell(b_s, cs["1-ша частина (Intermediary - виробник), $"]).value == 300)
    # без кешу 2-ї частини (немає факту) програма рахує за часткою партії: 1000 × 50 % = 500
    check("1.7.0: прогноз 2-ї частини за часткою партії 50 % = 500",
          ws_s.cell(b_s, cs["2-га частина (Intermediary - виробник), $"]).value == 500)

    # Режим values: підсумок групи = сумі позицій (без подвоєння партій)
    resv = run_processing(p, out, overrides={"zayavky": {"today": "2026-11-13"}, "subtotals": "values"})
    wv = openpyxl.load_workbook(resv["output_path"])["Зведення"]
    check("values: РАЗОМ «У дорозі» = 2900 + 500", wv.cell(3, col("У дорозі (пливе)")).value == 3400,
          str(wv.cell(3, col("У дорозі (пливе)")).value))
    check("values: РАЗОМ «Склад постачальника» = 600", wv.cell(3, col("Склад постачальника")).value == 600)
    grp_rows = [r_ for r_ in range(4, wv.max_row + 1) if wv.cell(r_, 1).font.b and wv.cell(r_, 1).value
                and not wv.cell(r_, 2).value]
    gv = [wv.cell(r_, col("У дорозі (пливе)")).value for r_ in grp_rows]
    check("1.12.1: values — підсумки груп пораховано (не 0): група «Тест» «У дорозі» = 2900",
          2900 in gv, str(list(zip([wv.cell(r_, 1).value for r_ in grp_rows], gv))))

    # Сумісність: старі назви колонок (файл 1.4.0)
    old = os.path.join(tmp, "in", "old_headers.xlsx")
    synth.make_zayavky(old)
    owb = openpyxl.load_workbook(old)
    ows = owb.active
    for c, t in ((8, "Дата оплати авансу 20%"), (10, "Дата оплати авансу 60%"),
                 (14, "Дата оплати залишкових 20%"), (16, "Дата оплати залишкового")):
        ows.cell(2, c).value = t
    owb.save(old)
    reso = run_processing({**p, "zayavky": old}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("старі назви колонок читаються", reso["zayavky"]["batches"] == 7, str(reso["zayavky"]))

    # settings.json зі старим розділом «zayavky» (1.5.0) не ламає колонки 1.5.1
    import json
    old_set = os.path.join(tmp, "old_settings.json")
    with open(SETTINGS_FULL, encoding="utf-8") as fh:
        sj = json.load(fh)
    sj_ship = json.loads(json.dumps(sj))   # 1.18.1: settings.json пакета без змін — для перевірок rules_version
    from foilcast.engine import VERSION as VERSION_181
    sj["zayavky"].pop("rules_version", None)
    sj["zayavky"]["columns"] = sj["zayavky"]["columns"][:3]
    with open(old_set, "w", encoding="utf-8") as fh:
        json.dump(sj, fh, ensure_ascii=False)
    reso2 = run_processing(p, out, settings_path=old_set, overrides={"zayavky": {"today": "2026-11-13"}})
    w2 = openpyxl.load_workbook(reso2["output_path"])["Зведення"]
    c2 = find_cols(w2)
    check("старий розділ zayavky у settings.json ігнорується з попередженням",
          sum(1 for k in c2 if k in ZNAMES) == 23 and any("rules_version" in w or "іншої версії" in w
                                                        for w in reso2["warnings"]), str(reso2["warnings"]))
    from foilcast.engine.settings import load_effective
    check("settings.json програми без попереджень", load_effective(os.path.join(ROOT, "settings.json"))[1] == [])
    # 1.20.0: rules_version підвищено до 1.20.0 (SSOT: DEFAULTS і settings.json мають збігатися)
    from foilcast.engine.settings import DEFAULTS as _DEF181
    # 1.20.1: rules_version — версія формату правил заявок; підвищується лише при зміні правил, не з кожною версією
    check("1.25.0: zayavky.rules_version = 1.25.0 у DEFAULTS і в settings.json",
          _DEF181["zayavky"]["rules_version"] == "1.32.0" == sj_ship["zayavky"]["rules_version"],
          f"{_DEF181['zayavky']['rules_version']} / {sj_ship['zayavky'].get('rules_version')} / {VERSION_181}")
    sj_old = json.loads(json.dumps(sj_ship))
    sj_old["zayavky"]["rules_version"] = "1.16.0"
    old16 = os.path.join(tmp, "settings_rules1160.json")
    with open(old16, "w", encoding="utf-8") as fh:
        json.dump(sj_old, fh, ensure_ascii=False)
    eff16, w16, _p16 = load_effective(old16)
    check("1.21.0: settings.json зі старим rules_version 1.16.0 — розділ zayavky ігнорується з попередженням «1.16.0 … 1.32.0»",
          any("1.16.0" in w_ and "1.32.0" in w_ for w_ in w16) and eff16["zayavky"]["rules_version"] == "1.32.0"
          and [c_["id"] for c_ in eff16["zayavky"]["columns"] if not c_["id"].endswith("_mk")]
          == [c_["id"] for c_ in _DEF181["zayavky"]["columns"]], str(w16))
    sj_ok = json.loads(json.dumps(sj_ship))
    sj_ok["zayavky"]["rules_version"] = "1.32.0"
    ok181 = os.path.join(tmp, "settings_rules1181.json")
    with open(ok181, "w", encoding="utf-8") as fh:
        json.dump(sj_ok, fh, ensure_ascii=False)
    check("1.21.0: settings.json з rules_version 1.25.0 — без попереджень", load_effective(ok181)[1] == [])
    # 1.19.0: старий settings.json із rules_version 1.18.1 — попередження, правила 1.19.0
    sj_181 = json.loads(json.dumps(sj_ship))
    sj_181["zayavky"]["rules_version"] = "1.22.0"
    p181 = os.path.join(tmp, "settings_rules1181_old.json")
    with open(p181, "w", encoding="utf-8") as fh:
        json.dump(sj_181, fh, ensure_ascii=False)
    check("1.21.0: settings.json з rules_version 1.22.0 — попередження «1.22.0 … 1.32.0»",
          any("1.22.0" in w_ and "1.32.0" in w_ for w_ in load_effective(p181)[1]))

    # 1.8.0: шаблон виключень — папка «Тест» прибирається повністю
    from foilcast.engine import exceptions as exm
    exf = os.path.join(tmp, "exc.xlsx")
    exm.write_template(exf)
    ewb = openpyxl.load_workbook(exf)
    ewb.active.append(["Тест", "назва папки", "так", "тестова папка"])
    ewb.save(exf)
    rese = run_processing(p, out, overrides={"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf})
    we = openpyxl.load_workbook(rese["output_path"])["Зведення"]
    codes = {str(we.cell(r, 2).value) for r in range(4, we.max_row + 1) if we.cell(r, 2).value}
    check("1.8.0: виключені позиції папки «Тест» прибрано (лишились лише без групи)",
          codes == {"90003", "90004"} and rese["items"] == 2, str(codes))
    conde = {r[0].value: r[1].value for r in openpyxl.load_workbook(rese["output_path"])["Умови_обробки"].iter_rows()}
    check("1.8.0: «Умови_обробки» — виключено позицій", "Тест: 2" in str(conde.get("Виключені групи")),
          str(conde.get("Виключені групи")))
    resm = run_processing(p, out, overrides={"zayavky": {"today": "2026-11-13"},
                                             "exceptions_file": os.path.join(tmp, "немає.xlsx")})
    check("1.8.0: немає шаблону виключень — попередження, обробка продовжується",
          resm["problems"].get("ExceptionsFile") == 1 and resm["items"] == 4)
    _tpl = os.path.join(tmp, "tpl_default.xlsx")
    exm.write_template(_tpl)
    check("1.8.0: типовий шаблон (write_template) містить 6 папок",
          len(exm.load(_tpl, "Виключені групи")[0]) == 6)

    # 1.8.0: «Всього» = залишок + заявки + виробництво + склад постачальника + дорога
    ta = cols["Всього"]
    check("1.19.0 / 0.7.0: «Всього» 90001 — формула з 7 доданків (у дорозі: пливе + очікує транспорту + їде Європою)",
          str(ws.cell(a, ta).value).count("N(") == 7, str(ws.cell(a, ta).value))
    wv2 = openpyxl.load_workbook(resv["output_path"])["Зведення"]
    cv = find_cols(wv2)
    a_v, _ = rows_of(wv2, 90001)
    check("1.8.0: «Всього» 90001 = 100 (склад) + 2000 (у виробництві) = 2100",
          wv2.cell(a_v, cv["Всього"]).value == 2100)

    # 1.8.0: строки на листі «Параметри» ≠ settings.json -> ZLeadMismatch
    shl = os.path.join(tmp, "in", "zay_lead.xlsx")
    bzf.build(shp, shl, 20, lead={"production_days": 45, "transit_days": 60, "rest_days": 60})
    resl = run_processing({**p, "zayavky": shl}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.8.0: ZLeadMismatch, якщо на «Параметри» 45 дн., а в settings.json 50",
          resl["problems"].get("ZLeadMismatch") == 1, str(resl["problems"]))
    check("1.8.0: файл заявок — дата виготовлення = оплата 20% + Дні_виготовлення (45)",
          openpyxl.load_workbook(shl, data_only=True).active[ZC("I3")].value == dt.datetime(2026, 11, 19))

    # 1.15.0: «Дата відправлення з порту» (вручну) → «Дата завершальної оплати (планова)» = порт + 20 дн.
    port_src = os.path.join(tmp, "in", "zay_port_src.xlsx")
    pw_ = openpyxl.Workbook()
    pws = pw_.active
    pws.title = bzf.SHEET
    pws.append(["Заявки"])
    pws.append([c[1] for c in bzf.LEGACY_COLS])
    #           A               B      C            D     E     F     G     H                I     J
    pws.append([D_(2026, 8, 1), 95001, "Порт тест", 1000, None, 10000, None, D_(2026, 8, 5), None, D_(2026, 10, 1),
                None, None, None, D_(2026, 10, 10)])          # N = відправлення з порту 10.10.2026
    pws.append([D_(2026, 8, 1), 95002, "Без порту", 1000, None, 10000, None, D_(2026, 8, 5), None, D_(2026, 10, 1)])
    pw_.save(port_src)
    port_dst = os.path.join(tmp, "in", "zay_port.xlsx")
    bzf.build(port_src, port_dst, 20)
    pv = openpyxl.load_workbook(port_dst, data_only=True)
    pa = pv.active
    hdr = [c.value for c in pa[2]]
    check("1.20.0: «Кількість фактична» → «Дата відправлення з порту» → «Планова дата доставки в Польщу» → "
          "«Фактична дата прибуття в Польщу» → «Фактична дата відправлення Європою» → «Умови доставки Intermediary - "
          "КОМПАНІЯ» → «Дата завершальної оплати (планова)»",
          hdr[29:36] == ["Кількість фактична", "Дата відправлення з порту (фактична)", "Планова дата доставки в Польщу",
                         "Фактична дата прибуття в Польщу", "Фактична дата відправлення Європою",
                         "Умови доставки посередник - компанія", "Дата завершальної оплати (планова)"],
          str(hdr[28:37]))
    check("1.20.0/1.28.0: блок «2-га частина авансу (в дорозі: пливе / їде Європою)» охоплює Y:AI",
          "Y1:AI1" in {str(m) for m in pa.merged_cells.ranges}
          and pa["Y1"].value == "2-га частина авансу (в дорозі: пливе / їде Європою)")
    check("1.15.0: файл заявок — дата залишку = 10.10 + 20 = 30.10.2026 (кеш формули)",
          pa[ZC("O3")].value == dt.datetime(2026, 10, 30), str(pa[ZC("O3")].value))
    check("1.15.0: без дати відправлення з порту — дата залишку у файлі порожня", pa[ZC("O4")].value in (None, ""))
    check("1.15.0: лист «Параметри» — rest_after_port_days = 20",
          any(r_[2] == "rest_after_port_days" and r_[1] == 20 for r_ in pv["Параметри"].iter_rows(values_only=True)))
    pf_ = openpyxl.load_workbook(port_dst).active
    check("1.21.0: формула O: 3-тя частина = 0 → планова дата виготовлення, інакше N + (W → постачальник → "
          "Дні_оплати_від_порту); O — планова дата, можна змінити (не заблокована)",
          pf_[ZC("O3")].value.endswith('IF(AE3="","",AE3+IF(AQ3<>"",AQ3,IFERROR(IF(N(VLOOKUP($G3,Постачальники_умови,11,'
                                       'FALSE))>0,VLOOKUP($G3,Постачальники_умови,11,FALSE),Дні_оплати_від_порту),'
                                       'Дні_оплати_від_порту))))')
          and pf_[ZC("O3")].value.startswith('=IF(N(IF(AP3<>"",AP3,')
          and not pf_[ZC("N3")].protection.locked and not pf_[ZC("W3")].protection.locked
          and not pf_[ZC("O3")].protection.locked, str(pf_[ZC("O3")].value))
    check("1.15.0: обчислювана колонка таблиці для O", any(
        c_.name == "Дата завершальної оплати (планова)" and c_.calculatedColumnFormula is not None
        for c_ in pf_.tables["Таблиця2"].tableColumns))
    rpt = run_processing({**p, "zayavky": port_dst}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wpt = openpyxl.load_workbook(rpt["output_path"])
    zpt = wpt["Зведення"]
    cpt = find_cols(zpt)
    a95, _ = rows_of(zpt, 95001)
    b95, _ = rows_of(zpt, 95002)
    rc_ = cpt["Дата завершальної оплати (планова)"]
    check("1.15.0: «Зведення» — дата залишку 95001 = 30.10.2026, не прогноз",
          zpt.cell(a95, rc_).value == dt.datetime(2026, 10, 30)
          and not (zpt.cell(a95, rc_).font.color is not None and str(zpt.cell(a95, rc_).font.color.rgb).endswith("808080")),
          str(zpt.cell(a95, rc_).value))
    check("1.16.0: без дати порту — прогноз від оплати 60%: 01.10 + 60 = 30.11.2026, сірий курсив",
          zpt.cell(b95, rc_).value == dt.datetime(2026, 11, 30)
          and str(zpt.cell(b95, rc_).font.color.rgb).endswith("808080"), str(zpt.cell(b95, rc_).value))
    lpt = {(r_[0], r_[2]): r_ for r_ in wpt["Оплати_список"].iter_rows(min_row=2, values_only=True)}
    check("1.15.0: «Оплати_список» — Завершальна оплата 95001: планова дата 30.10.2026, сума 2000 (без факту к-сті — "
          "сума прогнозна)", lpt.get(("Завершальна оплата", 95001)) is not None
          and lpt[("Завершальна оплата", 95001)][1] == dt.datetime(2026, 10, 30)
          and lpt[("Завершальна оплата", 95001)][5] == 2000, str(lpt.get(("Завершальна оплата", 95001))))
    check("1.15.0: без ZLeadMismatch / ZDateOrder / NoFormulaCache для нового формату",
          not {"ZLeadMismatch", "ZDateOrder", "NoFormulaCache"} & set(rpt["problems"]), str(rpt["problems"]))
    # engine без кешу: дата порту є, а «Дата оплати залишкових» порожня — рахує порт + rest_after_port_days
    from foilcast.engine import zayavky as zmod
    from foilcast.engine.processor import Problem as _Pr
    v_ = {"total": 10000, "qty": 1000, "adv2_date": dt.date(2026, 10, 1), "port_date": dt.date(2026, 10, 10),
          "delivery_date": dt.date(2026, 11, 30)}
    fc_ = zmod._money_and_forecast(v_, {"forecast": {"enabled": True}}, dt.date(2026, 11, 13), [], _Pr, "", 1, "x",
                                   {"rest_after_port_days": 20, "rest_days": 60, "transit_days": 60})
    check("1.15.0: engine — порт 10.10 + 20 = 30.10 (не прогноз)",
          v_["rest_date"] == dt.date(2026, 10, 30) and "rest_date" not in fc_, str(v_.get("rest_date")))
    # «Параметри» з іншим строком від порту — ZLeadMismatch, формули файла рахують за файлом
    port_l = os.path.join(tmp, "in", "zay_port_l.xlsx")
    bzf.build(port_src, port_l, 20, lead={"rest_after_port_days": 15})
    check("1.15.0: «Параметри» = 15 дн. → дата залишку у файлі 25.10.2026",
          openpyxl.load_workbook(port_l, data_only=True).active[ZC("O3")].value == dt.datetime(2026, 10, 25))
    rpl = run_processing({**p, "zayavky": port_l}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.15.0: ZLeadMismatch, якщо rest_after_port_days у файлі ≠ settings.json",
          rpl["problems"].get("ZLeadMismatch") == 1, str(rpl["problems"]))
    # дата порту раніше оплати 60% — ZDateOrder
    pws.cell(3, 14).value = D_(2026, 9, 20)
    pw_.save(port_src)
    port_o = os.path.join(tmp, "in", "zay_port_o.xlsx")
    bzf.build(port_src, port_o, 20)
    rpo = run_processing({**p, "zayavky": port_o}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.15.0: ZDateOrder, якщо відправлення з порту раніше оплати 60%",
          rpo["problems"].get("ZDateOrder") == 1, str(rpo["problems"]))
    from foilcast.engine.settings import EDITABLE as _ED
    check("1.15.0: «Налаштування» — rest_after_port_days редагується (0…365)",
          _ED.get(("lead_times", "rest_after_port_days")) == (int, 0, 365))

    # 1.8.0: прогноз закупівель — дефіцит 90001 (списання 300/міс, залишок 100)
    spf = os.path.join(tmp, "in", "sp_fc.xlsx")
    swb2 = openpyxl.Workbook()
    s2 = swb2.active
    for _ in range(4):
        s2.append(["Звіт"])
    s2.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
    for mth in (8, 9, 10):
        s2.append([dt.datetime(2026, mth, 15), 90001, "Тест фольга А", 300,
                   "Материалы - Папір - Фольга - Фольга закупівельна - Тест"])
    swb2.save(spf)
    resf = run_processing({**p, "spysano": spf}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    # 1.18.0 Ф3: при 300 кг/міс дефіцит 90001 (листопад–грудень) покриває вже замовлена партія 2000 кг (прихід 23.01):
    # нова заявка прийшла б лише 03.03 і не допомогла б — рекомендації немає. Для перевірок рядків прогнозу —
    # той самий набір із 600 кг/міс (дефіцит і після приходу партії)
    spf6 = os.path.join(tmp, "in", "sp_fc6.xlsx")
    swb6 = openpyxl.Workbook()
    s6 = swb6.active
    for _ in range(4):
        s6.append(["Звіт"])
    s6.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
    for mth in (8, 9, 10):
        s6.append([dt.datetime(2026, mth, 15), 90001, "Тест фольга А", 600,
                   "Материалы - Папір - Фольга - Фольга закупівельна - Тест"])
    swb6.save(spf6)
    resf6 = run_processing({**p, "spysano": spf6}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wf6 = openpyxl.load_workbook(resf6["output_path"])
    fs6 = wf6["Прогноз закупівель"]
    hdr6 = next(r for r in range(1, 200) if fs6.cell(r, 1).value == "Внутренний код ТМЦ")
    fh6 = {fs6.cell(hdr6, c).value: c for c in range(1, fs6.max_column + 1)}
    wf = openpyxl.load_workbook(resf["output_path"])
    fs = wf["Прогноз закупівель"]
    check("1.12.5: лист прогнозу без закріплених підсумків — прокручування доступне",
          fs.freeze_panes is None)
    hdr = next(r for r in range(1, 200) if fs.cell(r, 1).value == "Внутренний код ТМЦ")
    fh = {fs.cell(hdr, c).value: c for c in range(1, fs.max_column + 1)}
    check("1.18.0 Ф3: 300 кг/міс — дефіцит до приходу партії 23.01 нова заявка не покриє: рекомендацій 90001 немає",
          not any(fs.cell(r, 1).value == 90001 for r in range(hdr + 1, fs.max_row + 1)))
    first = [fs6.cell(hdr6 + 1, fh6[k]).value for k in ("Внутренний код ТМЦ", "Кількість до замовлення",
                                                        "Ціна / кг, $", "Сума (Intermediary - виробник), $", "Статус", "Місяць дефіциту",
                                                        "Покриває, міс.")]
    check("1.18.0 Ф3: 600 кг/міс — одна заявка 90001: 1860 кг × 5 $ = 9300 $, запізно, листопад – квітень (6 міс.)",
          first[0] == 90001 and first[1] == 1860 and first[2] == 5 and first[3] == 9300
          and str(first[4]).startswith("Запізно") and first[5] == "Листопад 2026 – Квітень 2027" and first[6] == 6
          and sum(1 for r in range(hdr6 + 1, fs6.max_row + 1) if fs6.cell(r, 1).value == 90001) == 1, str(first))
    check("1.8.0: прогноз — середнє списання 600 і залишок 100",
          fs6.cell(hdr6 + 1, fh6["Сер. списання / міс"]).value == 600 and fs6.cell(hdr6 + 1, fh6["Залишок"]).value == 100)
    srcs = [r[12] for r in wf6["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    check("1.8.0: прогнозні оплати в Оплати_список із джерелом «Прогноз закупівлі»",
          "Прогноз закупівлі" in srcs and "Заявка" in srcs)
    check("1.8.0: «Прогнозні закупівлі в плані» типово «Ні»", wf["План оплат"]["B5"].value == "Ні")
    check("1.8.0: формула «Включити» враховує джерело", "M2=\"Заявка\"" in str(wf["Оплати_список"]["J2"].value))

    # 1.9.0: постачальник (ручні частки — пріоритет), автопошук у input, перевірка перед запуском, KPI, налаштування
    sup_src = os.path.join(tmp, "in", "zay_sup_src.xlsx")
    sw = openpyxl.Workbook()
    s1 = sw.active
    s1.title = bzf.SHEET
    s1.append(["Заявки"])
    s1.append([c[1] for c in bzf.LEGACY_COLS])
    base = [None] * 22
    def zr(code, qty, total, sh=(None, None, None), sup=None, h=None):
        r = list(base)
        r[0], r[1], r[2], r[3], r[5], r[7] = D_(2026, 11, 1), code, f"Тест {code}", qty, total, h
        r[18], r[19], r[20], r[21] = sh[0], sh[1], sh[2], sup
        return r
    s1.append(zr(90001, 1000, 10000, sup="Постачальник А"))             # 40/60/0 з постачальника
    s1.append(zr(90002, 1000, 10000, sh=(30, None, None), sup="Постачальник А"))  # ручна 1-ша = 30
    s1.append(zr(90003, 1000, 10000))                                   # типові 20/60/20
    s1.append(zr(90004, 1000, 10000, sup="Невідомий"))                  # ZUnknownSupplier
    ss = sw.create_sheet("Постачальники")
    ss.append(["Постачальник", "1", "2", "3", "Коментар"])
    ss.append(["Постачальник А", 40, 60, 0, "тест"])
    sw.save(sup_src)
    sup_dst = os.path.join(tmp, "in", "zay_sup.xlsx")
    info = bzf.build(sup_src, sup_dst, 10)
    cv = openpyxl.load_workbook(sup_dst, data_only=True).active
    check("1.9.0: постачальник 40/60/0 → 1-ша = 4000 (кеш формули)", cv[ZC("G3")].value == 4000, str(cv[ZC("G3")].value))
    check("1.9.0: ручна частка 30 має пріоритет над постачальником → 3000", cv[ZC("G4")].value == 3000)
    check("1.9.0: без постачальника → типова 20 % → 2000", cv[ZC("G5")].value == 2000)
    check("1.9.0: невідомий постачальник → типова 20 %", cv[ZC("G6")].value == 2000)
    check("1.9.0: лист «Постачальники» перенесено", info["suppliers"] == 1)
    rsp = run_processing({**p, "zayavky": sup_dst}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wsp = openpyxl.load_workbook(rsp["output_path"])["Зведення"]
    csp = find_cols(wsp)
    vals = {str(wsp.cell(r, 2).value): wsp.cell(r, csp["1-ша частина (Intermediary - виробник), $"]).value
            for r in range(4, wsp.max_row + 1) if wsp.cell(r, 2).value}
    check("1.9.0: програма рахує 1-шу частину так само (4000 / 3000 / 2000 / 2000)",
          [vals.get(c) for c in ("90001", "90002", "90003", "90004")] == [4000, 3000, 2000, 2000], str(vals))
    a2 = {str(wsp.cell(r, 2).value): wsp.cell(r, csp["Завершальна оплата (Intermediary - виробник), $"]).value
          for r in range(4, wsp.max_row + 1) if wsp.cell(r, 2).value}
    check("1.21.0: 40/60/0 від постачальника → 2-га частина (завершальна) = 10000 − 4000 = 6000",
          a2.get("90001") == 6000, str(a2))
    check("1.9.0: ZUnknownSupplier", rsp["problems"].get("ZUnknownSupplier") == 1, str(rsp["problems"]))
    # міграція: автоматично заповнені 20/60/20 очищаються
    mig = os.path.join(tmp, "in", "zay_mig.xlsx")
    s1.cell(5, 19).value, s1.cell(5, 20).value, s1.cell(5, 21).value = 20, 60, 20
    sw.save(sup_src)
    info2 = bzf.build(sup_src, mig, 10)
    check("1.9.0: міграція — 20/60/20 без постачальника очищено (1 рядок)", info2["cleared_default_shares"] == 1
          and openpyxl.load_workbook(mig).active[ZC("S5")].value is None)
    # автопошук у папці input
    from foilcast.engine import autofind, precheck
    import shutil, time as _t
    inp = os.path.join(tmp, "input")
    os.makedirs(inp)
    for sid in ("zalyshky", "spysano", "dovidnyk"):
        shutil.copy(p[sid], os.path.join(inp, f"{sid}.xlsx"))
    shutil.copy(p["zayavky"], os.path.join(inp, "zay_old.xlsx"))
    _t.sleep(1.1)
    shutil.copy(sup_dst, os.path.join(inp, "zay_new.xlsx"))
    open(os.path.join(inp, "~$zay_new.xlsx"), "w").close()
    open(os.path.join(inp, "notes.txt"), "w").close()
    af = autofind.find_latest(inp)
    check("1.9.0: autofind — 4 ролі, Заявки — найновіший файл", len(af["roles"]) == 4
          and af["roles"]["zayavky"].endswith("zay_new.xlsx")
          and any(x[0].endswith("zay_old.xlsx") for x in af["skipped"]), str(af))
    stock_with_older_data = os.path.join(inp, "zalyshky_newer_but_older_data.xlsx")
    shutil.copy(p["zalyshky"], stock_with_older_data)
    stock_wb = openpyxl.load_workbook(stock_with_older_data)
    stock_wb.active["G1"] = "Остаток на 01.11.2026"
    stock_wb.save(stock_with_older_data)
    later_mtime = _t.time() + 5
    os.utime(stock_with_older_data, (later_mtime, later_mtime))
    af_data = autofind.find_latest(inp)
    check("автовибір: дата даних важливіша за новішу дату зміни файла",
          af_data["roles"]["zalyshky"].endswith("zalyshky.xlsx")
          and af_data["selected"]["zalyshky"]["data_date"] == dt.date(2026, 11, 10)
          and any(path == stock_with_older_data and "дата даних" in reason
                  for path, reason in af_data["skipped"]), str(af_data["selected"]["zalyshky"]))
    pc = precheck.check(p)
    check("1.9.0: precheck — Залишки «2 позицій, дата 10.11»", pc["zalyshky"]["info"] == "2 позицій, дата 10.11",
          pc["zalyshky"]["info"])
    check("precheck: валюта євро в заявках критично позначена",
          pc["zayavky"]["critical"].get("ZCurrencyMismatch") == 1, str(pc["zayavky"]["critical"]))
    days_hint = pc["_global"]
    days_hint_problem = next((problem for problem in days_hint["all_issues"]
                              if problem == "DaysMismatch"), None)
    check("precheck: розбіжність днів у Довіднику — інформаційна підказка",
          days_hint_problem is not None and days_hint["issues"].get("DaysMismatch") == 1
          and days_hint["severity"][3] == 1 and days_hint["severity"][1] == 0
          and days_hint["severity"][2] == 0,
          str(days_hint))
    matching_catalog = os.path.join(tmp, "in", "dovidnyk_matching_days.xlsx")
    shutil.copy(p["dovidnyk"], matching_catalog)
    matching_wb = openpyxl.load_workbook(matching_catalog)
    matching_ws = matching_wb.active
    test_today = dt.date(2026, 11, 10)   # 1.18.0 Ф7: дні в Довіднику звіряються з датою звіту (дата залишків)
    matching_ws["E5"], matching_ws["F5"] = (test_today - dt.date(2026, 10, 1)).days, \
        (test_today - dt.date(2026, 11, 1)).days
    matching_ws["E6"], matching_ws["F6"] = (test_today - dt.date(2026, 10, 3)).days, \
        (test_today - dt.date(2026, 11, 3)).days
    matching_wb.save(matching_catalog)
    matching_precheck = precheck.check({"zalyshky": p["zalyshky"], "dovidnyk": matching_catalog})
    check("precheck: однакові дні та дати не створюють підказку",
          "DaysMismatch" not in matching_precheck.get("_global", {}).get("all_issues", {}),
          str(matching_precheck.get("_global", {})))
    duplicate_zay = os.path.join(tmp, "in", "zay_duplicate.xlsx")
    shutil.copy(p["zayavky"], duplicate_zay)
    duplicate_wb = openpyxl.load_workbook(duplicate_zay)
    duplicate_ws = duplicate_wb["Зведена таблиця по заявкам"]
    duplicate_ws.append([cell.value for cell in duplicate_ws[3]])
    duplicate_wb.save(duplicate_zay)
    duplicate_precheck = precheck.check({"zayavky": duplicate_zay})["zayavky"]
    check("precheck: дублікат партії позначено, обидва рядки лишаються",
          duplicate_precheck["all_issues"].get("ZPossibleDuplicateBatch") == 1
          and duplicate_precheck["rows"] == pc["zayavky"]["rows"] + 1,
          str(duplicate_precheck))
    check("1.9.0: precheck — Заявки «7 партій (+1 з «Прихід»…)» і зауваження",
          pc["zayavky"]["info"].startswith("7 партій (+1") and pc["zayavky"]["issues"].get("ZDateOrder") == 1,
          str(pc["zayavky"]))
    bad = precheck.check({"zalyshky": p["dovidnyk"]})
    check("1.9.0: precheck — невідповідний файл → помилка, без збою", not bad["zalyshky"]["ok"]
          and bad["zalyshky"]["error"])
    from foilcast.engine.zayavky import _check_price_jumps
    from foilcast.engine.processor import Problem
    price_problems = []
    _check_price_jumps([
        {"code": "90001", "date": dt.date(2026, 1, 1), "price": 10, "row": 4},
        {"code": "90001", "date": dt.date(2026, 2, 1), "price": 12.99, "row": 5},
        {"code": "90002", "date": dt.date(2026, 1, 1), "price": 10, "row": 6},
        {"code": "90002", "date": dt.date(2026, 2, 1), "price": 13, "row": 7},
    ], price_problems, Problem, "Синтетичні заявки")
    check("перевірка ціни: 29,9% не позначається, 30% позначається",
          [p.code for p in price_problems] == ["90002"], str(price_problems))
    k = res["kpi"]
    check("1.16.0: KPI — протерміновано 7500 $ (1000+800+900+1800 + залишок 3000: оплата 60% 01.09 + 60 = 31.10)",
          k["overdue_sum"] == 7500 and k["overdue_n"] == 5,
          str(k))
    check("1.9.0: KPI — оплатити за 7 днів (13.11–20.11) = 0", k["soon_sum"] == 0, str(k))
    kf = resf6["kpi"]
    check("1.9.0: KPI — заявок подати зараз ≥ 1 і дефіцит 90001", kf["order_now"] >= 1 and kf["deficit"] >= 1, str(kf))
    check("1.18.0 Ф3: KPI 300 кг/міс — заявок немає, але 90001 «під загрозою дефіциту» (до приходу партії)",
          resf["kpi"]["order_now"] == 0 and resf["kpi"]["deficit"] >= 1, str(resf["kpi"]))
    # налаштування (A3): збереження лише змінених параметрів, перевірка меж і суми часток
    from foilcast.engine import settings as S
    tj = os.path.join(tmp, "s.json")
    shutil.copy(SETTINGS_FULL, tj)
    S.save_user({("purchase_forecast", "avg_months"): 4, ("zayavky", "payment_plan", "default_days"): 10}, tj)
    e2 = S.load_effective(tj)[0]
    check("1.9.0: save_user — значення збережено, інше без змін",
          e2["purchase_forecast"]["avg_months"] == 4 and e2["zayavky"]["payment_plan"]["default_days"] == 10
          and e2["lead_times"]["production_days"] == 50 and S.load_effective(tj)[1] == [])
    for bad_v, nm in (({("lead_times", "production_days"): 0}, "межі"),
                      ({("purchase_forecast", "shares", 0): 50, ("purchase_forecast", "shares", 1): 60,
                        ("purchase_forecast", "shares", 2): 20}, "сума")):
        try:
            S.save_user(bad_v, tj)
            check(f"1.9.0: save_user — помилка ({nm})", False)
        except ValueError:
            check(f"1.9.0: save_user — помилка ({nm})", True)

    # 1.10.0: B1–B6
    wbx = openpyxl.load_workbook(resf["output_path"])
    check("B1: перший лист «Огляд», активний", wbx.sheetnames[0] == "Огляд" and wbx.active.title == "Огляд")
    check("B5: порядок листів і приховані службові",
          wbx.sheetnames[:8] == ["Огляд", "Зведення", "План оплат", "Прогноз закупівель", "Графік запасу", "Ціни",
                                 "Що змінилося", "Проблеми"]
          and all(wbx[n].sheet_state == "hidden" for n in ("Оплати_список", "Умови_обробки", "Запас_дані", "_Знімок"))
          and wbx["Зведення"].sheet_state == "visible", str([(w.title, w.sheet_state) for w in wbx.worksheets]))
    ovs = wbx["Огляд"]
    txt = [str(c.value) for row in ovs.iter_rows() for c in row if c.value is not None]
    check("1.32.0: 4 картки — До оплати 7 днів, Прострочено, У дорозі, Склад постачальника",
          [ovs.cell(4, c).value for c in (1, 3, 5, 7)] ==
          ["До оплати 7 днів (Intermediary - виробник)", "Прострочено (Intermediary - виробник)",
           "У дорозі", "Склад постачальника"], str([ovs.cell(4, c).value for c in (1, 3, 5, 7)]))
    top_ = [ovs.cell(r_, 1) for r_ in range(10, 16) if ovs.cell(r_, 1).hyperlink]
    check("1.32.0: «ТОП-5 ДІЙ НА ТИЖДЕНЬ» — до 5 рядків з посиланнями на «Зведення» / «План оплат»",
          ovs["A9"].value == "ТОП-5 ДІЙ НА ТИЖДЕНЬ" and 1 <= len(top_) <= 5
          and all("'Зведення'!A" in str(c_.hyperlink.location) or "'План оплат'" in str(c_.hyperlink.location)
                  or "Прогноз" in str(c_.hyperlink.location) for c_ in top_),
          str([(c_.value, c_.hyperlink.location) for c_ in top_]))
    check("1.22.0: «Огляд» — під карткою «Прострочено» «+ націнка 375 $» (5 % від 7500)",
          "+ націнка 375 $" in str(ovs.cell(6, 3).value), str(ovs.cell(6, 3).value))
    check("B1: протерміновано 7500 $", ovs.cell(5, 3).value == 7500, str(ovs.cell(5, 3).value))
    check("B1: блоки «Що потребує дії», «Найближчі оплати», «Найменший запас», «Листи звіту»",
          all(any(t_.startswith(h) for t_ in txt) for h in ("ЩО ПОТРЕБУЄ ДІЇ", "НАЙБЛИЖЧІ ОПЛАТИ",
                                                            "НАЙМЕНШИЙ ЗАПАС", "ЛИСТИ ЗВІТУ")))
    check("B1: дія «Подати заявки» з посиланням на прогноз (600 кг/міс)",
          any(c.value and "Подати заявки" in str(c.value) and c.hyperlink is not None
              and "Прогноз закупівель" in str(c.hyperlink.location or c.hyperlink.target or "")
              for row in wf6["Огляд"].iter_rows() for c in row), )
    rn = next(r for r in range(1, ovs.max_row + 1) if str(ovs.cell(r, 1).value).startswith("НАЙМЕНШИЙ ЗАПАС"))
    check("1.18.0 Ф4: найменший запас 90001 — склад 100 кг при 300 кг/міс (10 кг/день у листопаді), партія 2000 кг "
          "прийде лише 23.01 → 10 дн. (1.17: «> 169» від «Всього» 2100)",
          ovs.cell(rn + 2, 1).value == 90001 and ovs.cell(rn + 2, 5).value == 10,
          str(ovs.cell(rn + 2, 5).value))
    resh = run_processing({**p, "spysano": spf}, out, overrides={"zayavky": {"today": "2026-11-13"},
                                                                 "purchase_forecast": {"stock_days_basis": "history"}})
    wbh = openpyxl.load_workbook(resh["output_path"])
    ovh = wbh["Огляд"]
    rnh = next(r for r in range(1, ovh.max_row + 1) if str(ovh.cell(r, 1).value).startswith("НАЙМЕНШИЙ ЗАПАС"))
    check("B1 (stock_days_basis=history, як 1.16.0): 90001 — 100 + 2000 кг при 300 кг/міс ≈ 213 дн.",
          ovh.cell(rnh + 2, 1).value == 90001 and ovh.cell(rnh + 2, 5).value == 213, str(ovh.cell(rnh + 2, 5).value))
    check("B1: близько протерміновані оплати червоні",
          any(ovs.cell(r, 1).fill.fgColor.rgb.endswith("FFC7CE") for r in range(1, ovs.max_row + 1)))
    pbs = wbx["Проблеми"]
    lv = [pbs.cell(r, 1).value for r in range(2, pbs.max_row + 1)]
    check("B2: «Проблеми» — колонки «Важливість», «Що зробити»",
          [pbs.cell(1, c).value for c in (1, 2, 3)] == ["Важливість", "Що сталося", "Що зробити"])
    order_lv = [{"🔴": 1, "🟡": 2, "⚪": 3}[x[0]] for x in lv]
    check("B2: сортування — спершу 🔴, потім 🟡, потім ⚪", order_lv == sorted(order_lv) and 1 in order_lv, str(lv))
    check("B2: у кожного запису є «Що зробити»", all(pbs.cell(r, 3).value for r in range(2, pbs.max_row + 1)))
    problem_actions = [pbs.cell(r, 3).value for r in range(2, pbs.max_row + 1)]
    check("B2: інструкції пояснюють, чи можна продовжити",
          any("лише після явного підтвердження" in text for text in problem_actions)
          and any("Інформаційна підказка; формування можна продовжити." in text for text in problem_actions))
    days_problem_rows = [r for r in range(2, pbs.max_row + 1) if pbs.cell(r, 12).value == "DaysMismatch"]
    check("B2: підказка про дні має точне посилання на файл і клітинку",
          bool(days_problem_rows) and all(pbs.cell(days_problem_rows[0], c).value
                                          for c in (5, 6, 7, 8, 9)))
    wzf = wbx["Зведення"]
    czf = find_cols(wzf)
    af, _ = rows_of(wzf, 90001)
    check("1.18.0 Ф4: «Запасу вистачить, днів» (forecast) — готове значення 10 (склад до приходу партії), не формула",
          wzf.cell(af, czf["Запасу вистачить, днів"]).value == 10,
          str(wzf.cell(af, czf["Запасу вистачить, днів"]).value))
    wzh = wbh["Зведення"]
    czh = find_cols(wzh)
    ah, _ = rows_of(wzh, 90001)
    check("B3 (history, як 1.16.0): «Запасу вистачить, днів» — формула від «Всього»",
          str(wzh.cell(ah, czh["Запасу вистачить, днів"]).value).startswith("=IF(N("))
    hdr_note = wzf.cell(2, czf["Запасу вистачить, днів"]).comment
    check("1.17.0: примітка до «Запасу вистачить, днів» пояснює основу (прогноз уперед)",
          hdr_note is not None and "ПРОГНОЗОМ списання по місяцях уперед" in hdr_note.text
          and "> 169" in hdr_note.text, str(hdr_note and hdr_note.text[:80]))
    fsx = wbx["Прогноз закупівель"]
    hx = next(r for r in range(1, 200) if fsx.cell(r, 1).value == "Внутренний код ТМЦ")
    fhx = {fsx.cell(hx, c).value: c for c in range(1, fsx.max_column + 1)}
    check("1.17.0: лист прогнозу — «Запасу вистачить, днів (прогноз уперед)» і тимчасова «Днів (за середнім, 1.16)» "
          "для 90001 (600 кг/міс): 1.18.0 Ф4 — склад 100 ÷ 20 кг/день = 5 / 2100 ÷ (600 × 12 / 365) ≈ 106",
          fs6.cell(hdr6 + 1, fh6.get("Запасу вистачить, днів (прогноз уперед)", 1)).value == 5
          and fs6.cell(hdr6 + 1, fh6.get("Днів (за середнім, 1.16)", 1)).value == 106,
          str((fs6.cell(hdr6 + 1, fh6.get("Запасу вистачить, днів (прогноз уперед)", 1)).value,
               fs6.cell(hdr6 + 1, fh6.get("Днів (за середнім, 1.16)", 1)).value)))
    check("1.17.0: «Днів (за середнім, 1.16)» немає у «Зведенні»", "Днів (за середнім, 1.16)" not in czf)
    resn = run_processing({**p, "spysano": spf}, out, overrides={"zayavky": {"today": "2026-11-13"},
                                                                 "purchase_forecast": {"show_legacy_stock_days": False}})
    fsn = openpyxl.load_workbook(resn["output_path"])["Прогноз закупівель"]
    check("1.17.0: show_legacy_stock_days = false — колонки за середнім немає",
          not any(fsn.cell(r_, c_).value == "Днів (за середнім, 1.16)" for r_ in range(1, 200)
                  for c_ in range(1, fsn.max_column + 1)))
    cnx = {r_[0].value: r_[1].value for r_ in wbx["Умови_обробки"].iter_rows()}
    check("1.17.0: «Умови_обробки» — метод прогнозу, основа днів запасу, страховий запас",
          "середнє за останні місяці" in str(cnx.get("Прогноз списання (метод)"))
          and "уперед" in str(cnx.get("Запасу вистачить, днів"))
          and "того самого місяця" in str(cnx.get("Прогноз: Основа страхового запасу")),
          str(cnx.get("Прогноз: Основа страхового запасу")))
    cfs = list(wzf.conditional_formatting)
    check("B3: червоний < 110 дн., жовтий < 150 дн.",
          sorted(r.formula[0] for cf in cfs for r in cf.rules) == ["110", "150"])
    wz6 = wf6["Зведення"]
    cz6 = find_cols(wz6)
    a6_, _ = rows_of(wz6, 90001)
    stf = wz6.cell(a6_, cz6["Статус"])
    check("B4: 90001 (600 кг/міс) — «Замовити зараз» червоним", stf.value == "Замовити зараз"
          and stf.fill.fgColor.rgb.endswith("FFC7CE"), str(stf.value))
    st_all = {str(wzf.cell(r, 2).value): wzf.cell(r, czf["Статус"]).value for r in range(4, wzf.max_row + 1)
              if wzf.cell(r, 2).value and not wzf.cell(r, 2).font.i}
    check("B4: 90002 — «В дорозі» (є партія в дорозі, дефіциту немає)", st_all.get("90002") == "В дорозі", str(st_all))
    wst = openpyxl.load_workbook(res["output_path"])["Зведення"]
    cst = find_cols(wst)
    a0, _ = rows_of(wst, 90001)
    check("B4: без дефіциту в прогнозі й зі списанням — «Достатньо» або «Замовлено»",
          wst.cell(a0, cst["Статус"]).value in ("Достатньо", "Замовлено"), str(wst.cell(a0, cst["Статус"]).value))
    pl6 = wbx["План оплат"]
    check("B6: «План оплат» — альбомна, 1 сторінка в ширину, заголовок з датою, повтор шапки списку",
          pl6.page_setup.orientation == "landscape" and pl6.page_setup.fitToWidth == 1
          and pl6.page_setup.fitToHeight == 0 and pl6.sheet_properties.pageSetUpPr.fitToPage
          and "Сформовано" in (pl6.oddHeader.right.text or "") and pl6.print_title_rows, str(pl6.print_title_rows))
    import zipfile as _zf
    wbxml = _zf.ZipFile(resf["output_path"]).read("xl/workbook.xml").decode("utf-8")
    check("B6: динамічна область друку (до останнього платежу, без порожніх сторінок)",
          "_xlnm.Print_Area" in wbxml and "OFFSET('План оплат'!$A$1" in wbxml)
    # старий settings.json без нових колонок у layout — колонки вставляються після «Всього»
    oj = os.path.join(tmp, "old_layout.json")
    with open(SETTINGS_FULL, encoding="utf-8") as fh:
        sj2 = json.load(fh)
    for blk in sj2["layout"]:
        blk["columns"] = [c for c in blk["columns"] if c["id"] not in ("calc:stock_days", "calc:status")]
    with open(oj, "w", encoding="utf-8") as fh:
        json.dump(sj2, fh, ensure_ascii=False)
    rol = run_processing(p, out, settings_path=oj, overrides={"zayavky": {"today": "2026-11-13"}})
    wol = openpyxl.load_workbook(rol["output_path"])["Зведення"]
    hol = [wol.cell(2, c).value or wol.cell(1, c).value for c in range(1, wol.max_column + 1)]
    check("B3/B4: старий layout — нові колонки одразу після «Всього»",
          hol[hol.index("Всього") + 1:hol.index("Всього") + 3] == ["Запасу вистачить, днів", "Статус"]
          and not {"Рекомендована дія", "Чому?"} & set(hol))
    # 1.15.1: settings.json з calc:action / calc:reason у layout (від 1.14.x) — колонки все одно не формуються
    aj = os.path.join(tmp, "layout_with_action.json")
    with open(SETTINGS_FULL, encoding="utf-8") as fh:
        sj3 = json.load(fh)
    for blk in sj3["layout"]:
        for j_, c_ in enumerate(blk["columns"]):
            if c_["id"] == "calc:status":
                blk["columns"][j_ + 1:j_ + 1] = [{"id": "calc:action", "width": 20}, {"id": "calc:reason", "width": 42}]
                break
    with open(aj, "w", encoding="utf-8") as fh:
        json.dump(sj3, fh, ensure_ascii=False)
    raj = run_processing(p, out, settings_path=aj, overrides={"zayavky": {"today": "2026-11-13"}})
    waj = openpyxl.load_workbook(raj["output_path"])["Зведення"]
    haj = {waj.cell(2, c).value or waj.cell(1, c).value for c in range(1, waj.max_column + 1)}
    check("1.15.1: layout із calc:action/calc:reason — колонки не формуються",
          not {"Рекомендована дія", "Чому?"} & haj, str(sorted(map(str, haj))))
    r3x = run_processing({k_: p[k_] for k_ in ("zalyshky", "spysano", "dovidnyk")}, out)
    w3x = openpyxl.load_workbook(r3x["output_path"])
    h3x = [w3x["Зведення"].cell(2, c).value or w3x["Зведення"].cell(1, c).value
           for c in range(1, w3x["Зведення"].max_column + 1)]
    check("B1/B3: без файла заявок — «Огляд» є, «Запасу вистачить» після «Остаток»",
          w3x.sheetnames[0] == "Огляд" and "Запасу вистачить, днів" in h3x
          and h3x.index("Запасу вистачить, днів") > h3x.index("Остаток на 10.11.2026 Кол-во"))
    check("severity у результаті run_processing", set(res["severity"]) == {1, 2, 3} and res["severity"][1] >= 1,
          str(res["severity"]))

    # ---------------- 1.11.0: C1–C6 ----------------
    c_dir = os.path.join(tmp, "c")
    os.makedirs(c_dir)
    G = "Материалы - Папір - Фольга - Фольга закупівельна - китайська"

    def c_zal(path):
        w = openpyxl.load_workbook(p["zalyshky"])
        a_ = w.active
        a_.delete_rows(3, a_.max_row)
        a_.append([91001, "Фольга 20 AL 650 мм A", G, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 500, 5, 2500, 0, 0, 500, 2500])
        a_.append([91002, "Фольга 20 AL 650 мм B", G, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 300, 5, 1500, 0, 0, 300, 1500])
        a_.append([91003, "Фольга 9 AL 1000 мм", G, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 100, 5, 500, 0, 0, 100, 500])
        w.save(path)

    def c_dov(path):
        w = openpyxl.Workbook()
        a_ = w.active
        for _ in range(3):
            a_.append(["Номенклатура"])
        a_.append(["Внутренний код ТМЦ", "Наименование", "Цена продажная", "Валюта продажной цены",
                   "Дней с последнего прихода", "Дней с последнего движения"])
        for c_, n_ in ((91001, "Фольга 20 AL 650 мм A"), (91002, "Фольга 20 AL 650 мм B"), (91003, "Фольга 9 AL 1000 мм")):
            a_.append([c_, n_, 1, "USD", 1, 1])
        w.save(path)

    def c_sp(path, months):
        w = openpyxl.Workbook()
        a_ = w.active
        for _ in range(4):
            a_.append(["Звіт"])
        a_.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
        for (y_, m_), q_ in months.items():
            for c_ in (91001, 91002, 91003):
                a_.append([D_(y_, m_, 10), c_, "x", q_, G])
        w.save(path)

    def c_zay(path, rows, sup_rows):
        w = openpyxl.Workbook()
        a_ = w.active
        a_.title = bzf.SHEET
        a_.append(["Заявки"])
        a_.append([c[1] for c in bzf.LEGACY_COLS])
        for rr in rows:
            x = [None] * 23
            for k_, v_ in rr.items():
                x["ABCDEFGHIJKLMNOPQRSTUVW".index(k_)] = v_
            a_.append(x)
        sh_ = w.create_sheet("Постачальники")
        sh_.append(bzf.LEGACY_SUP_TITLES)
        for sr in sup_rows:
            sh_.append(sr)
        w.save(path + ".src.xlsx")
        bzf.build(path + ".src.xlsx", path, 20)

    cz, cd, cs = (os.path.join(c_dir, n_) for n_ in ("zal.xlsx", "dov.xlsx", "sp.xlsx"))
    c_zal(cz)
    c_dov(cd)
    c_sp(cs, {(2026, 8): 400, (2026, 9): 400, (2026, 10): 400})
    SUP = [["Постачальник А", 40, 60, 0, 30, 45, 10, 25, 500, "тест"],
           ["Постачальник Б", 20, 60, 20, None, None, None, None, None, ""]]
    zrows = [
        {"A": D_(2026, 9, 1), "B": 91001, "C": "Фольга 20 AL 650 мм A", "D": 1000, "F": 10000, "H": D_(2026, 9, 5),
         "V": "Постачальник А"},
        {"A": D_(2026, 10, 1), "B": 91001, "C": "Фольга 20 AL 650 мм A", "D": 1000, "F": 11000, "J": D_(2026, 10, 20),
         "M": 1000, "V": "Постачальник А"},
        {"A": D_(2026, 10, 2), "B": 91002, "C": "Фольга 20 AL 650 мм B", "D": 500, "F": 6000, "V": "Постачальник Б"},
        {"A": D_(2026, 6, 1), "B": 91003, "C": "Фольга 9 AL 1000 мм", "D": 200, "F": 2000, "H": D_(2026, 6, 5),
         "J": D_(2026, 7, 1), "M": 200, "Q": D_(2026, 10, 1), "R": "✔"},
    ]
    czy = os.path.join(c_dir, "zay.xlsx")
    c_zay(czy, zrows, SUP)
    zw = openpyxl.load_workbook(czy, data_only=True)
    za = zw.active
    check("C1: строки постачальника у формулах файла: виготовлення = 05.09 + 30 = 05.10",
          za[ZC("I3")].value == dt.datetime(2026, 10, 5), str(za[ZC("I3")].value))
    check("C1: доставка постачальника 20.10 + 45 = 04.12; 1.15.0: без дати відправлення з порту дата залишку "
          "у файлі порожня", za[ZC("L4")].value == dt.datetime(2026, 12, 4) and za[ZC("O4")].value in (None, ""),
          f"{za[ZC('L4')].value} {za[ZC('O4')].value}")
    check("C1: постачальник без строків — типові 50 дн. (порожній I для рядка без оплати)", za[ZC("I5")].value in (None, ""))
    check("1.19.0: лист «Постачальники» — 13 колонок: країна, контракт, маршрут; прогноз від 2-ї частини, строк від "
          "порту, мін. партія",
          [c.value for c in zw["Постачальники"][1]][1:4] == ["Країна", "Контракт", "Маршрут доставки"]
          and [c.value for c in zw["Постачальники"][1]][7:12] == ["Виготовлення, днів", "Доставка, днів",
                                                            "Прогноз оплати залишку: днів після оплати 2-ї частини",
                                                            "Оплата залишку після відправлення з порту, днів",
                                                            "Мінімальна партія, кг"])
    from foilcast.engine import zayavky_file as zf
    old_sup = os.path.join(c_dir, "old_sup.xlsx")
    ow = openpyxl.Workbook()
    ow.active.title = bzf.SHEET
    os_ = ow.create_sheet("Постачальники")
    os_.append(["Постачальник", "1-ша частина, %", "2-га частина, %", "3-тя частина, %", "Коментар"])
    os_.append(["Старий", 30, 50, 20, "коментар 1.9"])
    ow.save(old_sup)
    rs_ = zf.read_suppliers(old_sup)
    check("C1: старий лист «Постачальники» (1.9.0) читається", rs_ and rs_[0]["s1"] == 30 and rs_[0]["comment"] == "коментар 1.9"
          and rs_[0]["prod"] is None, str(rs_))
    c_out = os.path.join(c_dir, "out")
    paths_c = {"zalyshky": cz, "spysano": cs, "dovidnyk": cd, "zayavky": czy}
    r1 = run_processing(paths_c, c_out, overrides={"zayavky": {"today": "2026-11-13"}})
    w1 = openpyxl.load_workbook(r1["output_path"])
    pl1 = w1["План оплат"]
    check("C1: «План оплат» — фільтр «Постачальник» (B12, список)", pl1["A12"].value == "Постачальник"
          and pl1["B12"].value == "Усі" and any(str(d.sqref) == "B12" for d in pl1.data_validations.dataValidation))
    sup_tbl = {pl1.cell(r_, 1).value for r_ in range(1, 60)}
    check("C1: таблиця «За постачальниками»", "За постачальниками" in sup_tbl and "Постачальник А" in sup_tbl
          and "Постачальник Б" in sup_tbl)
    ol = [r_ for r_ in w1["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    check("C1: Оплати_список — колонка «Постачальник»", w1["Оплати_список"]["N1"].value == "Постачальник"
          and {"Постачальник А", "Постачальник Б"} <= {r_[13] for r_ in ol})
    check("C1: «Включити» враховує фільтр постачальника", "N2='План оплат'!$B$12" in str(w1["Оплати_список"]["J2"].value))
    # C5 + C1 (мін. партія й строки постачальника в прогнозі)
    fs1 = w1["Прогноз закупівель"]
    hdr1 = next(r_ for r_ in range(1, 200) if fs1.cell(r_, 1).value == "Внутренний код ТМЦ")
    fh1 = {fs1.cell(hdr1, c).value: c for c in range(1, fs1.max_column + 1)}
    frows = [{k_: fs1.cell(r_, c).value for k_, c in fh1.items()} for r_ in range(hdr1 + 1, fs1.max_row + 1)
             if fs1.cell(r_, 1).value]
    a91 = [x for x in frows if x["Внутренний код ТМЦ"] == 91001]
    check("C1: прогноз 91001 — постачальник А, кількість кратна 500",
          a91 and all(x["Кількість до замовлення"] % 500 == 0 for x in a91)
          and a91[0]["Постачальник (остання заявка)"] == "Постачальник А", str(a91[:1]))
    check("C1: прогноз 91001 — дата приходу = заявка + 75 дн. (30 + 45 постачальника)",
          all((x["Прихід при заявці в цю дату"] - x["Дата заявки (оплата 1-ї частини)"]).days == 75 for x in a91))
    check("C5: специфікація з назви «20 AL × 650 мм»", a91 and a91[0]["Специфікація"] == "20 AL × 650 мм")
    check("1.16.0: прогноз закупівель — залишок = дата 2-ї частини + строк постачальника А (10 дн.), не від приходу",
          a91 and all((x["Залишок: дата"] - x["2-га частина: дата"]).days == 10 for x in a91), str(a91[:1]))
    zs1 = w1["Зведення"]
    cz1 = find_cols(zs1)
    _i91, b91 = rows_of(zs1, 91001)
    rd91 = [zs1.cell(r_, cz1["Дата завершальної оплати (планова)"]) for r_ in b91]
    check("1.21.0: 91001, постачальник А 40/60/0 — завершальна оплата = 2-га частина, дата = планова дата "
          "виготовлення 05.10 = 05.09 + 30 (не прогноз від порту)", any(c_.value == dt.datetime(2026, 10, 5) for c_ in rd91),
          str([c_.value for c_ in rd91]))
    o91b = [r_ for r_ in ol if r_[0] == "Завершальна оплата" and r_[2] == 91002 and r_[12] == "Заявка"]
    check("1.16.0: 60% не оплачено — прогноз від планової дати 60% (пізніша з виготовлення 21.11 / сьогодні) + 60",
          not o91b or all(r_[1] is None or r_[1] >= dt.datetime(2026, 11, 13) for r_ in o91b), str(o91b))
    # 1.16.0: строк від порту — ручний (W) → постачальник (лист «Постачальники», H) → типовий (20)
    zrows_p = [
        {"A": D_(2026, 9, 1), "B": 91001, "C": "Фольга 20 AL 650 мм A", "D": 1000, "F": 10000, "H": D_(2026, 9, 5),
         "J": D_(2026, 10, 20), "N": D_(2026, 10, 25), "V": "Постачальник А", "S": 20, "T": 60, "U": 20},  # постачальник: 25
        {"A": D_(2026, 9, 2), "B": 91002, "C": "Фольга 20 AL 650 мм B", "D": 500, "F": 6000, "H": D_(2026, 9, 5),
         "J": D_(2026, 10, 20), "N": D_(2026, 10, 25), "V": "Постачальник Б"},                 # типові: 20
        {"A": D_(2026, 9, 3), "B": 91003, "C": "Фольга 9 AL 1000 мм", "D": 200, "F": 2000, "H": D_(2026, 9, 5),
         "J": D_(2026, 10, 20), "N": D_(2026, 10, 25), "V": "Постачальник А", "W": 30, "S": 20, "T": 60, "U": 20},  # ручні: 30
    ]
    czp = os.path.join(c_dir, "zay_port.xlsx")
    c_zay(czp, zrows_p, SUP)
    zp = openpyxl.load_workbook(czp, data_only=True).active
    check("1.16.0: файл — порт 25.10 + постачальник А 25 = 19.11; + типові 20 = 14.11; + ручні 30 = 24.11",
          [zp[ZC("O3")].value, zp[ZC("O4")].value, zp[ZC("O5")].value] == [dt.datetime(2026, 11, 19), dt.datetime(2026, 11, 14),
                                                             dt.datetime(2026, 11, 24)],
          str([zp[ZC("O3")].value, zp[ZC("O4")].value, zp[ZC("O5")].value]))
    rp = run_processing({**paths_c, "zayavky": czp}, os.path.join(c_dir, "out_p"),
                        overrides={"zayavky": {"today": "2026-11-13"}})
    olp = {r_[2]: r_ for r_ in openpyxl.load_workbook(rp["output_path"])["Оплати_список"].iter_rows(
        min_row=2, values_only=True) if r_[0] == "Завершальна оплата" and r_[12] == "Заявка"}
    check("1.16.0: програма — ті самі дати (19.11 / 14.11 / 24.11)",
          [olp[c_][1] for c_ in (91001, 91002, 91003)] == [dt.datetime(2026, 11, 19), dt.datetime(2026, 11, 14),
                                                          dt.datetime(2026, 11, 24)], str(olp))
    wzp = openpyxl.load_workbook(rp["output_path"])["Зведення"]
    czp_ = find_cols(wzp)
    a_p, _ = rows_of(wzp, 91002)
    cp_ = wzp.cell(a_p, czp_["Дата завершальної оплати (планова)"])
    check("1.16.0: дата від порту у «Зведенні» — звичайним шрифтом (не прогноз)",
          cp_.value == dt.datetime(2026, 11, 14) and not (cp_.font.color is not None
                                                         and str(cp_.font.color.rgb).endswith("808080")))
    check("1.16.0: без ZCalcMismatch / NoFormulaCache / ZLeadMismatch",
          not {"ZCalcMismatch", "NoFormulaCache", "ZLeadMismatch"} & set(rp["problems"]), str(rp["problems"]))
    from foilcast.engine import zayavky as zmod2
    from foilcast.engine.processor import Problem as _Pr2
    v2 = {"total": 1000, "qty": 100, "adv2_date": dt.date(2026, 10, 1), "port_date": dt.date(2026, 10, 10),
          "port_days": 5}
    zmod2._money_and_forecast(v2, {"forecast": {"enabled": True}}, dt.date(2026, 11, 13), [], _Pr2, "", 1, "x",
                              {"rest_after_port_days": 20, "rest_days": 60, "transit_days": 60})
    check("1.16.0: engine без кешу — ручні 5 дн. від порту: 10.10 + 5 = 15.10", v2["rest_date"] == dt.date(2026, 10, 15))
    sp_ = zmod2.load_suppliers(czp)
    check("1.16.0: строк постачальника від порту читається (rest_after_port_days = 25), прогноз (rest_days = 10)",
          sp_["постачальник а"]["lead"].get("rest_after_port_days") == 25
          and sp_["постачальник а"]["lead"].get("rest_days") == 10 and sp_["постачальник а"]["min_batch"] == 500,
          str(sp_["постачальник а"]))
    old15 = os.path.join(c_dir, "sup_115.xlsx")
    o15 = openpyxl.Workbook()
    o15.active.title = bzf.SHEET
    s15 = o15.create_sheet("Постачальники")
    s15.append(["Постачальник", "1-ша частина, %", "2-га частина, %", "3-тя частина, %", "Виготовлення, днів",
                "Доставка, днів", "Оплата залишку після приходу, днів", "Мінімальна партія, кг", "Коментар"])
    s15.append(["Старий 1.15", 20, 60, 20, 40, 50, 15, 300, "к"])
    o15.save(old15)
    r15 = zf.read_suppliers(old15)[0]
    check("1.16.0: лист «Постачальники» 1.15 читається: колонка G → прогноз, мін. партія 300, строку від порту немає",
          r15["rest"] == 15 and r15["min_batch"] == 300 and r15["port"] is None and r15["comment"] == "к", str(r15))
    ctitle = next((r_ for r_ in range(1, 200) if str(fs1.cell(r_, 1).value).startswith("Зведено за товщиною")), None)
    grp = [[fs1.cell(r_, c).value for c in range(1, 9)] for r_ in range(ctitle + 2, hdr1 - 1)
           if fs1.cell(r_, 1).value] if ctitle else []
    # 1.18.0 Ф3: при review_months = 2 заявки 91001 / 91002 у різних місяцях; групування перевіряється при 1 міс.
    r1c5 = run_processing(paths_c, os.path.join(c_dir, "out_c5"), overrides={
        "zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"review_months": 1}})
    fc5 = openpyxl.load_workbook(r1c5["output_path"])["Прогноз закупівель"]
    hc5 = next(r_ for r_ in range(1, 200) if fc5.cell(r_, 1).value == "Внутренний код ТМЦ")
    ct5 = next((r_ for r_ in range(1, 200) if str(fc5.cell(r_, 1).value).startswith("Зведено за товщиною")), None)
    grp = [[fc5.cell(r_, c).value for c in range(1, 9)] for r_ in range(ct5 + 2, hc5 - 1)
           if fc5.cell(r_, 1).value] if ct5 else []
    hd5c = {fc5.cell(hc5, c).value: c for c in range(1, fc5.max_column + 1)}
    rw5 = [(fc5.cell(r_, hd5c["Специфікація"]).value, fc5.cell(r_, hd5c["Дата заявки (оплата 1-ї частини)"]).value,
            str(fc5.cell(r_, 1).value), fc5.cell(r_, hd5c["Кількість до замовлення"]).value)
           for r_ in range(hc5 + 1, fc5.max_row + 1) if fc5.cell(r_, 1).value]
    ok5 = bool(grp)
    for g_ in grp:
        mm = [x for x in rw5 if x[0] == g_[0] and (x[1].year, x[1].month) == (g_[2].year, g_[2].month)]
        ok5 &= g_[5] == sum(x[3] for x in mm) and g_[3] == len({x[2] for x in mm})
    check("C5: зведення за товщиною / шириною = сума рекомендацій тієї самої специфікації й місяця заявки "
          "(1.18.0 Ф3: заявки 91001 / 91002 тепер у різних місяцях — збіг місяця не перевіряється)", ok5, str(grp))
    # C4: ціни
    pr1 = w1["Ціни"]
    row91 = next(r_ for r_ in range(4, 20) if pr1.cell(r_, 1).value == 91001)
    check("C4: «Ціни» — 91001: 2 заявки, 10 → 11 $/кг, +10 %, середньозважена 10,5",
          pr1.cell(row91, 3).value == 2 and pr1.cell(row91, 6).value == 10 and pr1.cell(row91, 7).value == 11
          and abs(pr1.cell(row91, 8).value - 0.1) < 1e-9 and abs(pr1.cell(row91, 9).value - 10.5) < 1e-9)
    check("C4: подорожчання червоним", pr1.cell(row91, 8).fill.fgColor.rgb.endswith("FFC7CE"))
    check("C4: заявка, що вже прийшла, теж в історії цін (91003)", any(pr1.cell(r_, 1).value == 91003 for r_ in range(4, 40)))
    check("C1/C4: прогноз бере ціну останньої заявки (11 $/кг)", a91[0]["Ціна / кг, $"] == 11)
    # C3: графік запасу
    gs = w1["Графік запасу"]
    gd = w1["Запас_дані"]
    stock_chart = gs._charts[0] if gs._charts else None
    stock_lines = stock_chart._charts[-1].series if stock_chart and stock_chart._charts else []
    check("1.12.4: графік запасу має шкали, сітку й місячні маркери",
          any(str(d.sqref) == "B2" for d in gs.data_validations.dataValidation)
          and str(gs["F5"].value).startswith("=IFERROR(INDEX(") and stock_chart is not None
          and gd.sheet_state == "hidden" and stock_chart.x_axis.tickLblPos == "low"
          and stock_chart.x_axis.majorGridlines is not None and stock_chart.y_axis.majorGridlines is not None
          and stock_chart.y_axis.tickLblPos == "nextTo"
          and len(stock_lines) == 3 and all(s.marker.symbol == "circle" for s in stock_lines[:2]))
    check("C3: за замовчуванням — матеріал під загрозою дефіциту", str(gs["B2"].value).split(" — ")[0] in ("91001", "91002", "91003")
          and any(x["Внутренний код ТМЦ"] == int(str(gs["B2"].value).split(" — ")[0]) for x in frows))
    # C6: без 12 місяців — не застосовано
    check("C6: історія 3 міс. — сезонність не застосовано (повідомлення в параметрах)",
          any("не застосовано" in str(fs1.cell(r_, 2).value) for r_ in range(1, 30)))
    # C2: перший звіт — порівнювати нема з чим
    ch1 = w1["Що змінилося"]
    check("C2: перший звіт — «Попереднього звіту … не знайдено»", "не знайдено" in str(ch1["A3"].value))
    # другий звіт: оплатили 1-шу частину 91002, додали заявку 91003, партія 91001 (у дорозі) прийшла
    zrows2 = [dict(x) for x in zrows]
    zrows2[2]["H"] = D_(2026, 11, 10)
    zrows2[1]["R"] = "✔"
    zrows2.append({"A": D_(2026, 11, 12), "B": 91003, "C": "Фольга 9 AL 1000 мм", "D": 300, "F": 3600})
    czy2 = os.path.join(c_dir, "zay2.xlsx")
    c_zay(czy2, zrows2, SUP)
    import time as _tm
    _tm.sleep(1.1)
    r2 = run_processing({**paths_c, "zayavky": czy2}, c_out, overrides={"zayavky": {"today": "2026-11-14"}})
    w2c = openpyxl.load_workbook(r2["output_path"])
    ch2 = w2c["Що змінилося"]
    txt2 = [str(ch2.cell(r_, 1).value) for r_ in range(1, ch2.max_row + 1)]
    check("C2: порівняно з попереднім файлом", os.path.basename(r1["output_path"]) in str(ch2["A2"].value))
    check("C2: нових 1 · оплачено 1 (1-ша частина 91002) · прийшло 1 (91001) · стан змінено 1",
          "Нових заявок: 1 · Оплачено частин: 1 на 1 200 $ · Прийшло партій: 1 · Змінився стан: 1" in str(ch2["A3"].value),
          str(ch2["A3"].value))
    check("C2: розділи «Нові заявки», «Оплачено», «Прийшло», «Зміна запасу»",
          all(any(x.startswith(h) for x in txt2) for h in ("НОВІ ЗАЯВКИ: 1", "ОПЛАЧЕНО", "ПРИЙШЛО", "ЗМІНА ЗАПАСУ")))
    ov2 = w2c["Огляд"]
    check("C2: на «Огляді» — рядок «З попереднього звіту…» з посиланням",
          str(ov2["A8"].value).startswith("З попереднього звіту: нових заявок 1") and ov2["A8"].hyperlink is not None)
    # C6: 14 місяців історії, у грудні списання вдвічі більше — сезонність застосовано
    hist = {}
    y_, m_ = 2025, 9
    while (y_, m_) <= (2026, 10):
        hist[(y_, m_)] = 800 if m_ == 12 else 400
        y_, m_ = (y_ + 1, 1) if m_ == 12 else (y_, m_ + 1)
    cs6 = os.path.join(c_dir, "sp6.xlsx")
    c_sp(cs6, hist)
    r6 = run_processing({**paths_c, "spysano": cs6}, os.path.join(c_dir, "out6"),
                        overrides={"zayavky": {"today": "2026-11-13"}})
    w6 = openpyxl.load_workbook(r6["output_path"])
    f6 = w6["Прогноз закупівель"]
    check("C6: історія 14 міс. — сезонність застосовано", any("застосовано для" in str(f6.cell(r_, 2).value)
                                                             for r_ in range(1, 30)))
    d6 = w6["Запас_дані"]
    cons = {(d6.cell(r_, 2).value.split(" — ")[0], d6.cell(r_, 4).value): d6.cell(r_, 8).value
            for r_ in range(2, d6.max_row + 1)}
    check("C6: прогноз списання 91003 у грудні 2026 ≈ удвічі більше, ніж у січні 2027",
          cons[("91003", "Грудень 2026")] > 1.6 * cons[("91003", "Січень 2027")],
          f"{cons.get(('91003', 'Грудень 2026'))} / {cons.get(('91003', 'Січень 2027'))}")

    # 1.17.0 етап 4: лист «Прогноз закупівель» — параметри методу, нові колонки, «Проблеми» прогнозу
    r4 = run_processing({**paths_c, "spysano": cs6}, os.path.join(c_dir, "out4"),
                        overrides={"zayavky": {"today": "2026-11-13"},
                                   "purchase_forecast": {"method": "ly_season",
                                                         "outlier_cap": {"enabled": True, "factor": 1.5}}})
    w4 = openpyxl.load_workbook(r4["output_path"])
    f4 = w4["Прогноз закупівель"]
    par4 = {f4.cell(r_, 1).value: f4.cell(r_, 2).value for r_ in range(2, 40) if f4.cell(r_, 1).value}
    check("1.17.0 етап 4: параметри — метод обрано/фактично, вікно, роки, тренд, обмеження, запасний, основи",
          {"Метод прогнозу (обрано)", "Метод прогнозу (фактично)", "Вікно сезону", "Роки минулого року (фактично)",
           "Коефіцієнт тренду", "Обмеження разових тиражів", "Кодів на запасному методі",
           "Основа страхового запасу", "Основа «Запасу вистачить, днів»"} <= set(par4)
          and "спрацювало для 3" in str(par4.get("Обмеження разових тиражів")), str(par4))
    h4 = next(r_ for r_ in range(1, 200) if f4.cell(r_, 1).value == "Внутренний код ТМЦ")
    hd4 = {f4.cell(h4, c).value: c for c in range(1, f4.max_column + 1)}
    check("1.17.0 етап 4: колонки «Метод (факт.)», «База МР», «Списання МР, кг», «Коеф. тренду», «Прогноз списання "
          "/ міс», «Обмежено тираж», «Днів (за середнім, 1.16)»",
          {"Метод (факт.)", "База МР", "Списання МР, кг", "Коеф. тренду", "Прогноз списання / міс",
           "Обмежено тираж", "Днів (за середнім, 1.16)"} <= set(hd4), str(list(hd4)))
    dec4 = [r_ for r_ in range(h4 + 1, f4.max_row + 1) if f4.cell(r_, hd4["Обмежено тираж"]).value == "так"]
    check("1.17.0 етап 4: рядок з обрізаним тиражем позначено «так», база «… ±1», метод — сезон",
          dec4 and str(f4.cell(dec4[0], hd4["База МР"]).value).endswith("±1")
          and str(f4.cell(dec4[0], hd4["Метод (факт.)"]).value).startswith("сезон минулого року"))
    cn4 = {r_[0].value: r_[1].value for r_ in w4["Умови_обробки"].iter_rows()}
    check("1.17.0 етап 4: «Умови_обробки» = параметри листа (SSOT)",
          all(cn4.get(f"Прогноз: {k}") == v for k, v in par4.items() if k in (
              "Метод прогнозу (обрано)", "Вікно сезону", "Коефіцієнт тренду", "Обмеження разових тиражів",
              "Кодів на запасному методі")), str({k: cn4.get(f"Прогноз: {k}") for k in par4}))
    p4 = [(r_[0], r_[11]) for r_ in w4["Проблеми"].iter_rows(min_row=2, values_only=True)]
    check("1.17.0 етап 4: «Проблеми» — ForecastOutlierCapped 🟡 для 3 кодів",
          sum(1 for lv, k in p4 if k == "ForecastOutlierCapped" and lv.startswith("🟡")) == 3, str(r4["problems"]))
    r4s = run_processing(paths_c, os.path.join(c_dir, "out4s"),
                         overrides={"zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"method": "ly_month"}})
    p4s = [(r_[0], r_[11]) for r_ in openpyxl.load_workbook(r4s["output_path"])["Проблеми"].iter_rows(
        min_row=2, values_only=True)]
    check("1.17.0 етап 4: історія 3 міс. + ly_month — ForecastShortHistory 🟡 (одна), без ForecastFallback",
          [lv[:1] for lv, k in p4s if k == "ForecastShortHistory"] == ["🟡"]
          and not any(k == "ForecastFallback" for _lv, k in p4s), str(r4s["problems"]))
    from foilcast.engine import problem_info as _pi
    check("1.17.0 етап 4: важливість — ForecastFallback ⚪, ForecastShortHistory 🟡, ForecastOutlierCapped 🟡",
          (_pi.level("ForecastFallback"), _pi.level("ForecastShortHistory"), _pi.level("ForecastOutlierCapped"))
          == (3, 2, 2))
    # 1.17.0 етап 5: level=spec — 91001 і 91002 («20 AL × 650 мм») рахуються разом, 91003 («9 AL × 1000 мм») — один
    r5 = run_processing(paths_c, os.path.join(c_dir, "out5"),
                        overrides={"zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"level": "spec"}})
    w5 = openpyxl.load_workbook(r5["output_path"])
    f5 = w5["Прогноз закупівель"]
    h5 = next(r_ for r_ in range(1, 200) if f5.cell(r_, 1).value == "Внутренний код ТМЦ")
    hd5 = {f5.cell(h5, c).value: c for c in range(1, f5.max_column + 1)}
    rows5 = [{k: f5.cell(r_, c).value for k, c in hd5.items()} for r_ in range(h5 + 1, f5.max_row + 1)
             if f5.cell(r_, 1).value]
    check("1.17.0 етап 5: колонки «Рівень», «Частка коду, %», «Заявка на специфікацію, кг», «Коди специфікації»",
          {"Рівень", "Частка коду, %", "Заявка на специфікацію, кг", "Коди специфікації"} <= set(hd5), str(list(hd5)))
    g5 = {}
    for x in rows5:
        if x["Рівень"] == "специфікація":
            g5.setdefault((x["Специфікація"], x["Місяць дефіциту"]), []).append(x)
    check("1.17.0 етап 5: «20 AL × 650 мм» — коди 91001 і 91002 разом, сума кількостей = заявці на специфікацію",
          g5 and all(k[0] == "20 AL × 650 мм" for k in g5)
          and all(sum(x["Кількість до замовлення"] for x in v) == v[0]["Заявка на специфікацію, кг"] for v in g5.values())
          and all(x["Коди специфікації"] == "91001, 91002" for v in g5.values() for x in v), str(g5)[:400])
    check("1.17.0 етап 5: 91003 (єдиний код своєї специфікації) — рівень «код», без частки",
          all(x["Рівень"] == "код" and x["Частка коду, %"] is None for x in rows5 if x["Внутренний код ТМЦ"] == 91003))
    cn5 = {r_[0].value: r_[1].value for r_ in w5["Умови_обробки"].iter_rows()}
    check("1.17.0 етап 5: «Умови_обробки» — «Прогноз: Рівень прогнозу» = груп 1 (2 кодів), єдиний код 1",
          "груп 1 (2 кодів)" in str(cn5.get("Прогноз: Рівень прогнозу"))
          and "єдиний код специфікації 1" in str(cn5.get("Прогноз: Рівень прогнозу")), str(cn5.get("Прогноз: Рівень прогнозу")))
    gl5 = [w5["Запас_дані"].cell(r_, 13).value for r_ in range(1, 10) if w5["Запас_дані"].cell(r_, 13).value]
    check("1.17.0 етап 5: «Графік запасу» — специфікація окремим матеріалом", any(
        str(x).startswith("20 AL × 650 мм — специфікація: 91001, 91002") for x in gl5), str(gl5))
    check("1.17.0 етап 5: level=code (типово) — колонок рівня немає",
          "Рівень" not in {f1.cell(hdr1, c).value for c in range(1, f1.max_column + 1)}
          if (f1 := w1["Прогноз закупівель"]) else False)
    # 1.17.0 етап 6: «Точність методів» на листі прогнозу
    txt1 = [str(fs1.cell(r_, c_).value) for r_ in range(1, hdr1) for c_ in (1, 2) if fs1.cell(r_, c_).value]
    check("1.17.0 етап 6: історія 3 міс. — «Точність методів»: недостатньо історії (потрібно ≥16 міс.)",
          "Точність методів" in txt1 and any("недостатньо історії (потрібно ≥16 міс." in t for t in txt1))
    hist17 = {}
    y_, m_ = 2025, 6
    while (y_, m_) <= (2026, 10):
        hist17[(y_, m_)] = 800 if m_ in (12, 1) else 400
        y_, m_ = (y_ + 1, 1) if m_ == 12 else (y_, m_ + 1)
    cs17 = os.path.join(c_dir, "sp17.xlsx")
    c_sp(cs17, hist17)
    r6b = run_processing({**paths_c, "spysano": cs17}, os.path.join(c_dir, "out6b"),
                         overrides={"zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"method": "ly_season"}})
    w6b = openpyxl.load_workbook(r6b["output_path"])
    f6b = w6b["Прогноз закупівель"]
    tb = next((r_ for r_ in range(1, 200) if f6b.cell(r_, 1).value == "Точність методів"), None)
    mh = next((r_ for r_ in range(tb or 1, 200) if f6b.cell(r_, 1).value == "Метод"), None) if tb else None
    mrows = [[f6b.cell(r_, c_).value for c_ in range(1, 6)] for r_ in range(mh + 1, mh + 4)] if mh else []
    check("1.17.0 етап 6: історія 17 міс. — таблиця WAPE для 3 методів (синтетика без шуму: усі 0 %), "
          "за рівного WAPE рекомендовано обраний метод",
          len(mrows) == 3 and all(isinstance(x[1], (int, float)) for x in mrows)
          and sum(1 for x in mrows if "рекомендовано" in str(x[4])) == 1
          and any("обрано зараз" in str(x[4]) for x in mrows if x[0].startswith("сезон")), str(mrows))
    sh_ = next((r_ for r_ in range(mh or 1, 200) if f6b.cell(r_, 1).value == "Специфікація"), None) if mh else None
    specs6 = [f6b.cell(r_, 1).value for r_ in range((sh_ or 0) + 1, (sh_ or 0) + 4) if sh_ and f6b.cell(r_, 1).value]
    check("1.17.0 етап 6: «Точність за специфікаціями» — «20 AL × 650 мм» і «9 AL × 1000 мм»",
          {"20 AL × 650 мм", "9 AL × 1000 мм"} <= set(specs6), str(specs6))
    cn6 = {r_[0].value: r_[1].value for r_ in w6b["Умови_обробки"].iter_rows()}
    par6 = {f6b.cell(r_, 1).value: f6b.cell(r_, 2).value for r_ in range(2, 40) if f6b.cell(r_, 1).value}
    check("1.17.0 етап 6: «Умови_обробки» — рекомендація ті сама, що на листі; метод не перемкнено",
          cn6.get("Точність методів: рекомендація") == par6.get("Точність методів: рекомендація")
          and "автоматично не змінюється" in str(cn6.get("Точність методів: рекомендація"))
          and str(par6.get("Метод прогнозу (обрано)")).startswith("сезон"), str(cn6.get("Точність методів: рекомендація")))
    hd6b = next(r_ for r_ in range(1, 200) if f6b.cell(r_, 1).value == "Внутренний код ТМЦ")
    check("1.17.0 етап 6: таблиця рекомендацій лишається нижче блоку точності", hd6b > (sh_ or 0))
    # 1.17.0 етап 7 / тест 8: «Статус», «Запасу вистачить» і «Графік запасу» узгоджені з прогнозом (ly_season, 17 міс.)
    from foilcast.engine import demand as _dm7
    from foilcast.engine.settings import DEFAULTS as _D7
    r8 = run_processing({**paths_c, "spysano": cs17}, os.path.join(c_dir, "out8"),
                        overrides={"zayavky": {"today": "2026-11-13"}, "subtotals": "values",
                                   "purchase_forecast": {"method": "ly_season"}})
    w8 = openpyxl.load_workbook(r8["output_path"])
    zd7, gd7, f8 = w8["Зведення"], w8["Запас_дані"], w8["Прогноз закупівель"]
    cz7 = find_cols(zd7)
    h8 = next(r_ for r_ in range(1, 200) if f8.cell(r_, 1).value == "Внутренний код ТМЦ")
    fh8 = {f8.cell(h8, c).value: c for c in range(1, f8.max_column + 1)}
    fr8 = [{k: f8.cell(r_, c).value for k, c in fh8.items()} for r_ in range(h8 + 1, f8.max_row + 1)
           if f8.cell(r_, 1).value]
    today7 = dt.date(2026, 11, 13)
    keys7 = [_dm7.add_months((2026, 11), k) for k in range(6)]
    lab7 = {f"{_D7['month_names'][ym[1] - 1]} {ym[0]}": i for i, ym in enumerate(keys7)}
    bad7 = []
    checked = {"days": 0, "graph": 0, "status": 0}
    for code in (91001, 91002, 91003):
        cons = [gd7.cell(r_, 8).value for r_ in range(2, gd7.max_row + 1)
                if str(gd7.cell(r_, 1).value).startswith(f"{code} —")]
        # перший місяць у «Графіку запасу» — пропорційно дням, що лишилися (18 з 30)
        series = [cons[0] * 30 / (30 - today7.day + 1)] + cons[1:]
        a7, _ = rows_of(zd7, code)
        # 1.18.0 Ф4: склад + «Надходження (замовлено)» з «Графіка запасу» у місяцях приходу
        arr7 = {keys7[k_]: v_ for k_, v_ in enumerate(
            gd7.cell(r_, 6).value for r_ in range(2, gd7.max_row + 1)
            if str(gd7.cell(r_, 1).value).startswith(f"{code} —")) if v_}
        d7, b7 = _dm7.forward_days(zd7.cell(a7, cz7["Остаток на 10.11.2026 Кол-во"]).value or 0, series, today7,
                                   keys7, arr7)
        shown = zd7.cell(a7, cz7["Запасу вистачить, днів"]).value
        checked["days"] += 1
        if shown != (f"> {d7}" if b7 else d7):
            bad7.append((code, "дні", shown, d7, b7))
        for x in (x for x in fr8 if x["Внутренний код ТМЦ"] == code):
            checked["graph"] += 1
            m7 = str(x["Місяць дефіциту"]).split(" – ")[0]   # 1.18.0 Ф3: «перший місяць – останній покритий»
            if abs(series[lab7[m7]] - x["Прогноз списання / міс"]) > 1e-3:
                bad7.append((code, "графік", m7, series[lab7[m7]],
                              x["Прогноз списання / міс"]))
        st7 = str(zd7.cell(a7, cz7["Статус"]).value or "")
        checked["status"] += 1
        if any(x["Внутренний код ТМЦ"] == code for x in fr8) != st7.startswith("Замовити"):
            bad7.append((code, "статус", st7))
    check("1.17.0 етап 7 / тест 8: «Запасу вистачить, днів» = прохід уперед по списанню з «Графік запасу» "
          f"({checked['days']} коди)", not [x for x in bad7 if x[1] == "дні"], str(bad7))
    check("1.17.0 етап 7 / тест 8: «Графік запасу» (списання місяця) = «Прогноз списання / міс» рекомендації "
          f"({checked['graph']} рядків)", checked["graph"] > 0 and not [x for x in bad7 if x[1] == "графік"],
          str(bad7))
    check("1.17.0 етап 7 / тест 8: «Статус» «Замовити…» ⇔ є рекомендація в «Прогнозі закупівель»",
          not [x for x in bad7 if x[1] == "статус"], str(bad7))
    # 1.17.1: BAT/CMD — лише CRLF (cmd із LF-рядками і UTF-8 розбиває команди: «'IR' is not recognized…»)
    import glob as _gl
    bad_eol = []
    for _f in sorted(_gl.glob(os.path.join(ROOT, "*.bat")) + _gl.glob(os.path.join(ROOT, "*.cmd"))):
        _b = open(_f, "rb").read()
        if _b.count(b"\n") != _b.count(b"\r\n") or not _b.endswith(b"\r\n"):
            bad_eol.append(os.path.basename(_f))
    check("1.17.1: усі .bat / .cmd — закінчення рядків CRLF", not bad_eol, str(bad_eol))
    # 1.18.0 Ф0: маніфест source ZIP — без даних користувача, збірок і кешів (tools/make_source_zip.py)
    import importlib.util as _ilu
    _spec = _ilu.spec_from_file_location("msz", os.path.join(ROOT, "tools", "make_source_zip.py"))
    msz = _ilu.module_from_spec(_spec)
    _spec.loader.exec_module(msz)
    fake = os.path.join(tmp, "pkgroot")
    for rel in ("app.py", "engine/x.py", "templates/exceptions.xlsx", "input/README.txt", "input/real.xlsx",
                "output/result_2026-11-27.xlsx", "output/reference_key_1.csv", "logs/foilcast_1.log", "dist/T/T.exe",
                "build/w/a.toc", "engine/__pycache__/x.cpython-312.pyc", "ui_settings.json", "venv_path.txt",
                "tests/reference/zalyshky.xlsx", "tests/fixtures/f.json", "data.xlsx", "~$lock.xlsx",
                "reference_key_2.csv", "settings.json.tmp", "tests/synth.py"):
        _fp = os.path.join(fake, *rel.split("/"))
        os.makedirs(os.path.dirname(_fp), exist_ok=True)
        open(_fp, "w").close()
    inc_f, _ = msz.package_files(fake)
    check("1.18.0 Ф0: маніфест — лише код, шаблон, input/README і тести; дані, збірки, кеші виключено",
          sorted(inc_f) == sorted(["app.py", "engine/x.py", "templates/exceptions.xlsx", "input/README.txt",
                                   "tests/fixtures/f.json", "tests/synth.py"]), str(sorted(inc_f)))
    inc_r, _ = msz.package_files(ROOT)
    bad_r = [r for r in inc_r if msz.excluded(r) or r.split("/")[0] in ("output", "logs", "dist", "build")
             or r.endswith((".pyc", ".log")) or r in ("ui_settings.json", "venv_path.txt")]
    check("1.18.0 Ф0: маніфест проєкту — немає output/, logs/, dist/, build/, кешів, ui_settings.json, venv_path.txt",
          not bad_r and all(x in inc_r for x in msz.REQUIRED), str(bad_r[:5]))
    # ---------------- 1.18.0 Ф1: якість історії списань (синтетичні дані) ----------------
    from foilcast.engine import demand as _dmf
    check("1.18.0 Ф1: month_qty — від'ємне → 0, текст-число читається, порожньо → 0",
          _dmf.month_qty(-95) == 0 and _dmf.month_qty("12") == 12 and _dmf.month_qty(None) == 0
          and _dmf.month_qty(7.5) == 7.5)
    GF = "Материалы - Папір - Фольга - Фольга закупівельна - Тест"
    def sp_file(path, rows):
        w_ = openpyxl.Workbook()
        a_ = w_.active
        for _ in range(4):
            a_.append(["Звіт"])
        a_.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
        for d_, c_, q_ in rows:
            a_.append([d_, c_, "Тест фольга А", q_, GF])
        w_.save(path)
    def fc_avg(path_res, code):
        f_ = openpyxl.load_workbook(path_res)["Прогноз закупівель"]
        h_ = next(r_ for r_ in range(1, 200) if f_.cell(r_, 1).value == "Внутренний код ТМЦ")
        hc = {f_.cell(h_, c).value: c for c in range(1, f_.max_column + 1)}
        rws = [r_ for r_ in range(h_ + 1, f_.max_row + 1) if f_.cell(r_, 1).value == code]
        return [(f_.cell(r_, hc["Сер. списання / міс"]).value, f_.cell(r_, hc["Прогноз списання / міс"]).value)
                for r_ in rws]
    # сторно: жовтень 300 − 400 = −100; останній рух 31.10 — покриття повне
    sp_neg = os.path.join(tmp, "in", "sp_neg.xlsx")
    sp_file(sp_neg, [(D_(2026, 8, 15), 90001, 300), (D_(2026, 9, 15), 90001, 300), (D_(2026, 10, 15), 90001, 300),
                     (D_(2026, 10, 31), 90001, -400)])
    p3 = {k_: p[k_] for k_ in ("zalyshky", "spysano", "dovidnyk")}   # 1.18.0 Ф3: без партій — є рекомендації 90001
    rng = run_processing({**p3, "spysano": sp_neg}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wng = openpyxl.load_workbook(rng["output_path"])
    zng = wng["Зведення"]
    cng = find_cols(zng)
    a_ng, _ = rows_of(zng, 90001)
    check("1.18.0 Ф1: сторно −100 за жовтень — NegativeWriteoff = 1, PartialWriteoffMonth немає (рух до 31.10)",
          rng["problems"].get("NegativeWriteoff") == 1 and "PartialWriteoffMonth" not in rng["problems"],
          str(rng["problems"]))
    check("1.18.0 Ф1: у «Зведенні» колонка «Жовтень 2026» — фактичне −100",
          zng.cell(a_ng, cng["Жовтень 2026"]).value == -100, str(zng.cell(a_ng, cng["Жовтень 2026"]).value))
    av_ng = fc_avg(rng["output_path"], 90001)
    check("1.18.0 Ф1: прогноз не від'ємний — середнє (300 + 300 + 0) / 3 = 200, прогноз місяця ≥ 0",
          av_ng and all(abs(a_ - 200) < 1e-9 and b_ >= 0 for a_, b_ in av_ng), str(av_ng))
    pr_ng = [r_ for r_ in wng["Проблеми"].iter_rows(min_row=2, values_only=True) if r_[11] == "NegativeWriteoff"]
    check("1.18.0 Ф1: NegativeWriteoff 🟡 — код, місяць і значення в «Деталях»",
          pr_ng and pr_ng[0][0].startswith("🟡") and pr_ng[0][9] == 90001 and "Жовтень 2026" in pr_ng[0][10]
          and "-100" in pr_ng[0][10], str(pr_ng))
    cn_ng = {r_[0].value: r_[1].value for r_ in wng["Умови_обробки"].iter_rows()}
    check("1.18.0 Ф1: «Умови_обробки» — «Від'ємні місяці списання» = 1, покриття повне",
          str(cn_ng.get("Від'ємні місяці списання", "")).startswith("1 ")
          and "вивантажено повністю" in str(cn_ng.get("Покриття «Списано»")), str(cn_ng.get("Покриття «Списано»")))
    # неповний місяць: списання до 15.10, дата звіту 10.11 (з Залишків) — попередження, місяць НЕ виключено
    sp_part = os.path.join(tmp, "in", "sp_part.xlsx")
    sp_file(sp_part, [(D_(2026, 8, 15), 90001, 300), (D_(2026, 9, 15), 90001, 300), (D_(2026, 10, 15), 90001, 150)])
    rpt1 = run_processing({**p3, "spysano": sp_part}, out)
    wpt1 = openpyxl.load_workbook(rpt1["output_path"])
    pr_pt = [r_ for r_ in wpt1["Проблеми"].iter_rows(min_row=2, values_only=True) if r_[11] == "PartialWriteoffMonth"]
    check("1.18.0 Ф1: «Списано» до 15.10 при даті звіту 10.11 — PartialWriteoffMonth 🟡 «Жовтень 2026 … до 15.10.2026»",
          len(pr_pt) == 1 and pr_pt[0][0].startswith("🟡") and "Жовтень 2026" in pr_pt[0][10]
          and "15.10.2026" in pr_pt[0][10], str(pr_pt))
    av_pt = fc_avg(rpt1["output_path"], 90001)
    check("1.18.0 Ф1: місяць не виключено — середнє (300 + 300 + 150) / 3 = 250",
          av_pt and all(abs(a_ - 250) < 1e-9 for a_, _b in av_pt), str(av_pt))
    cn_pt = {r_[0].value: r_[1].value for r_ in wpt1["Умови_обробки"].iter_rows()}
    ov_pt = [str(c.value) for row in wpt1["Огляд"].iter_rows() for c in row if c.value]
    check("1.18.0 Ф1: «Умови_обробки» — «Покриття «Списано»» НЕПОВНО; «Огляд» — дія «Перевірити повноту «Списано»»",
          "НЕПОВНО: Жовтень 2026" in str(cn_pt.get("Покриття «Списано»"))
          and any("Перевірити повноту «Списано»: дані до 15.10.2026" in t for t in ov_pt),
          str(cn_pt.get("Покриття «Списано»")))
    sp_tol = os.path.join(tmp, "in", "sp_tol.xlsx")
    sp_file(sp_tol, [(D_(2026, 9, 15), 90001, 300), (D_(2026, 10, 29), 90001, 300)])
    rtol = run_processing({**p, "spysano": sp_tol}, out)
    sp_gap = os.path.join(tmp, "in", "sp_gap.xlsx")
    sp_file(sp_gap, [(D_(2026, 8, 15), 90001, 300), (D_(2026, 9, 20), 90001, 300)])
    rgap = run_processing({**p, "spysano": sp_gap}, out)
    pr_gap = [r_[10] for r_ in openpyxl.load_workbook(rgap["output_path"])["Проблеми"].iter_rows(
        min_row=2, values_only=True) if r_[11] == "PartialWriteoffMonth"]
    check("1.18.0 Ф1: 29.10 у межах допуску 3 дн. — без попередження; до 20.09 — «Вересень 2026 – Жовтень 2026»",
          "PartialWriteoffMonth" not in rtol["problems"] and len(pr_gap) == 1
          and "Вересень 2026 – Жовтень 2026" in pr_gap[0], str((rtol["problems"], pr_gap)))
    # ---------------- 1.18.0 Ф2: пізні заявки в балансі (синтетика, resf6: 90001 600 кг/міс, запас 100) ----------------
    wf2 = openpyxl.load_workbook(resf6["output_path"])
    f2s = wf2["Прогноз закупівель"]
    h2 = next(r_ for r_ in range(1, 200) if f2s.cell(r_, 1).value == "Внутренний код ТМЦ")
    fh2 = {f2s.cell(h2, c).value: c for c in range(1, f2s.max_column + 1)}
    r2 = [{k_: f2s.cell(r_, c).value for k_, c in fh2.items()} for r_ in range(h2 + 1, f2s.max_row + 1)
          if f2s.cell(r_, 1).value == 90001]
    late2 = [x for x in r2 if str(x["Статус"]).startswith("Запізно")]
    check("1.18.0 Ф2: колонка «Нестача до приходу, кг» одразу після «Прихід при заявці в цю дату»",
          fh2.get("Нестача до приходу, кг") == fh2.get("Прихід при заявці в цю дату", -9) + 1, str(list(fh2)))
    check("1.18.0 Ф2: запізнілі заявки 90001 — нестача до приходу від'ємна й червона",
          late2 and all(isinstance(x["Нестача до приходу, кг"], (int, float)) and x["Нестача до приходу, кг"] < 0
                        for x in late2)
          and f2s.cell(h2 + 1, fh2["Нестача до приходу, кг"]).fill.fgColor.rgb.endswith("FFC7CE"),
          str([(x["Місяць дефіциту"], x["Нестача до приходу, кг"]) for x in late2]))
    d2 = wf2["Запас_дані"]
    rows_d2 = [[d2.cell(r_, c).value for c in range(1, 12)] for r_ in range(2, d2.max_row + 1)
               if str(d2.cell(r_, 1).value).startswith("90001 —")]
    arr_m = {x["Прихід при заявці в цю дату"].strftime("%m.%Y") for x in late2}
    check("1.18.0 Ф2: «Запас_дані» 90001 — рекомендовані заявки лише в місяці приходу, до нього запас < страхового",
          all((r_[6] or 0) == 0 for r_ in rows_d2 if r_[3] in ("Листопад 2026", "Грудень 2026"))
          and any(r_[9] < r_[10] for r_ in rows_d2 if r_[3] == "Грудень 2026"),
          str([(r_[3], r_[6], r_[9], r_[10]) for r_ in rows_d2]) + str(arr_m))
    g2 = wf2["Графік запасу"]
    check("1.18.0 Ф2: «Графік запасу» — червоне виділення «Запас із рекомендованими» < страхового (колонка G)",
          any(str(cf.sqref).startswith("G5") for cf in g2.conditional_formatting))
    # ---------------- 1.18.0 Ф3: одна заявка на цикл (resf6) ----------------
    check("1.18.0 Ф3: колонки «Місяць дефіциту» (діапазон) і «Покриває, міс.» поруч",
          fh6.get("Покриває, міс.") == fh6.get("Місяць дефіциту", -9) + 1, str(list(fh6)))
    fp6 = [r_ for r_ in wf6["Оплати_список"].iter_rows(min_row=2, values_only=True)
           if r_[12] == "Прогноз закупівлі" and r_[2] == 90001]
    check("1.18.0 Ф3: «План оплат» — один набір авансів на заявку 90001 (20 / 60 / 20 % від 9300 $)",
          sorted(round(r_[5], 2) for r_ in fp6) == [1860.0, 1860.0, 5580.0], str(fp6))
    par6 = {fs6.cell(r_, 1).value: fs6.cell(r_, 2).value for r_ in range(2, 40) if fs6.cell(r_, 1).value}
    cn6f = {r_[0].value: r_[1].value for r_ in wf6["Умови_обробки"].iter_rows()}
    check("1.18.0 Ф3: параметр «Одна заявка — на скільки місяців наперед» на листі і «Прогноз: Заявка покриває» в «Умови_обробки»",
          str(par6.get("Одна заявка — на скільки місяців наперед", "")).startswith("2 міс.")
          and str(cn6f.get("Прогноз: Заявка покриває", "")).startswith("2 міс."), str(par6.get("Одна заявка — на скільки місяців наперед")))
    # ---------------- 1.18.0 Ф4: дні запасу з датами приходу ----------------
    cn4f = wzf.cell(2, czf["Запасу вистачить, днів"]).comment
    check("1.18.0 Ф4: примітка до «Запасу вистачить, днів» — партії лише в місяці приходу, рекомендовані не враховано",
          cn4f is not None and "лише в місяці свого приходу" in cn4f.text and "Рекомендовані" in cn4f.text)
    rh4 = run_processing({**p, "spysano": spf}, out, overrides={"zayavky": {"today": "2026-11-13"}, "subtotals": "values",
                                                               "purchase_forecast": {"horizon_months": 2}})
    zh4 = openpyxl.load_workbook(rh4["output_path"])["Зведення"]
    ch4 = find_cols(zh4)
    ah4, _ = rows_of(zh4, 90001)
    tc4 = zh4.cell(ah4, ch4["Всього"])
    check("1.18.0 Ф4: горизонт 2 міс. — «Всього» 2100 із приміткою «2 000 кг прийде після горизонту»",
          tc4.value == 2100 and tc4.comment is not None and "2 000 кг прийде після горизонту" in tc4.comment.text,
          str(tc4.comment and tc4.comment.text))
    # ---------------- 1.18.0 Ф5: пороги кольору — за строками постачальника ----------------
    cf5 = [(str(cf.sqref), [r_.formula[0] for r_ in cf.rules]) for cf in wzf.conditional_formatting
           if any(getattr(r_, "operator", None) == "lessThan" for r_ in cf.rules)]
    from openpyxl.utils import get_column_letter as _gcl5
    col5 = _gcl5(czf["Запасу вистачить, днів"])
    rows5 = [x for x in cf5 if x[0].startswith(col5)]
    check("1.18.0 Ф5: «Зведення» — умовне форматування днів запасу з порогами (червоний < жовтий), усі рядки покрито",
          rows5 and all(len(f_) == 2 and int(f_[0]) < int(f_[1]) for _, f_ in rows5), str(cf5))
    cn5 = wzf.cell(2, czf["Запасу вистачить, днів"]).comment
    check("1.18.0 Ф5: примітка — «Пороги — за строками постачальника коду … без постачальника — типові 110 / 150 дн.»",
          cn5 is not None and "за строками постачальника" in cn5.text and "типові 110 / 150 дн." in cn5.text,
          cn5.text if cn5 else "")
    # ---------------- 1.18.0 Ф6: режим специфікації (набір C: 91001 / 91002 — одна специфікація 20 AL × 650 мм) ----------------
    r6s = run_processing(paths_c, os.path.join(c_dir, "out_f6"), overrides={
        "zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"level": "spec"}})
    w6s = openpyxl.load_workbook(r6s["output_path"])
    z6s = w6s["Зведення"]
    c6s = find_cols(z6s)
    got6 = {}
    for code_ in (91001, 91002, 91003):
        a_, _ = rows_of(z6s, code_)
        got6[code_] = (z6s.cell(a_, c6s["Статус"]).value, z6s.cell(a_, c6s["Запасу вистачить, днів"]).value)
    f6s = w6s["Прогноз закупівль" if False else "Прогноз закупівель"]
    h6s = next(r_ for r_ in range(1, 200) if f6s.cell(r_, 1).value == "Внутренний код ТМЦ")
    fh6s = {f6s.cell(h6s, c).value: c for c in range(1, f6s.max_column + 1)}
    rows6s = [{k_: f6s.cell(r_, c).value for k_, c in fh6s.items()} for r_ in range(h6s + 1, f6s.max_row + 1)
              if f6s.cell(r_, 1).value in (91001, 91002)]
    st91 = {got6[91001][0], got6[91002][0]}
    check("1.18.0 Ф6: level=spec — 91001 і 91002 (одна специфікація) мають однаковий день групи і статус «Замовити…»",
          got6[91001][1] == got6[91002][1] and all(str(x).startswith("Замовити") for x in st91), str(got6))
    nt6 = z6s.cell(rows_of(z6s, 91002)[0], c6s["Запасу вистачить, днів"]).comment
    check("1.18.0 Ф6: примітка клітинки днів — «За специфікацією 20 AL × 650 мм (коди: …)»",
          nt6 is not None and "За специфікацією 20 AL × 650 мм" in nt6.text, str(nt6 and nt6.text))
    check("1.18.0 Ф6: лист прогнозу — дні рядків 91001 / 91002 = дням у «Зведенні»",
          all(r_.get("Запасу вистачить, днів (прогноз уперед)") == got6[r_["Внутренний код ТМЦ"]][1] for r_ in rows6s)
          and rows6s, str((rows6s and [(r_["Внутренний код ТМЦ"], r_.get("Запасу вистачить, днів (прогноз уперед)"))
                                       for r_ in rows6s], got6)))
    z6c = openpyxl.load_workbook(r1["output_path"])["Зведення"]
    c6c = find_cols(z6c)
    st6c = [z6c.cell(rows_of(z6c, c_)[0], c6c["Статус"]).value for c_ in (91001, 91002, 91003)]
    check("1.18.0 Ф6: level=code (типово) — статуси 91001 / 91002 / 91003 без «у складі специфікації»",
          not any("специфікації" in str(x) for x in st6c), str(st6c))
    sp6 = [p_ for p_ in r6s["problems"]]
    check("1.18.0 Ф6: SpecPartialPrice — для набору C (ціни є в обох кодах) не виникає", "SpecPartialPrice" not in sp6)
    # код без ціни в групі: 91002 без заявок у файлі → ціни немає
    czy2 = os.path.join(c_dir, "zay_noprice.xlsx")
    c_zay(czy2, [x_ for x_ in zrows if x_["B"] != 91002], SUP)
    r6n = run_processing({**paths_c, "zayavky": czy2}, os.path.join(c_dir, "out_f6n"), overrides={
        "zayavky": {"today": "2026-11-13"}, "purchase_forecast": {"level": "spec"}})
    w6n = openpyxl.load_workbook(r6n["output_path"])
    pr6n = [r_ for r_ in w6n["Проблеми"].iter_rows(min_row=2, values_only=True) if r_[11] == "SpecPartialPrice"]
    f6n = w6n["Прогноз закупівель"]
    sum6n = [[f6n.cell(r_, c).value for c in range(1, 10)] for r_ in range(1, f6n.max_row + 1)
             if str(f6n.cell(r_, 1).value).startswith("20 AL") and f6n.cell(r_, 2).value]
    check("1.18.0 Ф6: SpecPartialPrice 🟡 — у групі 20 AL × 650 мм немає ціни для 91002",
          len(pr6n) == 1 and pr6n[0][0].startswith("🟡") and "91002" in pr6n[0][10], str(pr6n))
    check("1.18.0 Ф6: «Зведено за товщиною / шириною» — «сума неповна: немає ціни для 91002»",
          any("сума неповна: немає ціни для 91002" in str(r_[8]) for r_ in sum6n), str(sum6n))

    # ---------------- 1.18.0 Ф7: єдина дата звіту (системна дата підмінена на 27.11.2026, залишки — 10.11.2026) ----------------
    from foilcast.engine import freshness as _fr7
    from foilcast.engine.processor import _check_days_consistency as _cdc7
    _orig_sys = _fr7.system_today
    try:
        _fr7.system_today = lambda: dt.date(2026, 11, 27)
        r7 = run_processing({**p, "dovidnyk": matching_catalog}, out)
        check("1.18.0 Ф7: дні в Довіднику збігаються з датою залишків 10.11 (системна 27.11) — DaysMismatch немає",
              r7["today"] == dt.date(2026, 11, 10) and "DaysMismatch" not in r7["problems"], str(r7["problems"]))
        r7b = run_processing(p, out)
        check("1.18.0 Ф7: дні з іншої дати (не 10.11) — DaysMismatch є, і в тексті «даті звіту 10.11.2026»",
              r7b["problems"].get("DaysMismatch") == 1, str(r7b["problems"]))
        pr7 = [r_[10] for r_ in openpyxl.load_workbook(r7b["output_path"])["Проблеми"].iter_rows(
            min_row=2, values_only=True) if r_[11] == "DaysMismatch"]
        check("1.18.0 Ф7: текст DaysMismatch — «не дорівнюють даті звіту 10.11.2026»",
              pr7 and "не дорівнюють даті звіту 10.11.2026" in pr7[0], str(pr7))
        # банер «Огляду»
        ov7 = openpyxl.load_workbook(r7["output_path"])["Огляд"]
        b7 = ov7["A3"]
        check("1.18.0 Ф7: «Огляд» — червоний банер «Звіт по залишках на 10.11.2026 (17 дн. тому)… вивантажте свіжі залишки»",
              b7.value and b7.value.startswith("Звіт по залишках на 10.11.2026 (17 дн. тому)")
              and "вивантажте свіжі залишки" in b7.value and b7.fill.fgColor.rgb.endswith("FFC7CE"), str(b7.value))
        # позначка «(дата вже минула)» у «Прогнозі закупівель»: набір C, дата звіту 13.11, системна 01.12
        _fr7.system_today = lambda: dt.date(2026, 12, 1)
        r7c = run_processing(paths_c, os.path.join(c_dir, "out_f7"), overrides={"zayavky": {"today": "2026-11-13"}})
        f7 = openpyxl.load_workbook(r7c["output_path"])["Прогноз закупівель"]
        h7 = next(r_ for r_ in range(1, 200) if f7.cell(r_, 1).value == "Внутренний код ТМЦ")
        hd7 = {f7.cell(h7, c).value: c for c in range(1, f7.max_column + 1)}
        rw7 = [(f7.cell(r_, hd7["Дата заявки (оплата 1-ї частини)"]).value, str(f7.cell(r_, hd7["Статус"]).value))
               for r_ in range(h7 + 1, f7.max_row + 1) if f7.cell(r_, 1).value]
        check("1.18.0 Ф7: рядки з датою заявки раніше 01.12.2026 — «(дата вже минула)», пізніші — без позначки",
              rw7 and any(d_ < dt.datetime(2026, 12, 1) and st_.endswith("(дата вже минула)") for d_, st_ in rw7)
              and any(d_ >= dt.datetime(2026, 12, 1) for d_, _s in rw7)
              and all(st_.endswith("(дата вже минула)") == (d_ < dt.datetime(2026, 12, 1)) for d_, st_ in rw7), str(rw7))
        # системна дата = дата звіту — без банера й позначок
        _fr7.system_today = lambda: dt.date(2026, 11, 13)
        r7d = run_processing(paths_c, os.path.join(c_dir, "out_f7d"), overrides={"zayavky": {"today": "2026-11-13"}})
        w7d = openpyxl.load_workbook(r7d["output_path"])
        f7d = w7d["Прогноз закупівель"]
        st7d = [str(f7d.cell(r_, hd7["Статус"]).value) for r_ in range(h7 + 1, f7d.max_row + 1) if f7d.cell(r_, 1).value]
        check("1.18.0 Ф7: системна дата = дата звіту — банера немає, позначок «(дата вже минула)» немає",
              w7d["Огляд"]["A3"].value is None and st7d and not any("(дата вже минула)" in x for x in st7d),
              str((w7d["Огляд"]["A3"].value, st7d)))
        dates_cmp = [(f7.cell(r_, hd7["Дата заявки (оплата 1-ї частини)"]).value,
                      f7.cell(r_, hd7["Кількість до замовлення"]).value) for r_ in range(h7 + 1, f7.max_row + 1)
                     if f7.cell(r_, 1).value]
        dates_cmp_d = [(f7d.cell(r_, hd7["Дата заявки (оплата 1-ї частини)"]).value,
                        f7d.cell(r_, hd7["Кількість до замовлення"]).value) for r_ in range(h7 + 1, f7d.max_row + 1)
                       if f7d.cell(r_, 1).value]
        check("1.18.0 Ф7: розрахунок прогнозу не залежить від системної дати (дати й кількості збігаються)",
              dates_cmp == dates_cmp_d and dates_cmp, str((dates_cmp, dates_cmp_d)))
        pp7 = w7d["План оплат"]
        check("1.18.0 Ф7: «План оплат» — «сьогодні» лишається TODAY()",
              any(isinstance(c.value, str) and "TODAY()" in c.value for row in pp7.iter_rows() for c in row))
        # пряма перевірка функції: на системну дату 27.11 той самий Довідник давав би розбіжність
        zal7 = {91001: {"v": {"date_in": dt.date(2026, 11, 1)}}}
        dov7 = {91001: {"row": 5, "v": {"days_in": 9, "days_move": None}}}
        pb7a, pb7b = [], []
        _cdc7(zal7, dov7, {"label": "Довідник"}, dt.date(2026, 11, 10), pb7a)
        _cdc7(zal7, dov7, {"label": "Довідник"}, dt.date(2026, 11, 27), pb7b)
        check("1.18.0 Ф7: _check_days_consistency — 01.11 + 9 дн. = дата звіту 10.11 (нема підказки); на 27.11 — була б хибна",
              not pb7a and len(pb7b) == 1)
    finally:
        _fr7.system_today = _orig_sys
    # ---------------- 1.18.0 Ф8: ConsumptionSpike — повні місяці + темп поточного (дата звіту 10.11.2026) ----------------
    def spike_run(name, rows90001, extra=None, over=None):
        f_ = os.path.join(tmp, "in", f"sp_{name}.xlsx")
        base_rows = [(D_(2026, m_, 10), 90002, 10) for m_ in (7, 8, 9, 10)] + list(extra or [])
        sp_file(f_, list(rows90001) + base_rows)
        r_ = run_processing({**p3, "spysano": f_}, out, overrides=over or {})
        w_ = openpyxl.load_workbook(r_["output_path"])
        pr_ = [(x_[9], x_[10]) for x_ in w_["Проблеми"].iter_rows(min_row=2, values_only=True)
               if x_[11] == "ConsumptionSpike"]
        return r_, pr_
    base3 = [(D_(2026, 7, 5), 90001, 100), (D_(2026, 8, 5), 90001, 100), (D_(2026, 9, 5), 90001, 100)]
    r_u, _pu = spike_run("u", base3 + [(D_(2026, 10, 20), 90001, 100)])
    ru_ = {r_[0].value: r_[1].value for r_ in openpyxl.load_workbook(r_u["output_path"])["Умови_обробки"].iter_rows()}
    check("1.18.0 Ф8: «Умови_обробки» — «Різкий ріст списання (ConsumptionSpike)»: 3 повні місяці, поріг +150% (≥ 2,5×), темп",
          "3 повних місяців" in str(ru_.get("Різкий ріст списання (ConsumptionSpike)")) and
          "+150% (≥ 2.5×)" in str(ru_.get("Різкий ріст списання (ConsumptionSpike)")) and
          "за темпом" in str(ru_.get("Різкий ріст списання (ConsumptionSpike)")), str(ru_.get("Різкий ріст списання (ConsumptionSpike)")))
    _, pr_a = spike_run("a", base3 + [(D_(2026, 10, 20), 90001, 400)])
    check("1.18.0 Ф8: останній повний місяць (жовтень) 400 проти середнього липня–вересня 100 (4,0×) — ConsumptionSpike",
          len([x for x in pr_a if x[0] == "90001"]) == 1
          and "Жовтень 2026 (повний місяць) 400 проти середнього 100 за попередні 3 повн. міс. (4.0×)"
          in [x for x in pr_a if x[0] == "90001"][0][1], str(pr_a))
    _, pr_b = spike_run("b", base3 + [(D_(2026, 10, 20), 90001, 150)])
    check("1.18.0 Ф8: жовтень 150 проти 100 (1,5× < 2,5×) — сигналу немає", not [x for x in pr_b if x[0] == "90001"], str(pr_b))
    _, pr_c = spike_run("c", [(D_(2026, 9, 5), 90001, 300), (D_(2026, 10, 20), 90001, 300)])
    check("1.18.0 Ф8: нулі враховано — липень і серпень без списань: середнє (0 + 0 + 300) / 3 = 100, жовтень 300 (3,0×)",
          len([x for x in pr_c if x[0] == "90001"]) == 1 and "проти середнього 100 за попередні 3" in
          [x for x in pr_c if x[0] == "90001"][0][1], str(pr_c))
    _, pr_d = spike_run("d", base3 + [(D_(2026, 10, 20), 90001, 100), (D_(2026, 11, 10), 90001, 150)])
    pace_d = [x for x in pr_d if x[0] == "90001"]
    check("1.18.0 Ф8: поточний місяць — темп 150 за 10 дн. → ≈450 проти 100 (4,5×); повні місяці без сигналу",
          len(pace_d) == 1 and "темп списання за Листопад 2026 (неповний місяць): 150 за 10 дн. → ≈450 за місяць проти середнього "
          "100 за останні 3 повн. міс. (4.5×)" in pace_d[0][1], str(pr_d))
    _, pr_e = spike_run("e", base3 + [(D_(2026, 10, 20), 90001, 100), (D_(2026, 11, 10), 90001, 60)])
    check("1.18.0 Ф8: темп 60 за 10 дн. → ≈180 (< 250) — сигналу немає (раніше неповний місяць порівнювався з повними "
          "без темпу)", not [x for x in pr_e if x[0] == "90001"], str(pr_e))
    _, pr_f = spike_run("f", base3 + [(D_(2026, 10, 20), 90001, 100), (D_(2026, 11, 5), 90001, 200)],
                        extra=[(D_(2026, 11, 10), 90002, 1)])
    check("1.18.0 Ф8: останній рух коду 05.11 за 5 дн. (< 7), але останній рух файла 10.11 — для 90001 темп за днем "
          "файла 10.11 (елапсед 10): 200 за 10 дн. → ≈600 (6,0×)",
          len([x for x in pr_f if x[0] == "90001"]) == 1 and "200 за 10 дн. → ≈600 за місяць" in
          [x for x in pr_f if x[0] == "90001"][0][1], str(pr_f))
    _, pr_g = spike_run("g", base3 + [(D_(2026, 10, 20), 90001, 100), (D_(2026, 11, 5), 90001, 200)])
    check("1.18.0 Ф8: останній рух файла 05.11 (елапсед 5 < 7 дн.) — перевірки темпу немає", not
          [x for x in pr_g if x[0] == "90001"], str(pr_g))
    _, pr_h = spike_run("h", base3 + [(D_(2026, 10, 20), 90001, 100), (D_(2026, 11, 5), 90001, 200)],
                        over={"risk_checks": {"consumption_pace_min_days": 3}})
    check("1.18.0 Ф8: consumption_pace_min_days = 3 — темп 200 за 5 дн. → ≈1200 (12,0×) перевіряється",
          len([x for x in pr_h if x[0] == "90001"]) == 1 and "200 за 5 дн. → ≈1200 за місяць" in
          [x for x in pr_h if x[0] == "90001"][0][1], str(pr_h))
    # ---------------- 1.12.0: D1, D2 ----------------
    from foilcast.engine import freshness
    r_d1 = run_processing(p, out)
    check("D1: дата звіту = дата залишків «Остаток на 10.11.2026» (без --today)",
          r_d1["today"] == dt.date(2026, 11, 10) and "залишків" in r_d1["today_src"], f"{r_d1['today']} {r_d1['today_src']}")
    check("D1: --today має пріоритет над датою залишків", res["today"] == dt.date(2026, 11, 13))
    w_d1 = openpyxl.load_workbook(r_d1["output_path"])
    check("D1: «Огляд» — «Станом на 10.11.2026 — дата залишків…»",
          str(w_d1["Огляд"]["A2"].value).startswith("Станом на 10.11.2026 — дата залишків"))
    cnd = {r_[0].value: r_[1].value for r_ in w_d1["Умови_обробки"].iter_rows()}
    check("D1: «Умови_обробки» — рядки «Дата звіту» і «Дати файлів»",
          str(cnd.get("Дата звіту", "")).startswith("10.11.2026") and "залишки 10.11.2026" in str(cnd.get("Дати файлів")))
    r_sys = run_processing(p, out, overrides={"report_date": {"source": "system"}})
    check("D1: report_date.source = system — системна дата", r_sys["today"] == dt.date.today())
    # без дати в заголовку — системна + StaleFiles
    zal_nd = os.path.join(tmp, "in", "zal_nodate.xlsx")
    znd = openpyxl.load_workbook(p["zalyshky"])
    znd.active["G1"].value = "Остаток на (дата не вказана)"
    znd.save(zal_nd)
    r_nd = run_processing({**p, "zalyshky": zal_nd}, out, overrides={"report_date": {"max_gap_days": 999}})
    check("D1: немає дати в заголовку — системна дата + попередження", r_nd["today"] == dt.date.today()
          and r_nd["problems"].get("StaleFiles") == 1, str(r_nd["problems"]))
    # D2: списання на 30 дн. пізніше за залишки -> StaleFiles; у межах допуску — ні
    sp_new = os.path.join(tmp, "in", "sp_new.xlsx")
    spw = openpyxl.load_workbook(p["spysano"])
    spw.active.append([dt.datetime(2026, 12, 10), 90001, "Тест фольга А", 1, "Материалы - Папір - Фольга"])
    spw.save(sp_new)
    import datetime as _d
    sysgap = abs((_d.date.today() - _d.date(2026, 11, 10)).days) + 1
    r_st = run_processing({**p, "spysano": sp_new}, out, overrides={"report_date": {"max_gap_days": 7}})
    st_msgs = [r_[10] for r_ in openpyxl.load_workbook(r_st["output_path"])["Проблеми"].iter_rows(min_row=2, values_only=True)
               if r_[11] == "StaleFiles"]
    check("D2: списання 10.12 vs залишки 10.11 (30 дн. > 7) — StaleFiles, критично",
          any("Списано у виробництво" in m_ and "30 дн. пізніша" in m_ for m_ in st_msgs), str(st_msgs))
    r_ok = run_processing(p, out, overrides={"report_date": {"max_gap_days": max(40, sysgap)}})
    check("D2: дати в межах допуску — без StaleFiles", "StaleFiles" not in r_ok["problems"], str(r_ok["problems"]))
    w_st = openpyxl.load_workbook(r_st["output_path"])
    check("D2: «Огляд» — перша дія «УВАГА: дати вхідних файлів розходяться»",
          any(str(c.value).startswith("•  УВАГА: дати вхідних файлів") for row in w_st["Огляд"].iter_rows() for c in row))
    old_t = os.path.getmtime(p["zayavky"])
    os.utime(p["zayavky"], (old_t, _d.datetime(2026, 9, 1).timestamp()))
    r_zo = run_processing(p, out, overrides={"report_date": {"max_gap_days": 7}})
    os.utime(p["zayavky"], (old_t, old_t))
    zmsg = [r_[10] for r_ in openpyxl.load_workbook(r_zo["output_path"])["Проблеми"].iter_rows(min_row=2, values_only=True)
            if r_[11] == "StaleFiles" and "Заявки" in str(r_[10])]
    check("D2: файл заявок збережено 01.09 (70 дн. раніше залишків) — StaleFiles «файл застарілий»",
          zmsg and "70 дн. раніша" in zmsg[0] and "застарілий" in zmsg[0], str(zmsg))
    pc_st = precheck.check({**p, "spysano": sp_new}, load_effective()[0])
    check("D2: перевірка перед запуском — ⚠ у картці «Списано»",
          pc_st["spysano"]["issues"].get("StaleFiles") == 1 and pc_st["spysano"].get("stale"), str(pc_st["spysano"]))

    # ---------------- 1.12.0: D3 еталон ----------------
    from foilcast.engine import reference
    ref_dir = os.path.join(tmp, "ref")
    key = os.path.join(tmp, "keys", "key.csv")
    rr = reference.create({**paths_c, "zayavky": czy}, ref_dir, key_path=key)
    check("D3: еталон створено (файли, налаштування, digest.json)", all(
        os.path.isfile(os.path.join(ref_dir, f)) for f in ("zalyshky.xlsx", "spysano.xlsx", "dovidnyk.xlsx",
                                                           "zayavky.xlsx", "settings.json", "digest.json")))
    check("D3: ключ кодів — поза теками еталона", os.path.isfile(key) and not os.path.isfile(os.path.join(ref_dir, "key.csv")))
    leaks = []
    for f_ in ("zalyshky.xlsx", "spysano.xlsx", "dovidnyk.xlsx", "zayavky.xlsx"):
        for ws_ in openpyxl.load_workbook(os.path.join(ref_dir, f_), data_only=True).worksheets:
            for row in ws_.iter_rows(values_only=True):
                for v_ in row:
                    if v_ in (91001, 91002, 91003, "Постачальник А", "Постачальник Б") or (
                            isinstance(v_, str) and (" A" == v_[-2:] or " B" == v_[-2:])):
                        leaks.append((f_, v_))
    check("D3: у еталоні немає справжніх кодів, назв, постачальників", not leaks, str(leaks[:5]))
    anz = openpyxl.load_workbook(os.path.join(ref_dir, "zayavky.xlsx"), data_only=True)
    check("D3: назви знеособлено зі збереженням специфікації («Матеріал N 20 AL 650 мм»)",
          str(anz.active[ZC("C3")].value).startswith("Матеріал ") and str(anz.active[ZC("C3")].value).endswith("20 AL 650 мм"))
    check("D3: суми × 1,37; постачальник → «Постачальник N»; лист «Постачальники» знеособлено",
          anz.active[ZC("F3")].value == 13700 and anz.active[ZC("V3")].value == "Постачальник 1"
          and anz["Постачальники"]["A2"].value in ("Постачальник 1", "Постачальник 2"))
    cmp_ = reference.compare(ref_dir)
    check("D3: повторна обробка = еталон (PASS)", cmp_["status"] == "PASS", str(cmp_["diffs"][:3]))
    import json as _js
    dpath = os.path.join(ref_dir, "digest.json")
    dj = _js.load(open(dpath, encoding="utf-8"))
    dj["digest"]["kpi"]["deficit"] += 5
    dj["digest"]["payments"] = dj["digest"]["payments"][1:]
    _js.dump(dj, open(dpath, "w", encoding="utf-8"), ensure_ascii=False)
    cmp2 = reference.compare(ref_dir)
    check("D3: зміна результату — FAIL з переліком відмінностей",
          cmp2["status"] == "FAIL" and any("/kpi/deficit" in d_ for d_ in cmp2["diffs"])
          and any("/payments" in d_ for d_ in cmp2["diffs"]), str(cmp2["diffs"][:4]))
    check("D3: без еталона — NOT RUN", reference.compare(os.path.join(tmp, "немає"))["status"] == "NOT RUN")

    # 1.19.0: нові колонки файла заявок, валюта USD/EUR, маршрут і поділ «У дорозі» (синтетичні дані)
    _t119(tmp, p)
    # 1.21.0: 50/50, ручні планові дати, пріоритет строків, профіль «Лаки»
    _t121(tmp, p)
    # 1.22.0: націнка посередника Intermediary
    _t122(tmp, p)
    # 1.23.0: план оплат фольга + лаки, міграція settings.json, діагностика, нейтральні види оплат, --selftest
    _t123(tmp, p)
    # 1.24.0: «Що змінилося» — % націнки; коди без групи; правила шаблону, що не застосовано
    _t124(tmp, p)
    # 1.24.1: лаки — оплачена партія без суми у файлі; без OutsideRoot
    _t1241(tmp, p)
    # 1.25.0: 2-га частина (60%) — від фактичної кількості
    _t125(tmp, p)
    _t126(tmp, p)
    _t127(tmp, p)
    _t130(tmp, p)
    _t131(tmp, p)
    _t1331(tmp, p)

    from foilcast.engine import VERSION
    from foilcast.engine.history import HISTORY, as_markdown
    check("history: перша версія = VERSION", HISTORY[0][0] == VERSION)
    check("history: дати релізу РРРР-ММ-ДД, версії не повторюються",
          all(len(d) == 10 and d[4] == "-" for _, d, _ in HISTORY) and len({v for v, _, _ in HISTORY}) == len(HISTORY))
    with open(os.path.join(ROOT, "CHANGELOG.md"), encoding="utf-8") as fh:
        check("CHANGELOG.md згенеровано з engine/history.py", fh.read() == as_markdown())

    try:
        run_processing(p, out, overrides={"zayavky": {"today": "13/13/2026"}})
        check("today невірна -> ProcessingError", False)
    except ProcessingError:
        check("today невірна -> ProcessingError", True)

    n_fail = sum(1 for _, ok, _ in RESULTS if not ok)
    print(f"\nРАЗОМ: {len(RESULTS) - n_fail}/{len(RESULTS)} PASS (синтетичні дані, тимчасова папка {tmp})")
    return 1 if n_fail else 0


def _split_col(ws, group, cur):
    """1.20.0: номер колонки «group / cur» у «Зведенні» (група — рядок 1, об'єднано над валютами; валюта — рядок 2)."""
    for m in ws.merged_cells.ranges:
        if m.min_row == 1 and ws.cell(1, m.min_col).value == group:
            for c in range(m.min_col, m.max_col + 1):
                if ws.cell(2, c).value == cur:
                    return c
    for c in range(1, ws.max_column + 1):
        if ws.cell(1, c).value == group and ws.cell(2, c).value == cur:
            return c
    return None


def _t119(tmp, p):
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d119 = os.path.join(tmp, "t119")
    os.makedirs(d119, exist_ok=True)

    def mk(path, rows, fx=None, sup=None):
        w = openpyxl.Workbook()
        a_ = w.active
        a_.title = zf.SHEET
        a_.append(["Заявки"])
        a_.append([c[1] for c in zf.COLS])
        for rr in rows:
            a_.append([rr.get(k) for k in zf.KEYS])
        sh_ = w.create_sheet(zf.SUPPLIERS)
        sh_.append([c[1] for c in zf.SUP_COLS])
        for sr in (sup if sup is not None else SUP119):
            sh_.append([sr.get(k) for k, _t, _w in zf.SUP_COLS])
        if fx is not None:
            pw = w.create_sheet(zf.PARAMS)
            pw.append(["Параметр", "Днів", "Ключ"])
            pw.append(["Курс", fx, zf.FX_KEY])
        w.save(path + ".src.xlsx")
        info = zf.build(path + ".src.xlsx", path, 20)
        os.remove(path + ".src.xlsx")
        return info

    SUP119 = [{"name": "Китай Фольга", "country": "China", "contract": "CN-PL 10/23", "route": "Море + Європа",
               "s1": 20, "s2": 60, "s3": 20},
              {"name": "Європа Фольга", "country": "Poland", "contract": "PL-7", "route": "Європа",
               "s1": 20, "s2": 60, "s3": 20}]
    base = {"A": D_(2026, 8, 1), "C": "Фольга 20 AL 650 мм", "D": 1000, "F": 10000, "V": "Китай Фольга",
            "H": D_(2026, 8, 5)}
    rows = [
        dict(base, B=96001, J=D_(2026, 10, 1), pl_plan=D_(2026, 12, 20), uktzed="7607119000", ord1="ВН-1",
             ord2="SUP-1", terms_sp="FOB Шанхай", terms_uk="FCA Гданськ", unit="кг"),          # 3 пливе
        dict(base, B=96002, J=D_(2026, 10, 1), pl_plan=D_(2026, 11, 10), pl_fact=D_(2026, 11, 9),
             eu_disp=D_(2026, 11, 12)),                                                     # 4 прибула — їде
        dict(base, B=96003, V="Європа Фольга", J=D_(2026, 10, 1), pl_plan=D_(2026, 12, 1)),  # 5 Європа, дата ігнор.
        dict(base, B=96004, H=None, cur="EUR"),                                              # 6 EUR
        dict(base, B=96005, J=D_(2026, 10, 1)),                                              # 7 пливе без дати
        dict(base, B=96006, H=None, unit="м"),                                               # 8 не кг
        dict(base, B=96007, H=None, cur="CHF"),                                              # 9 невідома валюта
        dict(base, B=96009, J=D_(2026, 10, 1), pl_plan=D_(2026, 11, 5)),                    # 10 план минув, факту нема
        dict(base, B=96010, J=D_(2026, 10, 1), pl_fact=D_(2026, 11, 9), eu_disp=D_(2026, 11, 2)),  # 11 дати навпаки
        dict(base, B=96011, H=None, cur="UAH", F=40000),                                     # 12 UAH
    ]
    zp = os.path.join(d119, "zay119.xlsx")
    info = mk(zp, rows, fx=1.1)
    zv = openpyxl.load_workbook(zp, data_only=True).active
    L = zf.L
    check("1.19.0: файл — Країна / Контракт / Маршрут з довідника (кеш формул)",
          [zv[f"{L[k]}3"].value for k in ("country", "contract", "route")] == ["China", "CN-PL 10/23", "Море + Європа"]
          and [zv[f"{L[k]}5"].value for k in ("country", "contract", "route")] == ["Poland", "PL-7", "Європа"],
          str([zv[f"{L[k]}5"].value for k in ("country", "contract", "route")]))
    check("1.19.0: файл — Ціна за од. виміру = сума / планова кількість = 10", zv[f"{L['price']}3"].value == 10)
    check("1.19.0: файл — введені УКТЗЕД, ідентифікатори, умови доставки, од. виміру перенесено",
          [zv[f"{L[k]}3"].value for k in ("uktzed", "ord1", "ord2", "terms_sp", "terms_uk", "unit")]
          == ["7607119000", "ВН-1", "SUP-1", "FOB Шанхай", "FCA Гданськ", "кг"])
    check("1.20.0: файл — «Фактична дата прибуття в Польщу» і «Фактична дата відправлення Європою» перенесено, "
          "стоять після планової дати в Польщу",
          zv[f"{L['pl_fact']}4"].value == D_(2026, 11, 9) and zv[f"{L['eu_disp']}4"].value == D_(2026, 11, 12)
          and KEYS_ORDER_OK(zf))
    check("1.19.0: файл — курс EUR → USD з листа «Параметри» перенесено (1,1, довідково); 1 рядок у EUR",
          info["fx_eur"] == 1.1 and info["eur_rows"] == 1, str(info))
    zf_ = openpyxl.load_workbook(zp).active
    check("1.19.0: файл — Країна / Контракт / Маршрут / Ціна — формули, захищені; Валюта, дати Польщі — введення",
          all(str(zf_[f"{L[k]}3"].value).startswith("=") and zf_[f"{L[k]}3"].protection.locked
              for k in ("country", "contract", "route", "price"))
          and all(not zf_[f"{L[k]}3"].protection.locked for k in ("cur", "pl_plan", "pl_fact", "eu_disp")))
    check("1.20.0: файл — валюта: список USD,EUR,UAH; маршрут у довіднику: Море + Європа, Європа, Україна",
          any(d.formula1 == '"USD,EUR,UAH"' and L["cur"] + "3" in str(d.sqref) for d in zf_.data_validations.dataValidation)
          and any("Україна" in str(d.formula1)
                  for d in openpyxl.load_workbook(zp)[zf.SUPPLIERS].data_validations.dataValidation))
    r = run_processing({**p, "zayavky": zp}, os.path.join(d119, "out"), overrides={"zayavky": {"today": "2026-11-13"}})
    wb = openpyxl.load_workbook(r["output_path"])
    ws = wb["Зведення"]
    cz = find_cols(ws)

    def cell(code, name, cur=None):
        it, bs = rows_of(ws, code)
        col = _split_col(ws, name, cur) if cur else cz[name]
        return ws.cell(it, col).value

    check("1.19.0: 96001 — «У дорозі (пливе)» = 1000, «Планова дата поставки в Європу» = 20.12.2026",
          cell(96001, "У дорозі (пливе)") == 1000 and cell(96001, "У дорозі (їде Європою)") is None
          and cell(96001, "Планова дата поставки в Європу") == D_(2026, 12, 20))
    check("1.20.0: 96002 — фактична дата прибуття в Польщу 09.11 ≤ сьогодні → «У дорозі (їде Європою)» = 1000",
          cell(96002, "У дорозі (їде Європою)") == 1000 and cell(96002, "У дорозі (пливе)") is None)
    check("0.7.0: 96009 — планова дата в Польщу 05.11 минула, фактичної немає → «Очікує транспорту для перевезення Європою» "
          "(раніше — «пливе»), ZPolandArrivalNotConfirmed",
          cell(96009, "Очікує транспорту для перевезення Європою") == 1000 and cell(96009, "У дорозі (пливе)") is None
          and r["problems"].get("ZPolandArrivalNotConfirmed") == 1,
          str(r["problems"]))
    check("1.20.0: 96010 — відправлення Європою 02.11 раніше прибуття в Польщу 09.11 → ZEuDateOrder; партія «їде»",
          r["problems"].get("ZEuDateOrder") == 1 and cell(96010, "У дорозі (їде Європою)") == 1000)
    check("1.19.0: 96003 — маршрут «Європа» → одразу «їде Європою», дата в Польщу не виводиться (ZPolandPlanIgnored)",
          cell(96003, "У дорозі (їде Європою)") == 1000 and cell(96003, "Планова дата поставки в Європу") is None
          and r["problems"].get("ZPolandPlanIgnored") == 1, str(r["problems"]))
    check("1.20.0: «Зведення» — є USD, EUR, UAH: «1-ша частина» над підколонками USD / EUR / UAH",
          all(_split_col(ws, "1-ша частина (Intermediary - виробник)", c) for c in ("USD", "EUR", "UAH"))
          and _split_col(ws, "Загальна вартість (факт / план) (Intermediary - виробник)", "EUR") is not None)
    check("1.20.0: 96004 — EUR без перерахунку: «Загальна вартість / EUR» = 10000, «1-ша частина / EUR» = 2000, "
          "у USD — порожньо",
          cell(96004, "Загальна вартість (факт / план) (Intermediary - виробник)", "EUR") == 10000
          and cell(96004, "1-ша частина (Intermediary - виробник)", "EUR") == 2000
          and cell(96004, "1-ша частина (Intermediary - виробник)", "USD") is None,
          str((cell(96004, "Загальна вартість (факт / план) (Intermediary - виробник)", "EUR"), cell(96004, "1-ша частина (Intermediary - виробник)", "EUR"))))
    check("1.20.0: 96011 — UAH: «1-ша частина / UAH» = 40000 × 20 % = 8000",
          cell(96011, "1-ша частина (Intermediary - виробник)", "UAH") == 8000)
    check("1.20.0: 96001 — USD: «2-га частина / USD» порожньо (60 % оплачено), «Залишкова сума / USD» = 2000",
          cell(96001, "2-га частина (Intermediary - виробник)", "USD") is None
          and cell(96001, "Завершальна оплата (Intermediary - виробник)", "USD") == 2000)
    check("1.19.0: 96005 — пливе без дати в Польщу → ZNoPolandPlan", r["problems"].get("ZNoPolandPlan") == 1
          and cell(96005, "У дорозі (пливе)") == 1000)
    check("1.20.0: 96006 — од. виміру «м» → ZUnitNotKg; 96007 — CHF → ZBadCurrency, вартість не виведено",
          r["problems"].get("ZUnitNotKg") == 1 and r["problems"].get("ZBadCurrency") == 1
          and all(cell(96007, "Загальна вартість (факт / план) (Intermediary - виробник)", c) is None for c in ("USD", "EUR", "UAH")),
          str(r["problems"]))
    check("1.20.0: ZNoFxRate більше немає (кожна валюта окремо)", "ZNoFxRate" not in r["problems"])
    ta = cz["Всього"]
    it2, _b = rows_of(ws, 96002)
    check("1.19.0: «Всього» включає «У дорозі (їде Європою)»",
          openpyxl.utils.get_column_letter(cz["У дорозі (їде Європою)"]) + str(it2) in str(ws.cell(it2, ta).value))
    pl = [x for x in wb["Оплати_список"].iter_rows(min_row=2, values_only=True) if x[2] == 96004]
    check("1.20.0: «Оплати_список» — платіж EUR-партії в EUR (20 % від 10000 = 2000, колонка «Валюта» = EUR)",
          any(x[0] == "1-ша частина" and x[5] == 2000 and x[14] == "EUR" for x in pl), str(pl[:2]))
    pw_ = wb["План оплат"]
    from foilcast.engine.payplan import R_TOTAL, R_OVERDUE
    tot = [pw_.cell(R_TOTAL, c).value for c in (2, 3, 4)]
    check("1.20.0: «План оплат» — «Разом до оплати» окремо USD / EUR / UAH (критерій валюти у SUMIFS)",
          all(isinstance(v, str) and f'"{c}")' in v for v, c in zip(tot, ("USD", "EUR", "UAH")))
          and '"EUR"' in str(pw_.cell(R_OVERDUE, 3).value), str(tot))
    check("1.20.0: «План оплат» — окремий графік для кожної валюти (3 діаграми)", len(pw_._charts) == 3,
          str(len(pw_._charts)))
    ov = wb["Огляд"]
    tile = str(ov.cell(5, 3).value or "")
    check("1.20.0: «Огляд» — картка «Прострочено» за валютами («… $ · … €»)",
          "$" in tile and ("€" in tile or "грн" in tile), tile)
    uo = {a: b for a, b in wb["Умови_обробки"].iter_rows(min_row=1, max_col=2, values_only=True) if a}
    check("1.20.0: «Умови_обробки» — валюта партії, маршрут і строки, поділ «У дорозі» описано",
          "Валюта партії" in uo and "У дорозі: пливе / їде Європою" in uo and "Маршрут і строки" in uo)
    # 1.20.0: видимість попереджень
    r2 = run_processing({**p, "zayavky": zp}, os.path.join(d119, "out_vis"),
                        overrides={"zayavky": {"today": "2026-11-13"},
                                   "problems_visibility": {"ZUnitNotKg": {"app": False, "file": True},
                                                           "ZBadCurrency": {"app": True, "file": False}}})
    pr = [x[2] if len(x) > 2 else None for x in openpyxl.load_workbook(r2["output_path"])["Проблеми"].iter_rows(
        min_row=2, values_only=True)]
    shp = openpyxl.load_workbook(r2["output_path"])["Проблеми"]
    hdrp = [c.value for c in shp[1]]
    kinds = {row[hdrp.index("Тип")] if "Тип" in hdrp else None for row in shp.iter_rows(min_row=2, values_only=True)}
    allvals = {v for row in shp.iter_rows(min_row=2, values_only=True) for v in row}
    check("1.20.0: видимість — ZUnitNotKg лише у файлі (немає в результаті для програми, є на «Проблеми»)",
          "ZUnitNotKg" not in r2["problems"] and r2["problems_hidden"].get("ZUnitNotKg") == 1
          and any("ZUnitNotKg" in str(v) or "од. виміру партії" in str(v) for v in allvals), str(r2["problems_hidden"]))
    check("1.20.0: видимість — ZBadCurrency лише у програмі (є в результаті, немає на «Проблеми»)",
          r2["problems"].get("ZBadCurrency") == 1 and not any("не підтримується" in str(v) for v in allvals))
    from foilcast.engine import problem_info as _PI
    cat = {k for k, *_ in _PI.catalog()}
    check("1.20.0: перелік попереджень для налаштувань містить нові коди", {"ZLeadByFolder", "ZEuDateOrder",
          "ZPolandArrivalNotConfirmed", "ZMultiBatch"} <= cat)
    from foilcast.engine.settings import save_problems_visibility, load_effective as _le
    sp_ = os.path.join(d119, "settings_vis.json")
    import shutil as _sh
    _sh.copy(os.environ["FOILCAST_SETTINGS_PATH"], sp_)
    save_problems_visibility({"ZMultiBatch": {"app": False, "file": True}, "ZArrived": {"app": True, "file": True}}, sp_)
    check("1.20.0: save_problems_visibility — записано лише відхилення від типових",
          _le(sp_)[0]["problems_visibility"] == {"ZMultiBatch": {"app": False, "file": True}})
    # 1.20.0: строки й маршрут за коренем папки «Группа ТМЦ»
    from foilcast.engine import exceptions as exm
    exf = os.path.join(d119, "ex_leads.xlsx")
    exm.write_template(exf)
    exw = openpyxl.load_workbook(exf)
    lw = exw[exm.LEAD_SHEET]
    lw.cell(3, 4, 30)   # європейська закупівельна: виготовлення 30
    lw.cell(3, 5, 20)   # доставка 20
    exw.save(exf)
    rules_, _w = exm.load_leads(exf)
    g_eu = "Материалы - Папір - Фольга - Фольга закупівельна - європейська - 20 AL"
    g_ua = "Материалы - Папір - Фольга - Фольга закупівельна - китайська /трейдер/ - 12 AL"
    g_cn = "Материалы - Папір - Фольга - Фольга закупівельна - китайська - 20 AL"
    check("1.20.0: «Строки за папками» — китайська 50 + 60; «китайська /трейдер/» не плутається з «китайська»",
          exm.match_lead(g_cn, rules_, " - ")["production_days"] == 50
          and exm.match_lead(g_ua, rules_, " - ")["origin"].startswith("Китай (трейд")
          and exm.match_lead(g_eu, rules_, " - ")["production_days"] == 30)
    zal2 = os.path.join(d119, "zal_eu.xlsx")
    zw = openpyxl.load_workbook(p["zalyshky"])
    zw.active.append([96020, "Тест EU фольга", g_eu, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 10, 5, 50, 0, 0, 10, 50])
    zw.save(zal2)
    zp2 = os.path.join(d119, "zay_eu.xlsx")
    mk(zp2, [dict(base, B=96020, V=None, H=D_(2026, 9, 1), J=D_(2026, 10, 20))], sup=[])
    r3 = run_processing({**p, "zalyshky": zal2, "zayavky": zp2}, os.path.join(d119, "out_eu"),
                        overrides={"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf})
    ws3 = openpyxl.load_workbook(r3["output_path"])["Зведення"]
    c3 = find_cols(ws3)
    it3, _ = rows_of(ws3, 96020)
    check("1.20.0: папка «європейська» (без постачальника) → маршрут «Європа»: одразу «їде Європою», ZNoPolandPlan немає",
          ws3.cell(it3, c3["У дорозі (їде Європою)"]).value == 1000 and "ZNoPolandPlan" not in r3["problems"],
          str(r3["problems"]))
    check("1.20.0: строки папки — виготовлення 01.09 + 30 = 01.10, поставка 20.10 + 20 = 09.11; ZLeadByFolder",
          ws3.cell(it3, c3["Орієнтовна дата поставки"]).value == D_(2026, 11, 9)
          and r3["problems"].get("ZLeadByFolder", 0) >= 1, str(ws3.cell(it3, c3["Орієнтовна дата поставки"]).value))
    # міграція файла 1.16.0–1.18.1 (старий порядок, старий лист «Постачальники») -> 1.20.0
    old = os.path.join(d119, "old.xlsx")
    ow = openpyxl.Workbook()
    oa = ow.active
    oa.title = zf.SHEET
    oa.append(["Заявки"])
    oa.append([c[1] for c in zf.LEGACY_COLS])
    lrow = [D_(2026, 10, 30), 72624, "Тест фольга", 10000, None, 107100, None, D_(2026, 7, 5), None,
            D_(2026, 8, 28), None, None, 11000, None, None, None, None, None, None, None, None, "Старий П", 25]
    oa.append(lrow)
    os_ = ow.create_sheet(zf.SUPPLIERS)
    os_.append(zf.LEGACY_SUP_TITLES)
    os_.append(["Старий П", 20, 60, 20, None, None, None, None, 500, "к"])
    ow.save(old)
    mig = os.path.join(d119, "old_mig.xlsx")
    zf.build(old, mig, 10)
    mv = openpyxl.load_workbook(mig, data_only=True)
    ma = mv.active
    vals = {k: ma[f"{L[k]}3"].value for k in ("A", "B", "C", "D", "F", "H", "J", "M", "V", "W", "route", "cur")}
    check("1.20.0: міграція 1.16–1.18 → 1.20.0: дані на нових місцях, маршрут порожній (визначить програма), "
          "валюта порожня (= USD)",
          vals == {"A": D_(2026, 10, 30), "B": 72624, "C": "Тест фольга", "D": 10000, "F": 107100, "H": D_(2026, 7, 5),
                   "J": D_(2026, 8, 28), "M": 11000, "V": "Старий П", "W": 25, "route": None, "cur": None},
          str(vals))
    sup_r = [c.value for c in mv[zf.SUPPLIERS][2]]
    check("1.19.0: міграція — лист «Постачальники»: частки і мін. партія на нових місцях, країна/контракт порожні",
          sup_r[:5] == ["Старий П", None, None, None, 20] and sup_r[11] == 500, str(sup_r))
    # міграція 1.19.0 -> 1.20.0 (заповнений файл: дані зберігаються, нові колонки додаються порожніми)
    m19 = os.path.join(d119, "f119.xlsx")
    w19 = openpyxl.Workbook()
    a19 = w19.active
    a19.title = zf.SHEET
    a19.append(["Заявки"])
    cols19 = [c for c in zf.COLS if c[0] not in ("pl_fact", "eu_disp")]
    a19.append([c[1] for c in cols19])
    r19 = dict(base, B=97001, J=D_(2026, 10, 1), pl_plan=D_(2026, 12, 1), cur="EUR", terms_uk="FCA")
    a19.append([r19.get(c[0]) for c in cols19])
    w19.save(m19)
    m20 = os.path.join(d119, "f120.xlsx")
    zf.build(m19, m20, 10)
    a20 = openpyxl.load_workbook(m20, data_only=True).active
    check("1.20.0: міграція заповненого файла 1.19.0 → 1.20.0: дані на місці, нові колонки порожні",
          a20[f"{L['B']}3"].value == 97001 and a20[f"{L['pl_plan']}3"].value == D_(2026, 12, 1)
          and a20[f"{L['cur']}3"].value == "EUR" and a20[f"{L['terms_uk']}3"].value == "FCA"
          and a20[f"{L['pl_fact']}3"].value is None and a20[f"{L['eu_disp']}3"].value is None
          and [c.value for c in a20[2]][:len(zf.COLS)] == [c[1] for c in zf.COLS])
    # layout старого settings.json (z:in_transit) -> три нові колонки
    from foilcast.engine import writer as _w
    lay = _w._layout({"layout": [{"title": "", "columns": [{"id": "z:qty"}, {"id": "z:in_transit", "width": 9}]}]})
    check("1.19.0 / 0.7.0: старий layout з z:in_transit → z:in_transit_sea, z:awaiting_eu, z:in_transit_eu, z:eu_plan",
          [c["id"] for c in lay[0]["columns"]][:5] == ["z:qty", "z:in_transit_sea", "z:awaiting_eu", "z:in_transit_eu", "z:eu_plan"])


def _t121(tmp, p):
    from foilcast.engine import zayavky_file as zf, exceptions as exm
    D_ = dt.datetime
    d = os.path.join(tmp, "t121")
    os.makedirs(d, exist_ok=True)

    def src_file(path, cols, rows, sups=(), formula_i=None):
        w = openpyxl.Workbook()
        a_ = w.active
        a_.title = zf.SHEET
        a_.append(["Заявки"])
        a_.append([c[1] for c in cols])
        keys = [c[0] for c in cols]
        for i_, rr in enumerate(rows):
            vals = [rr.get(k) for k in keys]
            if formula_i and "I" in keys and "I" not in rr:
                vals[keys.index("I")] = f"=A{i_ + 3}+20"
            a_.append(vals)
        sh_ = w.create_sheet(zf.SUPPLIERS)
        sh_.append([c[1] for c in zf.SUP_COLS])
        for sr in sups:
            sh_.append([sr.get(k) for k, _t, _w in zf.SUP_COLS])
        w.save(path)

    # --- 50/50 (фольга) ---
    base = {"A": D_(2026, 8, 1), "C": "Фольга 20 AL 650 мм", "D": 1000, "F": 10000, "V": "П 50/50"}
    rows = [dict(base, B=97101, H=D_(2026, 8, 5)),                        # 05.08 + 50 = 24.09 ≤ 13.11: склад, не опл.
            dict(base, B=97102, H=D_(2026, 8, 5), J=D_(2026, 10, 1)),     # 2-га (завершальна) оплачена — у дорозі
            dict(base, B=97103, H=D_(2026, 11, 1))]                       # 01.11 + 50 = 21.12 — у виробництві
    sp = os.path.join(d, "z5050_src.xlsx")
    src_file(sp, zf.COLS, rows, [{"name": "П 50/50", "route": "Європа", "s1": 50, "s2": 50, "s3": 0}])
    zp = os.path.join(d, "z5050.xlsx")
    zf.build(sp, zp, 20, profile="foil")
    zv = openpyxl.load_workbook(zp, data_only=True).active
    L = zf.L
    check("1.21.0: файл 50/50 — 1-ша = 5000, 2-га = 5000, залишкова = 0; «Дата завершальної оплати» = дата виготовлення",
          zv[f"{L['G']}3"].value == 5000 and zv[f"{L['K']}3"].value == 5000 and zv[f"{L['P']}3"].value == 0
          and zv[f"{L['O']}3"].value == D_(2026, 9, 24), str([zv[f"{L[k]}3"].value for k in "GKPO"]))
    hz = openpyxl.load_workbook(zp)
    check("1.21.0/1.30.0: файл — лист «Як заповнювати» (кроки 0–6) і планові дати не заблоковані",
          "Як заповнювати" in hz.sheetnames and sum(str(r_[0]).startswith("Крок ") for r_ in hz["Як заповнювати"].iter_rows(values_only=True)) == 7
          and not hz.active[f"{L['I']}3"].protection.locked and not hz.active[f"{L['L']}3"].protection.locked)
    r = run_processing({**p, "zayavky": zp}, os.path.join(d, "o5050"), overrides={"zayavky": {"today": "2026-11-13"}})
    wb = openpyxl.load_workbook(r["output_path"])
    ws = wb["Зведення"]
    cz = find_cols(ws)

    def v(code, name):
        it, _b = rows_of(ws, code)
        return ws.cell(it, cz[name]).value
    check("1.21.0: 50/50 — 1-шу оплачено, дата виготовлення настала: «Склад постачальника», «Завершальна оплата» "
          "= 5000 з датою 24.09, «2-га частина» і «Планова дата 60%» порожні",
          v(97101, "Склад постачальника") == 1000 and v(97101, "Завершальна оплата (Intermediary - виробник), $") == 5000
          and v(97101, "Дата завершальної оплати (планова)") == D_(2026, 9, 24)
          and v(97101, "2-га частина (Intermediary - виробник), $") is None and v(97101, "Планова дата оплати 2-ї частини") is None,
          str([v(97101, n_) for n_ in ("Склад постачальника", "Завершальна оплата (Intermediary - виробник), $",
                                       "Дата завершальної оплати (планова)", "2-га частина (Intermediary - виробник), $")]))
    check("1.21.0: 50/50 — завершальну (2-гу) оплачено → «У дорозі (їде Європою)», неоплачено = 0",
          v(97102, "У дорозі (їде Європою)") == 1000 and v(97102, "Неоплачено (Intermediary - виробник), $") == 0
          and v(97102, "Завершальна оплата (Intermediary - виробник), $") is None,
          str([v(97102, n_) for n_ in ("У дорозі (їде Європою)", "Неоплачено (Intermediary - виробник), $", "Завершальна оплата (Intermediary - виробник), $")]))
    check("1.21.0: 50/50 — 1-шу оплачено, виготовлення 21.12 ще не настало → «У виробництві»",
          v(97103, "У виробництві") == 1000)
    ol = [x for x in wb["Оплати_список"].iter_rows(min_row=2, values_only=True) if x[2] in (97101, 97103)]
    check("1.21.0: «Оплати_список» — 50/50 дає «Завершальна оплата» 5000, без «2-га частина»",
          {(x[0], x[2], x[5]) for x in ol} == {("Завершальна оплата", 97101, 5000), ("Завершальна оплата", 97103, 5000)},
          str(ol))

    # --- ручна планова дата (фольга): збереження при оновленні файла і пріоритет у програмі ---
    mz = openpyxl.load_workbook(zp)
    ma = mz.active
    ma[f"{L['I']}5"].value = dt.date(2026, 11, 10)     # 97103: замість 21.12 — 10.11 (уже настала)
    mz.save(os.path.join(d, "z5050_manual_src.xlsx"))
    zm = os.path.join(d, "z5050_manual.xlsx")
    info = zf.build(os.path.join(d, "z5050_manual_src.xlsx"), zm, 20, profile="foil")
    mv = openpyxl.load_workbook(zm)
    check("1.21.0: оновлення файла зберігає ручну планову дату (значення, не формула), решта — формули",
          info["manual_dates"] == 1 and not str(mv.active[f"{L['I']}5"].value).startswith("=")
          and str(mv.active[f"{L['I']}4"].value).startswith("="), str(info))
    rm = run_processing({**p, "zayavky": zm}, os.path.join(d, "o_man"), overrides={"zayavky": {"today": "2026-11-13"}})
    wsm = openpyxl.load_workbook(rm["output_path"])["Зведення"]
    czm = find_cols(wsm)
    itm, _ = rows_of(wsm, 97103)
    check("1.21.0: ручна дата виготовлення 10.11 — програма її бере: «Склад постачальника», ZPlanDateManual (інфо)",
          wsm.cell(itm, czm["Склад постачальника"]).value == 1000 and rm["problems"].get("ZPlanDateManual") == 1,
          str(rm["problems"]))

    # --- пріоритет строків: код (шаблон) → папка (шаблон) → постачальник → типові ---
    exf = os.path.join(d, "ex_codes.xlsx")
    exm.write_template(exf)
    ew = openpyxl.load_workbook(exf)
    lw = ew[exm.LEAD_SHEET]
    lw.delete_rows(2, lw.max_row)
    lw.append(["Материалы - Папір - Фольга - Фольга закупівельна - Тест", "Китай", "Європа", 10, 10, "так", ""])
    lw.append([97102, "", "", 5, 5, "так", "окрема позиція"])
    ew.save(exf)
    rules_, _w = exm.load_leads(exf)
    gT = "Материалы - Папір - Фольга - Фольга закупівельна - Тест"
    check("1.21.0: «Строки за папками» — код ТМЦ має пріоритет над папкою",
          exm.match_lead(gT, rules_, " - ", "97102")["production_days"] == 5
          and exm.match_lead(gT, rules_, " - ", "97101")["production_days"] == 10)
    zal = os.path.join(d, "zal_t.xlsx")
    zw = openpyxl.load_workbook(p["zalyshky"])
    for c_ in (97101, 97102, 97103):
        zw.active.append([c_, f"Тест {c_}", gT, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 10, 5, 50, 0, 0, 10, 50])
    zw.save(zal)
    sp2 = os.path.join(d, "zprio_src.xlsx")
    src_file(sp2, zf.COLS, [dict(base, B=97101, H=D_(2026, 9, 1)), dict(base, B=97102, H=D_(2026, 9, 1))],
             [{"name": "П 50/50", "route": "Європа", "s1": 20, "s2": 60, "s3": 20, "prod": 30}])
    zp2 = os.path.join(d, "zprio.xlsx")
    zf.build(sp2, zp2, 20, profile="foil")
    rp = run_processing({**p, "zalyshky": zal, "zayavky": zp2}, os.path.join(d, "o_prio"),
                        overrides={"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf})
    wsp = openpyxl.load_workbook(rp["output_path"])["Зведення"]
    czp = find_cols(wsp)
    i1, _ = rows_of(wsp, 97101)
    i2, _ = rows_of(wsp, 97102)
    check("1.21.0: виготовлення — папка шаблону (10 дн.) важливіша за постачальника (30): 01.09 + 10 = 11.09; "
          "окремий код (5 дн.): 06.09; ZLeadByFolder",
          wsp.cell(i1, czp["Орієнтовна дата виготовлення"]).value == D_(2026, 9, 11)
          and wsp.cell(i2, czp["Орієнтовна дата виготовлення"]).value == D_(2026, 9, 6)
          and rp["problems"].get("ZLeadByFolder", 0) >= 2,
          str([wsp.cell(i_, czp["Орієнтовна дата виготовлення"]).value for i_ in (i1, i2)]))

    # --- профіль «Лаки» ---
    dov = os.path.join(d, "lak_dov.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.append(["Фильтр:", "Группа"])
    a_.append([None])
    a_.append([None])
    a_.append(["Наименование", "Группа ТМЦ", "Внутренний код ТМЦ", "Цена продажная", "Валюта продажной цены",
               "Дней с последнего движения", "Дней с последнего прихода"])
    gL = "Материалы - Гнучка упаковка - Основні матеріали ГУ - Для друку та лакування - пігменти - сухі"
    for c_ in (98001, 98002, 98003, 98004, 98005):
        a_.append([f"Пігмент тест {c_}", gL, c_, 50, "EUR", 10, 20])
    a_.append(["Всего строк: 5"])
    w.save(dov)
    lrows = [dict(A=D_(2026, 12, 10), B=98001, C="Пігмент тест 98001", V="Лак-постачальник", D=100, F=5000),
             dict(A=D_(2026, 11, 20), B=98002, C="Пігмент тест 98002", V="Лак-постачальник", D=50, F=2500),
             dict(A=D_(2026, 11, 1), B=98003, C="Пігмент тест 98003", V="Лак-постачальник", D=40, F=2000,
                  J=D_(2026, 11, 25)),
             dict(A=D_(2026, 10, 1), B=98004, C="Пігмент тест 98004", V="Лак-постачальник", D=10, F=500,
                  J=D_(2026, 10, 25), R="✔"),
             dict(A=D_(2026, 11, 1), B=98005, C="Пігмент тест 98005", V="Лак-постачальник", D=20, F=1000,
                  I=D_(2027, 1, 15))]
    lsrc = os.path.join(d, "lak_src.xlsx")
    src_file(lsrc, zf.LAK_COLS, lrows, [{"name": "Лак-постачальник", "country": "Germany", "route": "Море + Європа",
                                         "s1": 20, "s2": 60, "s3": 20}], formula_i=True)
    lzp = os.path.join(d, "lak.xlsx")
    li = zf.build(lsrc, lzp, 20, profile="lak")
    lv = openpyxl.load_workbook(lzp, data_only=True)
    la = lv.active
    hdr = [c_.value for c_ in la[2]][:len(zf.LAK_COLS)]
    LL = {k: openpyxl.utils.get_column_letter(i_) for i_, (k, *_x) in enumerate(zf.LAK_COLS, 1)}
    check("1.21.0/1.27.0: файл лаків — 21 колонка (+ «Кількість фактична», 1.30.0: «Що далі», «Статус») без (УКТЗЕД, частки, порт)",
          hdr == [c[1] for c in zf.LAK_COLS] and len(hdr) == 21 and li["profile"] == "lak"
          and not {"УКТЗЕД код", "1-ша частина авансу, %", "Дата відправлення з порту (фактична)",
                   "Планова дата доставки в Польщу", "Залишкова сума"} & set(hdr), str(hdr))
    check("1.21.0: файл лаків — маршрут «Європа», валюта EUR, виготовлення = заявка + 20 (10.12 → 30.12), "
          "ручна дата 98005 збережена",
          la[f"{LL['route']}3"].value == "Європа" and la[f"{LL['cur']}3"].value == "EUR"
          and la[f"{LL['I']}3"].value == D_(2026, 12, 30) and la[f"{LL['I']}7"].value == D_(2027, 1, 15)
          and li["manual_dates"] == 1, str([la[f"{LL['I']}{r_}"].value for r_ in range(3, 8)]))
    sup_l = [c_.value for c_ in lv[zf.SUPPLIERS][2]]
    check("1.21.0: файл лаків — постачальник: маршрут «Європа», умови 0 / 100 / 0 (післяоплата)",
          sup_l[3] == "Європа" and sup_l[4:7] == [0, 100, 0], str(sup_l))
    check("1.21.0: файл лаків — баланс: не оплачено 2500; оплачено (98003) — 0",
          la[f"{LL['E']}4"].value == 2500 and la[f"{LL['E']}5"].value == 0)
    check("1.21.0: detect_profile — лаки / фольга", zf.detect_profile(lzp) == "lak" and zf.detect_profile(zp) == "foil")
    rl = run_processing({"dovidnyk": dov, "zayavky": lzp}, os.path.join(d, "o_lak"),
                        overrides={"profile": "lak", "zayavky": {"today": "2026-12-17"}, "only_with_activity": True})
    wl = openpyxl.load_workbook(rl["output_path"])
    wsl = wl["Зведення"]
    czl = find_cols(wsl)
    check("1.21.0: лаки — лише Довідник + Заявки; файл «…_Лаки.xlsx»; без «Прогнозу закупівель» і «Графіка запасу»",
          rl["output_path"].endswith("_Лаки.xlsx") and "Прогноз закупівель" not in wl.sheetnames
          and "Графік запасу" not in wl.sheetnames, str(wl.sheetnames))

    def lv_(code, name):
        it, _b = rows_of(wsl, code)
        return wsl.cell(it, czl[name]).value if it else "немає"
    check("1.21.0: лаки — 98001 (виготовлення 30.12 не настало) «У виробництві» без оплати авансу",
          lv_(98001, "У виробництві") == 100)
    check("1.21.0: лаки — 98002 (виготовлено 10.12, не оплачено) «Склад постачальника (готове, неоплачене)»",
          lv_(98002, "Склад постачальника (готове, неоплачене)") == 50)
    check("1.21.0: лаки — 98003 оплачено → «У дорозі (їде Європою)»; 98004 з ✔ — немає у звіті",
          lv_(98003, "У дорозі (їде Європою)") == 40 and rows_of(wsl, 98004)[0] is None)
    check("1.21.0: лаки — 98005 ручна дата 15.01.2027 → «У виробництві»",
          lv_(98005, "У виробництві") == 20 and rl["problems"].get("ZPlanDateManual") == 1, str(rl["problems"]))
    pl_ = {(x[0], x[2]): (x[1], x[5], x[14]) for x in wl["Оплати_список"].iter_rows(min_row=2, values_only=True)}
    check("1.21.0: лаки — у плані оплат лише «Завершальна оплата» на всю суму в EUR з датою = планова дата "
          "виготовлення (98002: 10.12, 2500 EUR)",
          pl_.get(("Завершальна оплата", 98002)) == (D_(2026, 12, 10), 2500, "EUR")
          and not any(k_[0] != "Завершальна оплата" for k_ in pl_) and ("Завершальна оплата", 98003) not in pl_,
          str(pl_))
    check("1.21.0: лаки — без ZNoAdvance / ZNoPolandPlan / ZShareSum; виключення папок фольги не діють",
          not {"ZNoAdvance", "ZNoPolandPlan", "ZShareSum", "Excluded"} & set(rl["problems"]), str(rl["problems"]))
    check("1.21.0: лаки — у «Зведенні» немає «Всього», «Статус», «У дорозі (пливе)», залишків",
          not {"Всього", "Статус", "У дорозі (пливе)", "Запасу вистачить, днів"} & set(czl), str(list(czl)))


def _t122(tmp, p):
    from foilcast.engine import exceptions as exm, zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t122")
    os.makedirs(d, exist_ok=True)
    gA = "Материалы - Папір - Фольга - Фольга закупівельна - Тест"
    gB = "Материалы - Папір - Фольга - Фольга закупівельна - Тест - Особлива"
    zal = os.path.join(d, "zal.xlsx")
    zw = openpyxl.load_workbook(p["zalyshky"])
    for c_, g_ in ((97201, gA), (97202, gB), (97203, gA)):
        zw.active.append([c_, f"Тест {c_}", g_, D_(2026, 11, 1), D_(2026, 10, 1), "кг", 10, 5, 50, 0, 0, 10, 50])
    zw.save(zal)
    exf = os.path.join(d, "ex.xlsx")
    exm.write_template(exf)
    ew = openpyxl.load_workbook(exf)
    ew[exm.LEAD_SHEET].delete_rows(2, ew[exm.LEAD_SHEET].max_row)
    mw = ew[exm.MARKUP_SHEET]
    mw.delete_rows(2, mw.max_row)
    mw.append([gA, 3, "так", "папка"])
    mw.append([gB, 7, "так", "вкладена папка — довший шлях"])
    mw.append([97203, 0, "так", "окрема позиція без націнки"])
    mw.append([gA + " - Х", 150, "так", "поза межами — пропускається"])
    ew.save(exf)
    rules_, warn_ = exm.load_markups(exf)
    check("1.22.0: лист «Націнка посередника» — 3 правила, рядок зі 150 % пропущено з попередженням",
          len(rules_) == 3 and warn_ and "150" not in str(rules_), str(warn_))
    check("1.22.0: % — код (0) → найдовша папка (7) → папка (3) → типовий (5)",
          exm.markup_pct(gA, "97203", rules_, " - ", 5)[0] == 0
          and exm.markup_pct(gB + " - 20 AL", "97202", rules_, " - ", 5)[0] == 7
          and exm.markup_pct(gA, "97201", rules_, " - ", 5)[0] == 3
          and exm.markup_pct("Материалы - Інше", "1", rules_, " - ", 5)[0] == 5)
    rows = [{"A": D_(2026, 8, 1), "B": c_, "C": f"Тест {c_}", "D": 1000, "F": 10000, "V": "Китай Фольга"}
            for c_ in (97201, 97202, 97203)]
    rows.append({"A": D_(2026, 8, 1), "B": 90003, "C": "Тест фольга В", "D": 100, "F": 2000, "V": "Китай Фольга",
                 "cur": "EUR"})
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    for rr in rows:
        a_.append([rr.get(k) for k in zf.KEYS])
    sh_ = w.create_sheet(zf.SUPPLIERS)
    sh_.append([c[1] for c in zf.SUP_COLS])
    sh_.append(["Китай Фольга", "China", "", "Море + Європа", 20, 60, 20])
    w.save(os.path.join(d, "z_src.xlsx"))
    zp = os.path.join(d, "z.xlsx")
    zf.build(os.path.join(d, "z_src.xlsx"), zp, 20, profile="foil")
    r = run_processing({**p, "zalyshky": zal, "zayavky": zp}, os.path.join(d, "o"),
                       overrides={"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf})
    wb = openpyxl.load_workbook(r["output_path"])
    ws = wb["Зведення"]

    def colof(group, cur):
        return _split_col(ws, group, cur)
    G1 = "1-ша частина (Intermediary - виробник)"
    M1 = "Націнка (COMPANY - Intermediary): 1-ша частина"

    def v(code, group, cur="USD"):
        it, _b = rows_of(ws, code)
        return ws.cell(it, colof(group, cur)).value
    check("1.22.0: «Зведення» — 1-ша частина 2000 (Intermediary - виробник) і поруч націнка: 3 % = 60, 7 % = 140, "
          "код 0 % = 0",
          v(97201, G1) == 2000 and v(97201, M1) == 60 and v(97202, M1) == 140 and v(97203, M1) == 0,
          str([v(c_, M1) for c_ in (97201, 97202, 97203)]))
    check("1.22.0: EUR-партія — націнка в EUR-підколонці, типові 5 %: 400 × 5 % = 20",
          v(90003, M1, "EUR") == 20, str(v(90003, M1, "EUR")))
    ol = {(x[0], x[2]): x for x in wb["Оплати_список"].iter_rows(min_row=2, values_only=True)}
    hd = [c_.value for c_ in wb["Оплати_список"][1]]
    check("1.22.0: «Оплати_список» — «Сума (Intermediary - виробник)» і колонка P «Націнка (COMPANY - Intermediary)»",
          hd[5].startswith("Сума (Intermediary - виробник)") and hd[15] == "Націнка (COMPANY - Intermediary)"
          and ol[("1-ша частина", 97202)][15] == 140 and ol[("1-ша частина", 97201)][15] == 60, str(hd))
    pw = wb["План оплат"]
    from foilcast.engine.payplan import R_SUP
    labels = [pw.cell(R_SUP + 2, 1).value, pw.cell(R_SUP + 3, 1).value]
    check("1.22.0: «План оплат» — рядки «Націнка до оплати (COMPANY - Intermediary)» і «Разом платимо Intermediary» за "
          "валютами (SUMIFS по колонці P)",
          labels[0].startswith("Націнка до оплати (COMPANY - Intermediary)") and labels[1].startswith("Разом платимо")
          and "$P$2" in str(pw.cell(R_SUP + 2, 2).value) and '"EUR"' in str(pw.cell(R_SUP + 2, 3).value), str(labels))
    uo = {a: b for a, b in wb["Умови_обробки"].iter_rows(min_row=1, max_col=2, values_only=True) if a}
    check("1.22.0: «Умови_обробки» — правило націнки описано", "Націнка посередника Intermediary" in uo)
    r2 = run_processing({**p, "zalyshky": zal, "zayavky": zp}, os.path.join(d, "o2"),
                        overrides={"zayavky": {"today": "2026-11-13"}, "markup": {"default_pct": 10}})
    ws2 = openpyxl.load_workbook(r2["output_path"])["Зведення"]
    it2, _ = rows_of(ws2, 97201)
    check("1.22.0: типовий % з налаштувань (10 %), без шаблону з націнками → 2000 × 10 % = 200",
          ws2.cell(it2, _split_col(ws2, M1, "USD")).value == 200)
    from foilcast.engine import settings as S
    check("1.22.0: «Налаштування» — markup.default_pct редагується (0–100), типово 5",
          S.EDITABLE[("markup", "default_pct")] == (float, 0, 100) and S.defaults_for("example_ua_two_row")["markup"]["default_pct"] == 5.0
          and S.DEFAULTS["markup"]["enabled"] is False)       # 6.0: посередник вимкнено типово; 5 % — значення профілю оригінальної установки
    old = os.path.join(d, "old_ex.xlsx")
    ow = openpyxl.Workbook()
    ow.active.title = "Виключені групи"
    ow.active.append(["Група", "Спосіб збігу", "Активно", "Коментар"])
    ow.save(old)
    added = exm.ensure_markup_sheet(old)
    check("1.22.0: старий шаблон виключень — лист «Націнка посередника» додано, «Виключені групи» на місці",
          added and set(openpyxl.load_workbook(old).sheetnames) == {"Виключені групи", "Націнка посередника"}
          and not exm.ensure_markup_sheet(old))


def _t123(tmp, p):
    import json as _json
    from foilcast.engine import settings as S, exceptions as exm, zayavky_file as zf, payplan_summary as pps
    D_ = dt.datetime
    d = os.path.join(tmp, "t123")
    os.makedirs(d, exist_ok=True)
    # --- 15: міграція settings.json ---
    sj = os.path.join(d, "settings_old.json")
    with open(os.environ["FOILCAST_SETTINGS_PATH"], encoding="utf-8") as fh:
        data = _json.load(fh)
    data["zayavky"]["rules_version"] = "1.20.0"
    data["zayavky"]["payment_plan"]["default_days"] = 14
    data["zayavky"]["calc_tolerance"] = 3.0
    data["zayavky"]["columns"] = data["zayavky"]["columns"][:2]
    data["zayavky"]["зайвий_ключ"] = 1
    # 2.0: заголовки джерел — у профілі вхідного формату, а settings.json користувача містить лише свої зміни
    data.setdefault("sources", {}).setdefault("zayavky", {})["label"] = "Мої заявки"
    with open(sj, "w", encoding="utf-8") as fh:
        _json.dump(data, fh, ensure_ascii=False)
    eff, warn, _p = S.load_effective(sj)
    check("1.23.0: міграція — ваші сумісні значення перенесено (днів наперед 14, допуск 3, назва джерела), "
          "структурні (колонки) — нові, невідомі ключі відкинуто",
          eff["zayavky"]["payment_plan"]["default_days"] == 14 and eff["zayavky"]["calc_tolerance"] == 3.0
          and eff["sources"]["zayavky"]["label"] == "Мої заявки"
          and len(eff["zayavky"]["columns"]) == len(S.DEFAULTS["zayavky"]["columns"]) + 5
          and "зайвий_ключ" not in eff["zayavky"], str(warn))
    check("1.23.0: міграція — попередження з переліком перенесених і оновлених ключів, версії 1.20.0 → 1.32.0",
          any("1.20.0 → 1.32.0" in w_ and "payment_plan.default_days" in w_ and "zayavky.columns" in w_
              for w_ in warn), str(warn))
    bak, kept, reset = S.migrate_settings_file(sj)
    with open(sj, encoding="utf-8") as fh:
        new = _json.load(fh)
    check("1.23.0: migrate_settings_file — копія settings.json.bak_1.20.0, у файлі rules_version 1.32.0, значення "
          "збережено; повторний запуск нічого не робить, попереджень немає",
          bak and os.path.isfile(bak) and bak.endswith(".bak_1.20.0") and new["zayavky"]["rules_version"] == "1.32.0"
          and new["zayavky"]["payment_plan"]["default_days"] == 14 and S.migrate_settings_file(sj)[0] is None
          and not [w_ for w_ in S.load_effective(sj)[1] if "іншої версії" in w_], str(bak))
    # --- 16: виключено більшість позицій ---
    exf = os.path.join(d, "ex_wide.xlsx")
    exm.write_template(exf)
    ew = openpyxl.load_workbook(exf)
    ew["Виключені групи"].append(["Фольга закупівельна", "назва папки", "так", "надто широко"])
    ew.save(exf)
    r = run_processing(p, os.path.join(d, "o_ex"), overrides={"zayavky": {"today": "2026-11-13"},
                                                               "exceptions_file": exf, "excluded_warn_ratio": 0.4})
    check("1.23.0: шаблон виключень прибрав більше порогу (тут 40 %) позицій → ExcludedMajority (критично) і попередження",
          r["problems"].get("ExcludedMajority") == 1 and any("Фольга закупівельна" in w_ for w_ in r["warnings"]),
          str(r["problems"]))
    # --- 17: діагностика «Всего строк» ---
    dov = os.path.join(d, "dov_footer.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    for _ in range(3):
        a_.append(["Номенклатура"])
    a_.append(["Внутренний код ТМЦ", "Наименование", "Цена продажная", "Валюта продажной цены",
               "Дней с последнего прихода", "Дней с последнего движения"])
    a_.append([90001, "Тест фольга А", 6.5, "EUR", 40, 4])
    a_.append([90002, "Тест фольга Б", 5.5, "USD", 30, 3])
    a_.append([None, "Без коду", 1, "USD", 1, 1])
    a_.append(["Всего строк: 3"])
    w.save(dov)
    r = run_processing({**p, "dovidnyk": dov}, os.path.join(d, "o_ft"), overrides={"zayavky": {"today": "2026-11-13"}})
    pr = [row for row in openpyxl.load_workbook(r["output_path"])["Проблеми"].iter_rows(values_only=True)
          if any("різниця" in str(x) and "Всего строк" in str(x) for x in row)]
    txt = " ".join(str(x) for x in (pr[0] if pr else ()))
    check("1.23.0: FooterCount — різниця +1 пояснена рядком без коду (EmptyCode)",
          "різниця +1" in txt and "рядків з даними без коду ТМЦ: 1" in txt and "пояснюють рядки без коду" in txt, txt)
    # --- 18: валюта Довідника ≠ валюта заявки (90001: EUR у Довіднику, заявки в USD) ---
    check("1.23.0: CurrencyDovMismatch — 90001: заявки USD, у Довіднику EUR", r["problems"].get("CurrencyDovMismatch", 0)
          >= 1, str(r["problems"]))
    # --- нейтральні види оплат, частка в примітці й колонці ---
    zsrc = os.path.join(d, "z5050_src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    for c_, sh in ((97301, (50, 50, 0)), (97302, (30, 70, 0)), (97303, (None, None, None))):
        rr = {"A": D_(2026, 11, 1), "B": c_, "C": f"Тест {c_}", "D": 100, "F": 1000, "S": sh[0], "T": sh[1],
              "U": sh[2]}
        a_.append([rr.get(k) for k in zf.KEYS])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(zsrc)
    zp = os.path.join(d, "z5050.xlsx")
    zf.build(zsrc, zp, 10, profile="foil")
    out = os.path.join(d, "o_pp")
    r = run_processing({**p, "zayavky": zp}, out, overrides={"zayavky": {"today": "2026-11-13"}})
    wb = openpyxl.load_workbook(r["output_path"])
    ds = wb["Оплати_список"]
    hd = [c_.value for c_ in ds[1]]
    rows = {(x[0], x[2]): (i_, x) for i_, x in enumerate(ds.iter_rows(min_row=2, values_only=True), 2)}
    types = {k_[0] for k_ in rows}
    i1, x1 = rows[("1-ша частина", 97301)]
    i2, x2 = rows[("1-ша частина", 97302)]
    check("1.23.0: види оплат нейтральні — «1-ша частина», «2-га частина», «Завершальна оплата»; без «Аванс 20%»",
          types <= {"1-ша частина", "2-га частина", "Завершальна оплата"} and not any("Аванс" in t_ for t_ in types),
          str(types))
    check("1.23.0: «Оплати_список» — «Частка, %» 50 і 30, «Умови партії» 50 / 50 / 0, примітка «Фактично: 50 %»",
          hd[16] == "Частка, %" and x1[16] == 50 and x2[16] == 30 and x1[17] == "50 / 50 / 0"
          and ds.cell(i1, 1).comment is not None and "Фактично: 50 %" in ds.cell(i1, 1).comment.text, str(x1))
    zs_ = wb["Зведення"]
    it_, _b = rows_of(zs_, 97302)
    cz_ = find_cols(zs_)
    c1 = zs_.cell(it_, cz_["1-ша частина (Intermediary - виробник), $"])
    check("1.23.0: «Зведення» — колонка «1-ша частина …» (без 20 %), примітка «Фактично: 30 % (умови партії 30 / 70 / 0»",
          c1.value == 300 and c1.comment is not None and "Фактично: 30 %" in c1.comment.text
          and "Планова дата оплати 1-ї частини" in cz_, str(c1.comment.text if c1.comment else None))
    plan = wb["План оплат"]
    hdr_row = next(r_ for r_ in range(1, plan.max_row + 1) if plan.cell(r_, 1).value == "№")
    check("1.23.0: «План оплат» — у вибірці колонка «Частка, %» (формула з «Оплати_список»!Q)",
          plan.cell(hdr_row, 15).value == "Частка, %" and "$Q$2" in str(plan.cell(hdr_row + 1, 15).value))
    # --- підсумковий план оплат: фольга + лаки ---
    check("1.23.0: після формування з файлом заявок — окремий «План_оплат_фольга_лаки_….xlsx»; лаків ще немає — "
          "попередження", r.get("payplan_summary") and os.path.isfile(r["payplan_summary"])
          and any("Лаки — звіт не знайдено" in w_ for w_ in r["warnings"]), str(r.get("payplan_summary")))
    dov_l = os.path.join(d, "dov_lak.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    for _ in range(3):
        a_.append(["Номенклатура"])
    a_.append(["Внутренний код ТМЦ", "Наименование", "Группа ТМЦ", "Цена продажная", "Валюта продажной цены",
               "Дней с последнего прихода", "Дней с последнего движения"])
    a_.append([98101, "Лак тест", "Материалы - Лаки", 10, "EUR", 5, 5])
    w.save(dov_l)
    lsrc = os.path.join(d, "lak_src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.LAK_COLS])
    a_.append([{"A": D_(2026, 11, 1), "B": 98101, "C": "Лак тест", "D": 10, "F": 500}.get(c[0]) for c in zf.LAK_COLS])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(lsrc)
    lzp = os.path.join(d, "lak.xlsx")
    zf.build(lsrc, lzp, 10, profile="lak")
    rl = run_processing({"dovidnyk": dov_l, "zayavky": lzp}, out,
                        overrides={"profile": "lak", "zayavky": {"today": "2026-11-13"}, "only_with_activity": True})
    sp_ = rl.get("payplan_summary")
    sw = openpyxl.load_workbook(sp_)
    pays = list(sw["Платежі"].iter_rows(min_row=2, values_only=True))
    mats = {x[0] for x in pays}
    foil_ps = pps.read_payments(r["output_path"])
    lak_ps = pps.read_payments(rl["output_path"])
    usd_sum = round(sum(x["sum"] for x in foil_ps if x["currency"] == "USD"), 2)
    eur_lak = round(sum(x["sum"] for x in lak_ps), 2)
    tot = {}
    ws_ = sw["Підсумок"]
    cur_ = None
    for row in ws_.iter_rows(values_only=True):
        if row[0] and str(row[0]).startswith("Валюта "):
            cur_ = str(row[0]).split()[1]
        if cur_ and row[0] == "Разом" and isinstance(row[6], (int, float)):
            tot[cur_] = (row[6], row[7], row[8])
    check("1.23.0: «План_оплат_фольга_лаки» — платежі фольги й лаків, листи «Підсумок», «Графік по тижнях», «Платежі»",
          {"Фольга", "Лаки"} <= mats and sw.sheetnames == ["Підсумок", "Графік по тижнях", "Платежі"]
          and len(pays) == len(foil_ps) + len(lak_ps), str(sw.sheetnames))
    check("1.23.0: «Підсумок» — USD (фольга) і EUR (лаки) окремо; разом = сума платежів; разом Intermediary = сума + "
          "націнка 5 %",
          tot.get("USD") and abs(tot["USD"][0] - usd_sum) < 0.01 and tot.get("EUR")
          and abs(tot["EUR"][0] - eur_lak) < 0.01 and abs(tot["EUR"][1] - eur_lak * 0.05) < 0.01
          and abs(tot["EUR"][2] - eur_lak * 1.05) < 0.01, str(tot))
    check("1.23.0: «План_оплат…» — прогнозні закупівлі не входять (лише джерело «Заявка»)",
          all(x["state"] != "Прогноз закупівлі" for x in foil_ps))
    check("1.23.0: «Що змінилося»/«_Знімок» не плутають файл плану оплат з результатом",
          not os.path.basename(sp_).startswith("result_"))
    # --- 19: --selftest без вікна ---
    from foilcast.engine import selfcheck
    rc = selfcheck.main([])
    check("1.23.0: --selftest (python, без вікна) — код 0, фольга, лаки, план оплат PASS",
          rc == 0 and sum(1 for s_, *_ in selfcheck.RESULTS if s_ == "PASS") >= 7,
          str([x for x in selfcheck.RESULTS if x[0] != "PASS"]))


def _t124(tmp, p):
    # 1.33.3: --selftest не має жорстко зашитого списку карток (у 1.31.0 з'явилась п'ята — «Заявки лаків»): береться з SOURCES
    src_ = open(os.path.join(ROOT, "foilcast", "engine", "selfcheck.py"), encoding="utf-8").read()
    check("1.33.3: selfcheck порівнює картки з gui.main_window.SOURCES, а не зі зашитим списком із 4 ролей",
          "from foilcast.gui.main_window import SOURCES" in src_ and 'list(w.cards) == ["zalyshky", "spysano", "dovidnyk", "zayavky"]' not in src_
          and '"Qt", "plugins", "platforms"' in src_)
    from foilcast.engine import exceptions as exm
    d = os.path.join(tmp, "t124")
    os.makedirs(d, exist_ok=True)
    G = "Материалы - Папір - Фольга - Фольга закупівельна - Тест"
    exf = os.path.join(d, "ex.xlsx")
    exm.write_template(exf)
    wb = openpyxl.load_workbook(exf)
    lw = wb[exm.LEAD_SHEET]
    lw.delete_rows(2, lw.max_row)
    lw.append([G, None, None, 10, 10, "так", None])
    lw.append([G.replace(" - Тест", " -Тестт"), None, None, 10, 10, "так", "помилка в шляху"])
    mw = wb[exm.MARKUP_SHEET]
    mw.delete_rows(2, mw.max_row)
    mw.append([90004, 7, "так", "код лише із заявок"])
    mw.append([12345, 3, "так", "коду немає"])
    mw.append(["Материалы - Лаки", 2, "так", "немає такої папки"])
    wb.save(exf)
    out = os.path.join(d, "o")
    ov = {"zayavky": {"today": "2026-11-13"}, "exceptions_file": exf}
    r = run_processing(p, out, overrides=ov)
    rows = [row for row in openpyxl.load_workbook(r["output_path"])["Проблеми"].iter_rows(values_only=True)]
    check("1.32.0: «Проблеми» — колонки «Перейти» і «Нове» після службового «Код»",
          rows[0][11:14] == ("Код", "Перейти", "Нове"), str(rows[0][11:14]))
    pws = openpyxl.load_workbook(r["output_path"])["Проблеми"]
    gos = [pws.cell(i_, 13) for i_ in range(2, pws.max_row + 1) if pws.cell(i_, 13).hyperlink]
    check("1.32.0: «Перейти» — посилання на файл і клітинку («#'аркуш'!A5»)",
          bool(gos) and any("#'" in str(c_.hyperlink.target) for c_ in gos), str([c_.hyperlink.target for c_ in gos[:2]]))
    rna = [str(row[10]) for row in rows if row[11] == "RuleNotApplied"]
    ngd = {str(row[9]): str(row[10]) for row in rows if row[11] == "ZNoGroupDefaults"}
    check("1.24.0: RuleNotApplied — 3 правила: шлях з помилкою (з підказкою рівня), код, якого немає, папка, якої немає",
          len(rna) == 3 and any("рядок 3" in x and "«тестт»" in x and "Строки за папками" in x for x in rna)
          and any("«12345»" in x and "такого коду ТМЦ немає" in x for x in rna)
          and any("«Материалы - Лаки»" in x and "Націнка посередника" in x for x in rna), str(rna))
    check("1.24.0: правила, що спрацювали (папка «Тест», код 90004), — без RuleNotApplied",
          not any("«" + G + "»" in x or "«90004»" in x for x in rna))
    check("1.24.0: ZNoGroupDefaults — коди лише із заявок (90003, 90004): 90003 — типова 5 %, 90004 — 7 % за кодом",
          set(ngd) == {"90003", "90004"} and "типова 5 %" in ngd["90003"] and "7 % (код 90004)" in ngd["90004"],
          str(ngd))
    r0 = run_processing(p, os.path.join(d, "o_noex"), overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.24.0: без правил у шаблоні (порожні листи) — ZNoGroupDefaults / RuleNotApplied немає",
          "ZNoGroupDefaults" not in r0["problems"] and "RuleNotApplied" not in r0["problems"], str(r0["problems"]))
    wb = openpyxl.load_workbook(exf)
    wb[exm.MARKUP_SHEET].append([G, 8, "так", "нова націнка папки"])
    wb.save(exf)
    r2 = run_processing(p, out, overrides=ov)
    ws = openpyxl.load_workbook(r2["output_path"])["Що змінилося"]
    vals = [row for row in ws.iter_rows(values_only=True)]
    i0 = next(i_ for i_, row in enumerate(vals) if str(row[0]).startswith("ЗМІНИВСЯ % НАЦІНКИ INTERMEDIARY"))
    got = {str(row[0]): (row[2], row[3], row[4]) for row in vals[i0 + 2:i0 + 6] if row[0] and str(row[0]).isdigit()}
    check("1.24.0: «Що змінилося» — розділ «Змінився % націнки»: 90001 і 90002 5 → 8 (+3 п.п.); у підсумку рядка 3",
          got == {"90001": (5, 8, 3), "90002": (5, 8, 3)} and "Змінився % націнки: 2" in str(vals[2][0]), str(got))
    ov_ = openpyxl.load_workbook(r2["output_path"])["Огляд"]
    check("1.24.0: «Огляд» — «змінився % націнки: 2» у рядку «З попереднього звіту»",
          "змінився % націнки: 2" in str(ov_.cell(8, 1).value), str(ov_.cell(8, 1).value))
    r3 = run_processing(p, out, overrides=ov)
    v3 = [row for row in openpyxl.load_workbook(r3["output_path"])["Що змінилося"].iter_rows(values_only=True)]
    check("1.24.0: без зміни % — розділ порожній («: 0»)",
          any(str(row[0]) == "ЗМІНИВСЯ % НАЦІНКИ INTERMEDIARY (COMPANY - Intermediary): 0" for row in v3))
    from foilcast.engine import analytics as an
    old = [("meta", "1.22.0", "2026-11-13", "2026-11-13 10:00:00"), ("item", "90001", "А", 1, 0, 1, 0)]
    new = [("meta", "1.24.0", "2026-11-13", "2026-11-13 11:00:00"), ("item", "90001", "А", 1, 0, 1, 0, 6.0)]
    check("1.24.0: знімок старої версії (без % націнки) — зміни націнки не вигадуються",
          an.compare(old, new)["markup"] == [])


def _t1241(tmp, p):
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t1241")
    os.makedirs(d, exist_ok=True)
    dov = os.path.join(d, "dov.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    for _ in range(3):
        a_.append(["Номенклатура"])
    a_.append(["Внутренний код ТМЦ", "Наименование", "Группа ТМЦ", "Цена продажная", "Валюта продажной цены",
               "Дней с последнего прихода", "Дней с последнего движения"])
    gL = "Материалы - Гнучка упаковка - Лаки"
    for c_ in (98201, 98202):
        a_.append([c_, f"Лак {c_}", gL, 10, "EUR", 5, 5])
    w.save(dov)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.LAK_COLS])
    for r_ in ({"A": D_(2026, 11, 1), "B": 98201, "C": "Лак 1", "D": 100, "F": 1000, "J": D_(2026, 12, 1)},
               {"A": D_(2026, 11, 1), "B": 98202, "C": "Лак 2", "D": 100, "F": 1000}):
        a_.append([r_.get(c[0]) for c in zf.LAK_COLS])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(src)
    zp = os.path.join(d, "lak.xlsx")
    zf.build(src, zp, 10, profile="lak")
    r = run_processing({"dovidnyk": dov, "zayavky": zp}, os.path.join(d, "o"),
                       overrides={"profile": "lak", "zayavky": {"today": "2026-12-18"}, "only_with_activity": True})
    ws = openpyxl.load_workbook(r["output_path"])["Зведення"]
    cz = find_cols(ws)
    unp = {}
    for r_ in range(4, ws.max_row + 1):
        c_ = ws.cell(r_, 2).value
        if c_ in (98201, 98202):
            unp[c_] = ws.cell(r_, _split_col(ws, "Неоплачено (Intermediary - виробник)", "EUR")).value
    check("1.24.1: лаки — оплачена партія (без колонки суми): «Неоплачено» = 0 (не порожньо), ZUnpaidUnknown немає; "
          "неоплачена — 1000", unp == {98201: 0, 98202: 1000} and "ZUnpaidUnknown" not in r["problems"],
          str((unp, r["problems"])))
    check("1.24.1: профіль «Лаки» — без OutsideRoot для кодів лаків", "OutsideRoot" not in r["problems"],
          str(r["problems"]))


def _t126(tmp, p):
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t126")
    os.makedirs(d, exist_ok=True)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    keys = [c[0] for c in zf.COLS]
    rows = [
        # 96001: план 1000 × 10, факт 1100,5, оплачено все по факту -> баланс 0
        dict(A=D_(2026, 9, 1), B=96001, C="Ф1", D=1000, F=10000, H=D_(2026, 9, 5), J=D_(2026, 10, 1),
             M=1100.5, Q=D_(2026, 11, 1)),
        # 96002: факт 900, 60% ще не оплачено; є формула в 1-му рядку -> друга партія з ручною 2-ю частиною
        dict(A=D_(2026, 10, 1), B=96002, C="Ф2", D=1000, F=10000, H=D_(2026, 10, 5), M=900),
    ]
    for r_ in rows:
        a_.append([r_.get(k) for k in keys])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(src)
    dst = os.path.join(d, "z.xlsx")
    zf.build(src, dst, 10, profile="foil")
    cw = openpyxl.load_workbook(dst, data_only=True)[zf.SHEET]
    fw = openpyxl.load_workbook(dst)[zf.SHEET]
    E, G, K, P_, M = (zf.L[k] for k in "EGKPM")
    check("1.26.0: баланс від факту — повністю оплачена по факту партія 1100,5 має баланс 0 (не мінус)",
          abs(cw[f"{E}3"].value) < 1e-6, str(cw[f"{E}3"].value))
    check("1.26.0: баланс неоплаченої 96002 = 10 × 900 − 2000 = 7000",
          abs(cw[f"{E}4"].value - 7000) < 1e-6, str(cw[f"{E}4"].value))
    check("1.26.0: «Кількість фактична» — формат #,##0.00",
          fw[f"{M}3"].number_format == "#,##0.00", fw[f"{M}3"].number_format)
    check("1.26.0: суми частин G/K/P не заблоковані, баланс заблокований",
          all(not fw[f"{c}4"].protection.locked for c in (G, K, P_)) and fw[f"{E}4"].protection.locked)
    # ручна 2-га частина (сплатили більше) -> зберігається при перебудові, програма бере її
    wb = openpyxl.load_workbook(dst)
    wb[zf.SHEET][f"{K}4"].value = 6000
    wb.save(dst)
    dst2 = os.path.join(d, "z2.xlsx")
    zf.build(dst, dst2, 10, profile="foil")
    fw2 = openpyxl.load_workbook(dst2)[zf.SHEET]
    cw2 = openpyxl.load_workbook(dst2, data_only=True)[zf.SHEET]
    check("1.26.0: ручна 2-га частина 6000 зберігається при «Оновити файл заявок», залишок = 9000 − 2000 − 6000 = 1000",
          fw2[f"{K}4"].value == 6000 and abs(cw2[f"{P_}4"].value - 1000) < 1e-6, str((fw2[f"{K}4"].value, cw2[f"{P_}4"].value)))
    r = run_processing({**p, "zayavky": dst2}, os.path.join(d, "o"), overrides={"zayavky": {"today": "2026-11-13"}})
    ol = [x for x in openpyxl.load_workbook(r["output_path"])["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    a2 = {x[2]: x[5] for x in ol if x[0] == "2-га частина"}
    pr = [x for x in openpyxl.load_workbook(r["output_path"])["Проблеми"].iter_rows(values_only=True)]
    check("1.26.0: програма бере ручну 2-гу частину 6000; ZMoneyManual є, ZCalcMismatch немає",
          a2.get(96002) == 6000 and r["problems"].get("ZMoneyManual") == 1 and not r["problems"].get("ZCalcMismatch"),
          str((a2, r["problems"])))


def _t127(tmp, p):
    """1.29.0: «№ контейнера» (наскрізна нумерація, рядки будь-де) + «Сума контейнера» в одному рядку (інвойс контейнера A:
    товар 109 644,29 + доставка 2 460 = 70 % у 2-й, 30 % у залишку); суми без суми замовлення; ручна сума без дати;
    факт після оплати 2-ї; дубль суми; міграція 1.28.0 (групування рядків) і 1.27.0 (ID); лаки від факту."""
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t127")
    os.makedirs(d, exist_ok=True)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    keys = [c[0] for c in zf.COLS]
    SUP = "Example Supplier Co., Ltd."
    rows = [
        dict(A=D_(2026, 8, 4), B=97001, C="Ф 735", V=SUP, D=12000, F=58140, cur="USD", H=D_(2026, 9, 1),
             M=12337.7, cont_no=1, cont_sum=2460),
        dict(A=D_(2026, 12, 18), B=97003, C="Без суми", V=SUP, D=10000, cur="USD"),
        # контейнер №1 — рядки не поруч (3 і 5)
        dict(A=D_(2026, 8, 4), B=97002, C="Ф 780", V=SUP, D=10000, F=48450, cur="USD", H=D_(2026, 9, 1),
             M=10292.7, cont_no=1),
        dict(A=D_(2026, 9, 1), B=97004, C="Факт після", V=SUP, D=1000, F=10000, cur="USD", H=D_(2026, 9, 5),
             J=D_(2026, 10, 20), M=900, K=6000),
        # одна заявка без № з власною сумою контейнера — уся доставка її
        dict(A=D_(2026, 10, 1), B=97005, C="Одна", V=SUP, D=1000, F=10000, cur="USD", H=D_(2026, 10, 5),
             cont_sum=500),
        # контейнер №2: сума вписана двічі (помилка) -> ZContDupSum
        dict(A=D_(2026, 10, 1), B=97006, C="Дубль 1", V=SUP, D=1000, F=10000, cur="USD", cont_no=2, cont_sum=100),
        dict(A=D_(2026, 10, 1), B=97007, C="Дубль 2", V=SUP, D=1000, F=10000, cur="USD", cont_no=2, cont_sum=100),
    ]
    for r_ in rows:
        a_.append([r_.get(k) for k in keys])
    sh = w.create_sheet(zf.SUPPLIERS)
    sh.append([c[1] for c in zf.SUP_COLS])
    sh.append([{"name": SUP, "country": "China", "route": "Море + Європа", "s1": 20, "s2": 60, "s3": 20,
                "ship2": 70}.get(k) for k, _t, _w in zf.SUP_COLS])
    w.save(src)
    dst = os.path.join(d, "z.xlsx")
    info = zf.build(src, dst, 12, profile="foil")
    cw = openpyxl.load_workbook(dst, data_only=True)[zf.SHEET]
    fwb = openpyxl.load_workbook(dst)
    fw = fwb[zf.SHEET]
    K, P_, SC, CS, NO = (zf.L[k] for k in ("K", "P", "ship_cost", "cont_sum", "cont_no"))
    k2 = cw[f"{K}3"].value + cw[f"{K}5"].value
    p2 = cw[f"{P_}3"].value + cw[f"{P_}5"].value
    check("1.29.0: «№ контейнера» і «Сума контейнера» — у блоці 2-ї частини після «2-га частина авансу 60%»; "
          "«Доставка (частка рядка)» прихована; службової групи немає",
          zf.KEYS.index("cont_no") == zf.KEYS.index("K") + 1 and zf.KEYS.index("cont_sum") == zf.KEYS.index("K") + 2
          and fw.column_dimensions[SC].hidden and "grp" not in zf.KEYS and not fw.row_dimensions[3].outline_level)
    check("1.29.0: контейнер A (№1, рядки 3 і 5 не поруч) — доставка 2 460 = 1 341,15 + 1 118,85",
          abs(cw[f"{SC}3"].value + cw[f"{SC}5"].value - 2460) < 1e-6
          and abs(cw[f"{SC}3"].value - 2460 * 12337.7 / 22630.4) < 1e-6, str((cw[f"{SC}3"].value, cw[f"{SC}5"].value)))
    check("1.29.0: контейнер A — 2-га частина разом = 67 508,57", abs(k2 - 67508.57) < 0.01, f"{k2:.4f}")
    check("1.29.0: контейнер A — залишок разом = 23 277,72", abs(p2 - 23277.72) < 0.01, f"{p2:.4f}")
    check("1.29.0: одна заявка без № з «Сума контейнера» 500 — 2-га = 6 000 + 350 = 6 350",
          abs(cw[f"{SC}7"].value - 500) < 1e-6 and abs(cw[f"{K}7"].value - 6350) < 1e-6, str(cw[f"{K}7"].value))
    check("1.29.0: формула доставки — SUMIFS «Сума контейнера» за «№ контейнера» (без службових колонок)",
          f"${CS}$3" in str(fw[f"{SC}3"].value) and f"${NO}$3" in str(fw[f"{SC}3"].value), str(fw[f"{SC}3"].value)[:160])
    cf = " ".join(str(r_.formula) for rng_ in fw.conditional_formatting for r_ in rng_.rules)
    check("1.29.0: підсвічування — дубль суми (COUNTIFS), № без суми / різні постачальники, кольори за №",
          "COUNTIFS" in cf and "MOD(" in cf and "SUMIFS" in cf)
    pw_ = fwb["Параметри"]
    nxt = [r_ for r_ in pw_.iter_rows(values_only=True) if r_[2] == "next_container"]
    check("1.29.0: «Параметри» — наступний вільний № контейнера (формула MAX+1)",
          nxt and str(nxt[0][1]).startswith("=MAX("), str(nxt))
    fw[f"{K}4"].value = 64260
    fwb.save(dst)
    dst2 = os.path.join(d, "z2.xlsx")
    zf.build(dst, dst2, 12, profile="foil")
    r = run_processing({**p, "zayavky": dst2}, os.path.join(d, "o"), overrides={"zayavky": {"today": "2026-12-21"}})
    owb = openpyxl.load_workbook(r["output_path"])
    ol = [x for x in owb["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    a2 = {x[2]: x[5] for x in ol if x[0] == "2-га частина"}
    grp = {x[2]: x[18] for x in ol if x[0] == "2-га частина"}
    pr = r["problems"]
    check("1.29.0: програма — 2-га частина контейнер A разом 67 508,57 (з доставкою)",
          abs((a2.get(97001) or 0) + (a2.get(97002) or 0) - 67508.57) < 0.02, str(a2))
    check("1.29.0: план оплат — «Контейнер №1» для 97001 і 97002, «Контейнер: рядок 7» для 97005",
          grp.get(97001) == grp.get(97002) == "Контейнер №1" and grp.get(97005) == "Контейнер: рядок 7", str(grp))
    plan_txt = [c.value for row_ in owb["План оплат"].iter_rows() for c in row_ if isinstance(c.value, str)]
    check("1.29.0: план оплат — розділ «За контейнерами»", "За контейнерами" in plan_txt and "Контейнер №1" in plan_txt)
    check("1.29.0: сума у двох рядках №2 — ZContDupSum", pr.get("ZContDupSum") == 1, str(pr))
    check("1.29.0: рядок без суми замовлення — не в плані оплат, ZNoTotalPayments",
          97003 not in a2 and pr.get("ZNoTotalPayments") == 1, str((a2, pr)))
    check("1.29.0: факт після оплати 2-ї частини — ZFactAfterPaid2", pr.get("ZFactAfterPaid2") == 1, str(pr))
    check("1.29.0: ручна сума без дати оплати — ZMoneyManualUnpaid", pr.get("ZMoneyManualUnpaid", 0) >= 1, str(pr))
    # міграція 1.28.0: групування рядків + службова група -> № 1
    old = os.path.join(d, "old128.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    oh = [c[1] for c in zf.COLS if c[0] not in ("cont_no",)] + ["Група контейнера (службова)"]
    a_.append(oh)
    for r_, g_ in ((rows[0], 3), (rows[2], 3)):
        v_ = {k: r_.get(k) for k in keys if k != "cont_no"}
        a_.append([v_.get(c[0]) for c in zf.COLS if c[0] != "cont_no"] + [g_])
    a_.row_dimensions[3].outline_level = 1
    a_.row_dimensions[4].outline_level = 1
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(old)
    newp = os.path.join(d, "new129.xlsx")
    mi = zf.build(old, newp, 10, profile="foil")
    nw = openpyxl.load_workbook(newp)[zf.SHEET]
    check("1.29.0: міграція 1.28.0 — група рядків 3–4 -> «№ контейнера» 1, групування знято",
          nw[f"{NO}3"].value == 1 and nw[f"{NO}4"].value == 1 and mi.get("migrated_containers") == 1
          and not nw.row_dimensions[3].outline_level, str((nw[f"{NO}3"].value, nw[f"{NO}4"].value, mi)))
    # лаки: баланс від фактичної кількості
    lsrc = os.path.join(d, "lsrc.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.LAK_COLS])
    a_.append([{"A": D_(2026, 11, 1), "B": 98301, "C": "Лак", "D": 100, "F": 1000, "M": 110}.get(c[0])
               for c in zf.LAK_COLS])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(lsrc)
    lz = os.path.join(d, "lak.xlsx")
    zf.build(lsrc, lz, 10, profile="lak")
    zf._activate("lak")
    try:
        LE = zf.L["E"]
    finally:
        zf._activate("foil")
    lv = openpyxl.load_workbook(lz, data_only=True)[zf.SHEET][f"{LE}3"].value
    check("1.27.0: лаки — баланс від фактичної кількості 110 × 10 = 1 100", abs(lv - 1100) < 1e-6, str(lv))


def _t125(tmp, p):
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t125")
    os.makedirs(d, exist_ok=True)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    keys = [c[0] for c in zf.COLS]
    rows = [
        # 95001: 20/60/20, план 1000 × 10, факт 900, 60% ще не оплачено -> K = 10 × 900 × 60% = 5400
        dict(A=D_(2026, 10, 1), B=95001, C="Ф1", D=1000, F=10000, H=D_(2026, 10, 5), M=900),
        # 95002: без факту -> K = 10 × 1000 × 60% = 6000 (прогноз від планової)
        dict(A=D_(2026, 10, 1), B=95002, C="Ф2", D=1000, F=10000, H=D_(2026, 10, 5)),
        # 95003: 60% уже оплачено за старим правилом (6000 у файлі), факт 900 -> сума фіксується 6000
        dict(A=D_(2026, 9, 1), B=95003, C="Ф3", D=1000, F=10000, H=D_(2026, 9, 5), J=D_(2026, 10, 20), M=900,
             K=6000),
    ]
    for r_ in rows:
        a_.append([r_.get(k) for k in keys])
    w.create_sheet(zf.SUPPLIERS).append([c[1] for c in zf.SUP_COLS])
    w.save(src)
    dst = os.path.join(d, "z.xlsx")
    info = zf.build(src, dst, 10, profile="foil")
    cw = openpyxl.load_workbook(dst, data_only=True)[zf.SHEET]
    fw = openpyxl.load_workbook(dst)[zf.SHEET]
    K, P_ = zf.L["K"], zf.L["P"]
    check("1.25.0: файл — 2-га частина = ціна × ФАКТ 900 × 60% = 5400; без факту = 6000",
          cw[f"{K}3"].value == 5400 and cw[f"{K}4"].value == 6000, str((cw[f"{K}3"].value, cw[f"{K}4"].value)))
    check("1.25.0: файл — формула 2-ї частини від фактичної кількості (IF(M=\"\",D,M) × частка 2)",
          str(fw[f"{K}3"].value).count("*N(") >= 1 and f'IF({zf.L["M"]}3="",{zf.L["D"]}3,{zf.L["M"]}3)*N(' in str(fw[f"{K}3"].value),
          str(fw[f"{K}3"].value))
    check("1.25.0: файл — залишок 95001 = 9000 − 2000 − 5400 = 1600",
          abs(cw[f"{P_}3"].value - 1600) < 1e-6, str(cw[f"{P_}3"].value))
    check("1.25.0: оплачена 2-га частина (95003) — сума зафіксована значенням 6000, залишок = 9000 − 2000 − 6000 = 1000",
          fw[f"{K}5"].value == 6000 and abs(cw[f"{P_}5"].value - 1000) < 1e-6 and info.get("fixed_adv2") == 1,
          str((fw[f"{K}5"].value, cw[f"{P_}5"].value, info.get("fixed_adv2"))))
    r = run_processing({**p, "zayavky": dst}, os.path.join(d, "o"), overrides={"zayavky": {"today": "2026-11-13"}})
    ol = [x for x in openpyxl.load_workbook(r["output_path"])["Оплати_список"].iter_rows(min_row=2, values_only=True)]
    a2 = {x[2]: x[5] for x in ol if x[0] == "2-га частина"}
    check("1.25.0: програма — 2-га частина у плані оплат: 95001 = 5400 (від факту), 95002 = 6000 (прогноз)",
          a2.get(95001) == 5400 and a2.get(95002) == 6000, str(a2))
    check("1.25.0: оплачена за старим правилом 2-га частина не дає ZCalcMismatch",
          "ZCalcMismatch" not in r["problems"], str(r["problems"]))


def _t130(tmp, p):
    """1.30.0: зручний файл заявок — «Що далі», «Статус», нові назви, простий / повний вигляд, помилки в рядку,
    легенда, списки, шаблон нового рядка, «Як заповнювати»."""
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    T_ = dt.date.today()
    d = os.path.join(tmp, "t130")
    os.makedirs(d, exist_ok=True)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    a_.append([c[1] for c in zf.COLS])
    keys = [c[0] for c in zf.COLS]
    old = D_(2026, 1, 1)
    rows = [
        dict(A=old, B=93001, C="Без суми", D=1000, cur="USD"),                                       # 3: ⚠ сума
        dict(A=old, B=93002, C="Частки", D=1000, F=10000, cur="USD", S=30, T=60, U=20),              # 4: ⚠ 110 %
        dict(A=D_(T_.year, T_.month, T_.day), B=93003, C="Нова", D=1000, F=10000, cur="USD"),        # 5: 1-ша
        dict(A=old, B=93004, C="Виготовл.", D=1000, F=10000, cur="USD",
             H=D_(T_.year, T_.month, T_.day)),                                                       # 6: чекаємо
        dict(A=old, B=93005, C="Склад", D=1000, F=10000, cur="USD", H=old),                          # 7: 2-га, прострочено
        dict(A=old, B=93006, C="Пливе", D=1000, F=10000, cur="USD", H=old, J=old),                   # 8: порт
        dict(A=old, B=93007, C="Конт", D=1000, F=10000, cur="USD", H=old, cont_no=5),                # 9: ⚠ контейнер
        dict(A=old, B=93008, C="Прийшло", D=1000, F=10000, cur="USD", H=old, J=old, R="✔"),          # 10
    ]
    for r_ in rows:
        a_.append([r_.get(k) for k in keys])
    w.save(src)
    mid = os.path.join(d, "mid.xlsx")
    zf.build(src, mid, 20, profile="foil")
    # ручна сума 2-ї частини без дати оплати (рядок 6) + повний вигляд
    mw = openpyxl.load_workbook(mid)
    mw[zf.SHEET][f"{zf.L['K']}6"] = 6100
    for r_ in mw[zf.PARAMS].iter_rows(min_row=1):
        if len(r_) > 2 and r_[2].value == "view_mode":
            r_[1].value = "Повний"
    mw.save(mid)
    dst = os.path.join(d, "dst.xlsx")
    info = zf.build(mid, dst, 20, profile="foil")
    cw = openpyxl.load_workbook(dst, data_only=True)[zf.SHEET]
    fwb = openpyxl.load_workbook(dst)
    fw = fwb[zf.SHEET]
    NX, ST = zf.L["next"], zf.L["status"]
    nx = {r_: cw[f"{NX}{r_}"].value for r_ in range(3, 11)}
    st = {r_: cw[f"{ST}{r_}"].value for r_ in range(3, 11)}
    check("1.30.0: «Що далі» і «Статус» — перші колонки таблиці", zf.KEYS[:2] == ["next", "status"]
          and cw["A2"].value == "Що далі" and cw["B2"].value == "Статус")
    check("1.30.0: нові назви — «1-ша частина», «Дата оплати 1-ї / 2-ї частини (фактична)», «2-га частина»",
          [cw[f"{zf.L[k]}2"].value for k in "GHJK"] == ["1-ша частина", "Дата оплати 1-ї частини (фактична)",
                                                      "Дата оплати 2-ї частини (фактична)", "2-га частина"])
    check("1.30.0: «Що далі» — помилки ⚠: немає суми, частки ≠ 100, ручна сума без дати, контейнер без суми",
          nx[3].startswith("⚠ Немає суми") and nx[4].startswith("⚠ Частки") and nx[6].startswith("⚠ Сума вписана")
          and nx[9] == "⚠ Внести суму контейнера №5", str(nx))
    check("1.30.0: «Що далі» — кроки: 1-ша, 2-га до дати, порт, прийшло",
          nx[5] == "Оплатити 1-шу частину"
          and nx[7].startswith("Внести «Кількість фактична» → оплатити 2-гу частину до ")   # 1.33.0: факт ще не внесено
          and nx[8] == "В дорозі — внести дату відправлення з порту" and nx[10] == "Прийшло", str(nx))
    check("1.30.0: «Статус» — слова звіту", st[5] == "Заявка" and st[6] == "У виробництві" and st[7] == "Склад постачальника"
          and st[8] == "У дорозі (пливе)" and st[10] == "Прийшло", str(st))
    check("1.30.0: «Умови оплати, %» з умов рядка", cw[f"{zf.L['terms']}4"].value == "30 / 60 / 20"
          and cw[f"{zf.L['terms']}5"].value == "20 / 60 / 20", str((cw[f"{zf.L['terms']}4"].value, cw[f"{zf.L['terms']}5"].value)))
    check("1.30.0: формули «Що далі»/«Статус» — без TEXT() (дата ДД.ММ через DAY/MONTH), з TODAY() і ISFORMULA",
          "TEXT(" not in fw[f"{NX}3"].value and "TODAY()" in fw[f"{NX}3"].value and "ISFORMULA" in fw[f"{NX}3"].value
          and "TODAY()" in fw[f"{ST}3"].value)
    check("1.30.0: ручна сума 6100 збережена", fw[f"{zf.L['K']}6"].value == 6100)
    hid = lambda ws_, k: ws_.column_dimensions[zf.L[k]].hidden
    check("1.30.0: «Повний» вигляд — довідкові колонки видно, view_mode збережено",
          info["view_mode"] == "Повний" and not hid(fw, "uktzed") and not hid(fw, "S") and hid(fw, "ship_cost"))
    simple = os.path.join(d, "simple.xlsx")
    zf.build(src, simple, 20, profile="foil")
    sw_ = openpyxl.load_workbook(simple)[zf.SHEET]
    check("1.30.0: «Простий» вигляд (типово) — сховано УКТЗЕД, контракт, умови доставки, ідентифікатори, частки",
          all(hid(sw_, k) for k in zf.SIMPLE_HIDE) and not hid(sw_, "F") and not hid(sw_, "next"))
    ncol = len(zf.KEYS) + 2
    leg = [fw.cell(1, ncol + j).value for j in range(5)]
    check("1.30.0: легенда кольорів у рядку 1", leg[:4] == ["Жовте — вводите", "Сіре — рахується",
                                                         "Помаранчеве — можна змінити", "Червоне — помилка"], str(leg))
    cf = {str(k.sqref): [r_.formula[0] for r_ in k.rules] for k in fw.conditional_formatting}
    allf = " ".join(" ".join(v) for v in cf.values())
    check("1.30.0: підсвітка помилок — «Що далі» (⚠ / прострочено), немає суми, ручна сума без дати",
          'LEFT($A3,1)="⚠"' in allf and f'AND(${zf.L["B"]}3<>"",${zf.L["F"]}3="")' in allf
          and f'NOT(_xlfn.ISFORMULA({zf.L["K"]}3)),${zf.L["J"]}3="")' in allf)
    dvs = {str(v.sqref): v for v in fw.data_validations.dataValidation}
    no = zf.L["cont_no"]
    check("1.30.0: «№ контейнера» — список (наявні + наступний вільний)",
          dvs.get(f"{no}3:{no}22") is not None and dvs[f"{no}3:{no}22"].type == "list"
          and zf.CONT_LIST in str(dvs[f"{no}3:{no}22"].formula1) and zf.CONT_LIST in fwb.defined_names)
    check("1.30.0: шаблон нового рядка — валюта, од. виміру, постачальник з рядка вище (лише порожні рядки)",
          str(fw[f"{zf.L['cur']}12"].value) == f'=IF(${zf.L["B"]}12="","",IF({zf.L["cur"]}11="","",{zf.L["cur"]}11))'
          and fw[f"{zf.L['cur']}10"].value == "USD" and str(fw[f"{zf.L['V']}12"].value).startswith("=IF("))
    hs = fwb["Як заповнювати"] if "Як заповнювати" in fwb.sheetnames else None
    check("1.30.0: лист «Як заповнювати» другим, кроки 0–6; «Підказки» немає",
          hs is not None and fwb.sheetnames[1] == "Як заповнювати" and "Підказки" not in fwb.sheetnames
          and sum(str(x[0]).startswith("Крок ") for x in hs.iter_rows(values_only=True)) == 7)
    rows2 = zf.read_source(dst)
    check("1.30.0: read_source — порожні рядки з формулами шаблону не читаються як заявки", len(rows2) == 8, str(len(rows2)))
    r = run_processing({**p, "zayavky": dst}, os.path.join(d, "o"), overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.30.0: програма читає файл з новими назвами (без NoFormulaCache / ZNoColumn)",
          "NoFormulaCache" not in r["problems"] and not any(k.startswith("ZNoCol") or k == "MissingColumn"
                                                            for k in r["problems"]), str(r["problems"]))
    # старі назви колонок (1.29.0) читаються
    lw = openpyxl.Workbook()
    la = lw.active
    la.title = zf.SHEET
    la.append(["З"])
    oldt = {"G": "Аванс (20%)", "H": "Дата оплати авансу 20% (фактична)", "J": "Дата оплати авансу 60% (фактична)",
            "K": "2-га частина авансу 60%", "P": "Залишкова сума"}
    cols_ = [c for c in zf.COLS if c[0] not in ("next", "status", "terms")]
    la.append([oldt.get(c[0], c[1]) for c in cols_])
    la.append([dict(A=old, B=93101, C="Стара", D=100, F=1000, cur="USD", H=old, J=old).get(c[0]) for c in cols_])
    olds = os.path.join(d, "old.xlsx")
    lw.save(olds)
    ro = zf.read_source(olds)
    check("1.30.0: файл зі старими назвами (1.29.0) читається", ro and ro[0].get("H") == old and ro[0].get("J") == old)
    # лаки
    lsrc = os.path.join(d, "lsrc.xlsx")
    lw = openpyxl.Workbook()
    la = lw.active
    la.title = zf.SHEET
    la.append(["З"])
    la.append([c[1] for c in zf.LAK_COLS])
    lk = [c[0] for c in zf.LAK_COLS]
    la.append([dict(A=old, B=98101, C="Лак", D=100, F=900).get(k) for k in lk])
    la.append([dict(A=old, B=98102, C="Лак2", D=100, F=900, J=old).get(k) for k in lk])
    lw.save(lsrc)
    ldst = os.path.join(d, "ldst.xlsx")
    zf.build(lsrc, ldst, 10, profile="lak")
    lc = openpyxl.load_workbook(ldst, data_only=True)[zf.SHEET]
    check("1.30.0: лаки — «Що далі» / «Статус»", str(lc["A3"].value).startswith("Оплатити до ")
          and lc["B3"].value == "Склад постачальника" and lc["B4"].value == "У дорозі (їде Європою)",
          str((lc["A3"].value, lc["B3"].value, lc["B4"].value)))


def _t131(tmp, p):
    """1.31.0: _xlfn.ISFORMULA (без #NAME?), кнопки вигляду (групи колонок), автооновлення з копією, повідомлення
    «Що сталося → Де → Що зробити», заявки фольги / лаків окремо в input, підсумок після формування."""
    from foilcast.engine import zayavky_file as zf, problem_info, autofind, summary
    from foilcast.engine.processor import Problem
    d = os.path.join(tmp, "t131")
    os.makedirs(d, exist_ok=True)
    src = os.path.join(d, "src.xlsx")
    w = openpyxl.Workbook()
    a_ = w.active
    a_.title = zf.SHEET
    a_.append(["З"])
    old_cols = [c for c in zf.COLS if c[0] not in ("next", "status", "terms")]
    a_.append([c[1] for c in old_cols])
    a_.append([dict(A=dt.datetime(2026, 1, 1), B=93201, C="Ф", D=1000, F=10000, cur="USD").get(c[0]) for c in old_cols])
    w.save(src)
    check("1.31.0: needs_update — старий формат (без «Що далі») потребує оновлення",
          "Що далі" in (zf.needs_update(src) or ""), str(zf.needs_update(src)))
    work = os.path.join(d, "заявки.xlsx")
    shutil.copy(src, work)
    info, backup = zf.update_in_place(work)
    check("1.31.0: update_in_place — копія в «Резервні копії», файл оновлено на місці, повторно оновлювати не треба",
          os.path.isfile(backup) and os.path.basename(os.path.dirname(backup)) == "Резервні копії"
          and zf.needs_update(work) is None and info["rows_data"] == 1, str((backup, zf.needs_update(work))))
    fw = openpyxl.load_workbook(work)[zf.SHEET]
    allf = str(fw[f"{zf.L['next']}3"].value)
    cfs = " ".join(r_.formula[0] for k in fw.conditional_formatting for r_ in k.rules)
    check("1.31.0: ISFORMULA записано як _xlfn.ISFORMULA (у формулі «Що далі» і в умовному форматуванні)",
          "_xlfn.ISFORMULA(" in allf and "NOT(ISFORMULA(" not in allf.replace("_xlfn.", "#")
          and "_xlfn.ISFORMULA(" in cfs and " ISFORMULA(" not in cfs)
    lv = {k: fw.column_dimensions[zf.L[k]].outlineLevel for k in zf.SIMPLE_HIDE}
    check("1.31.0: простий / повний вигляд — групи колонок рівня 1 (кнопки «1» / «2»), згорнуто типово, аркуш без захисту",
          all(v == 1 for v in lv.values()) and all(fw.column_dimensions[zf.L[k]].hidden for k in zf.SIMPLE_HIDE)
          and 'outlineLevelCol="1"' in zipfile.ZipFile(work).read("xl/worksheets/sheet1.xml").decode()
          and not fw.protection.sheet
          and not fw.column_dimensions[zf.L["F"]].outlineLevel, str(lv))
    pr = Problem("ZShareSum", "Заявки та оплати", 7, "93201", "частки 30 / 60 / 20")
    h = problem_info.human(pr, "заявки.xlsx", zf.SHEET)
    check("1.31.0: повідомлення «Що сталося → Де → Що зробити» без коду попередження",
          h["group"] == "Треба виправити" and "рядок 7" in h["where"] and "заявки.xlsx" in h["where"]
          and h["text"].count(" → ") == 2 and "ZShareSum" not in h["text"], h["text"])
    inp = os.path.join(d, "input")
    os.makedirs(inp, exist_ok=True)
    shutil.copy(work, os.path.join(inp, "заявки фольга.xlsx"))
    lw = openpyxl.Workbook()
    la = lw.active
    la.title = zf.SHEET
    la.append(["З"])
    la.append([c[1] for c in zf.LAK_COLS])
    la.append([dict(A=dt.datetime(2026, 1, 1), B=98201, C="Лак", D=100, F=900).get(c[0]) for c in zf.LAK_COLS])
    lsrc = os.path.join(d, "lsrc.xlsx")
    lw.save(lsrc)
    zf.build(lsrc, os.path.join(inp, "заявки лаки.xlsx"), 10, profile="lak")
    fl = autofind.find_latest(inp)
    check("1.31.0: папка input — заявки фольги й лаків окремо (режим «Обидва»)",
          os.path.basename(fl["roles"].get("zayavky", "")) == "заявки фольга.xlsx"
          and os.path.basename(fl["roles"].get("zayavky_lak", "")) == "заявки лаки.xlsx", str(fl["roles"]))
    line = summary.summary_line({"zayavky": {"batches": 12, "containers": 3}, "problems": {"ZShareSum": 1},
                                 "kpi": {"days_ahead": 7, "soon_by_cur": {"EUR": 45000}, "overdue_n": 2,
                                         "overdue_by_cur": {"USD": 100}}})
    check("1.31.0: підсумок «Готово: 12 заявок, 3 контейнери, до оплати 7 днів — 45 000 €, прострочено — 2…»",
          line.startswith("Готово: 12 заявок, 3 контейнери, до оплати 7 днів — 45 000 €, прострочено — 2")
          and line.endswith("Попереджень: 1"), line)
    r = run_processing({**p, "zayavky": work}, os.path.join(d, "o"), overrides={"zayavky": {"today": "2026-11-13"}})
    check("1.31.0: run_processing — кількість контейнерів у підсумку", "containers" in (r.get("zayavky") or {}),
          str(r.get("zayavky")))


def _t1331(tmp, p):
    """1.33.1 (тест на новачку): порожній файл, підказки ⚠ у «Що далі» (текст замість числа / дати, немає коду / суми /
    постачальника, дати не по порядку, 2-га оплата без 1-ї, сума контейнера в кількох рядках), збіг з Excel-формулами
    (перераховано LibreOffice під час розробки), перевірки введення, одне зауваження на невідомого постачальника."""
    from foilcast.engine import zayavky_file as zf
    D_ = dt.datetime
    d = os.path.join(tmp, "t1331")
    os.makedirs(d, exist_ok=True)
    blank = os.path.join(d, "blank.xlsx")
    info = zf.build_blank(blank)
    wb = openpyxl.load_workbook(blank)
    check("1.33.1: порожній файл заявок: усі листи, 300 рядків, інструкція з кроком 0", info["rows_data"] == 0
          and info["rows_total"] == 300 and set(wb.sheetnames) >= {zf.SHEET, "Як заповнювати", "Параметри", "Постачальники"}
          and any(str(r_[0]).startswith("Крок 0") for r_ in wb["Як заповнювати"].iter_rows(values_only=True)),
          str(wb.sheetnames))
    lblank = os.path.join(d, "blank_lak.xlsx")
    zf.build_blank(lblank, "lak")
    lwb = openpyxl.load_workbook(lblank)
    check("1.33.1: порожній файл лаків — той самий підхід (Що далі, Крок 0)", lwb[zf.SHEET]["A2"].value == "Що далі"
          and any(str(r_[0]).startswith("Крок 0") for r_ in lwb["Як заповнювати"].iter_rows(values_only=True)))
    check("1.33.1: CLI «--new» створює порожній файл", zf.main(["--new", os.path.join(d, "cli_new.xlsx")]) == 0
          and os.path.isfile(os.path.join(d, "cli_new.xlsx")))
    sup = "Тест Постачальник"

    def make(name, edits, with_sup=True, profile="foil"):
        src = os.path.join(d, f"{name}.xlsx")
        shutil.copy(blank if profile == "foil" else lblank, src)
        w_ = openpyxl.load_workbook(src)
        ws_ = w_[zf.SHEET]
        h_ = {str(c.value).strip(): c.column for c in ws_[2] if c.value}
        base = {"Дата заявки": D_(2026, 12, 1), "Внутренний код ТМЦ": 87001, "Наименование": "Фольга", "Постачальник": sup,
                "Кількість планова": 10000, "Сума по замовленню": 48450}
        if profile == "foil":
            base["Валюта"] = "EUR"
        for r_, kv in ((3, base),) + tuple(edits):
            for k_, v_ in kv.items():
                ws_.cell(r_, h_[k_]).value = v_
        if with_sup:
            sw_ = w_["Постачальники"]
            for c_, v_ in zip("ABCDEFG", [sup, "China", "CN", "Море + Європа" if profile == "foil" else "Європа",
                                          *( (20, 60, 20) if profile == "foil" else (0, 100, 0))]):
                sw_[f"{c_}2"] = v_
        w_.save(src)
        out = os.path.join(d, f"{name}_b.xlsx")
        zf.build(src, out, profile=profile)
        o_ = openpyxl.load_workbook(out, data_only=True)[zf.SHEET]
        return o_.cell(3, h_["Що далі"]).value, o_.cell(3, h_["Статус"]).value, o_, h_

    cases = [
        ("база", [], True, "Оплатити 1-шу частину", "Заявка"),
        ("без_довідника", [], False, "⚠ Постачальника немає на листі «Постачальники» — додайте його там або оберіть зі списку", "Заявка"),
        ("дата_текстом", [(3, {"Дата оплати 1-ї частини (фактична)": "05.09.2026"})], True,
         "⚠ «Дата оплати 1-ї частини» — не дата (потрібно ДД.ММ.РРРР)", "⚠ див. «Що далі»"),
        ("кг_у_числі", [(3, {"Кількість планова": "10 000 кг"})], True,
         "⚠ «Кількість планова» — не число (без літер і «кг»)", "Заявка"),
        ("сума_текстом", [(3, {"Сума по замовленню": "48 450,00"})], True,
         "⚠ «Сума по замовленню» — не число (без літер і валюти)", "Заявка"),
        ("2га_без_1ї", [(3, {"Дата оплати 2-ї частини (фактична)": D_(2026, 11, 1)})], True,
         "⚠ Є дата оплати 2-ї частини, а 1-ї немає — внесіть «Дата оплати 1-ї частини»", "У дорозі (пливе)"),
        ("дата_до_заявки", [(3, {"Дата оплати 1-ї частини (фактична)": D_(2026, 11, 1)})], True,
         "⚠ «Дата оплати 1-ї частини» раніша за «Дата заявки» — перевірте дати", "Склад постачальника"),
        ("без_коду", [(3, {"Внутренний код ТМЦ": None})], True, "⚠ Немає «Внутренний код ТМЦ» — внесіть код", None),
        ("без_суми", [(3, {"Сума по замовленню": None})], True, "⚠ Немає суми замовлення — внесіть «Сума по замовленню»", "Заявка"),
        ("контейнер_двічі", [(3, {"№ контейнера": 1, "Сума контейнера": 2460}),
                             (4, {"Дата заявки": D_(2026, 12, 1), "Внутренний код ТМЦ": 87002, "Кількість планова": 8000,
                                  "Сума по замовленню": 38760, "№ контейнера": 1, "Сума контейнера": 2460})], True,
         "⚠ Сума контейнера №1 вписана в кількох рядках — лишіть в одному", "Заявка"),
    ]
    for name, edits, with_sup, nx_exp, st_exp in cases:
        nx, st, *_ = make("f_" + name, edits, with_sup)
        check(f"1.33.1: «Що далі» (фольга) — {name}: {nx_exp[:60]}", (nx or None) == (nx_exp or None)
              and (st or None) == (st_exp or None), str((nx, st)))
    lcases = [("сума_текстом", {"Сума по замовленню": "900 €"}, "⚠ «Сума по замовленню» — не число (без літер і валюти)"),
              ("дата_текстом", {"Дата заявки": "01.12.2026"}, "⚠ «Дата заявки» — не дата (потрібно ДД.ММ.РРРР, а не текст)"),
              ("оплата_до_заявки", {"Фактична дата оплати (після неї — «У дорозі»)": D_(2026, 11, 1)},
               "⚠ «Фактична дата оплати» раніша за «Дата заявки» — перевірте дати")]
    for name, kv, nx_exp in lcases:
        nx, st, *_ = make("l_" + name, [(3, kv)], True, "lak")
        check(f"1.33.1: «Що далі» (лаки) — {name}", nx == nx_exp, str(nx))
    # формула: ISNUMBER / MATCH / IFERROR; довжина в межах Excel (8192)
    zf._activate("foil")
    f_ = zf.formulas(5)
    check("1.33.1: формула «Що далі» — ISNUMBER, ISNA(MATCH(…)), IFERROR; довжина < 8192",
          "ISNUMBER(" in f_["next"] and "ISNA(MATCH(" in f_["next"] and f_["next"].startswith("IFERROR(")
          and len(f_["next"]) < 8192 and f_["status"].startswith("IFERROR("), str(len(f_["next"])))
    # перевірки введення: числа й дати
    _, _, o_, h_ = make("dv", [])
    dvs = {}
    for v_ in openpyxl.load_workbook(os.path.join(d, "dv_b.xlsx"))[zf.SHEET].data_validations.dataValidation:
        for rg in str(v_.sqref).split():
            dvs[rg.split("3:")[0]] = v_.type
    check("1.33.1: перевірка введення: числа (кількість, сума) і дати (заявка, оплати) — з повідомленням про помилку",
          all(dvs.get(zf.L[k]) == "decimal" for k in ("D", "F", "M")) and all(dvs.get(zf.L[k]) == "date" for k in "AHJQ"),
          str(dvs))
    # одне зауваження на невідомого постачальника (а не на кожен рядок)
    r_ = run_processing({**p, "zayavky": os.path.join(d, "f_без_довідника_b.xlsx")}, os.path.join(d, "o1"),
                        overrides={"zayavky": {"today": "2026-12-23"}})
    check("1.33.1: ZUnknownSupplier — одне зауваження на постачальника", r_["problems"].get("ZUnknownSupplier") == 1,
          str(r_["problems"]))


def KEYS_ORDER_OK(zf):
    k = zf.KEYS
    return k.index("pl_plan") + 1 == k.index("pl_fact") and k.index("pl_fact") + 1 == k.index("eu_disp") \
        and k.index("eu_disp") + 1 == k.index("terms_uk")

if __name__ == "__main__":
    sys.exit(main())
