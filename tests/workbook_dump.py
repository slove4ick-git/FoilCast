"""1.17.0 етап 7: дамп значень листів «Зведення», «Графік запасу», «Запас_дані» на СИНТЕТИЧНИХ даних — для регресії
з 1.16.0 (tests/fixtures/workbook_baseline_1.16.0.json). Еталон знято пакетом етапу 1: writer / analytics у ньому —
код 1.16.0 без змін, forecast.build звірено з forecast_baseline_1.16.0.json. Даних ≥ 12 міс. немає, тому виправлення
C6 на еталон не впливає. Запуск окремо: python tests/workbook_dump.py . out.json "{}".
1.18.0 Ф9: tests/fixtures/workbook_baseline_1.18.0.json — той самий дамп на типових налаштуваннях 1.18.0
(python tests/workbook_dump.py . tests/fixtures/workbook_baseline_1.18.0.json "{}"); еталон 1.16.0 не видалено."""
import sys, os, json, tempfile, warnings, datetime as dt
warnings.filterwarnings("ignore")

SHEETS = ("Зведення", "Графік запасу", "Запас_дані")
def norm(v):
    if isinstance(v, (dt.date, dt.datetime)): return v.isoformat()
    if isinstance(v, float): return round(v, 6)
    return v
def dump(ov):
    import openpyxl
    from tests import synth
    from foilcast.engine import run_processing
    t = tempfile.mkdtemp(); p = synth.make_all(os.path.join(t, "in"))
    spf = os.path.join(t, "in", "sp_fc.xlsx")
    w = openpyxl.Workbook(); s = w.active
    for _ in range(4): s.append(["Звіт"])
    s.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
    for m in (8, 9, 10):
        s.append([dt.datetime(2026, m, 15), 90001, "Тест фольга А", 300, "Материалы - Папір - Фольга - Фольга закупівельна - Тест"])
    w.save(spf)
    res = {}
    for name, paths in (("synth", p), ("synth_fc", {**p, "spysano": spf})):
        r = run_processing(paths, os.path.join(t, "o_" + name), overrides={"zayavky": {"today": "2026-11-13"}, **ov})
        wb = openpyxl.load_workbook(r["output_path"])
        res[name] = {sh: [[norm(c.value) for c in row] for row in wb[sh].iter_rows()] for sh in SHEETS if sh in wb.sheetnames}
    return res


def project_118(res):
    """1.19.0–1.22.0 -> розкладка 1.18 для регресії з еталонами 1.16.0 / 1.18.0.
    Прибираються колонки, яких у 1.18 не було: «У дорозі (їде Європою)», «Планова дата поставки в Європу»
    (1.19.0), «Очікує транспорту для перевезення Європою» (FoilCast 0.7.0) і колонки націнки «Націнка (COMPANY - Intermediary): …» (1.22.0). Посилання формул перенумеровуються,
    доданок «+N(<їде Європою>n)» у «Всього» прибирається; назви повертаються до 1.18 («У дорозі», «…, $» без
    суфікса «(Intermediary - виробник)», «Дата оплати залишкових 20% (планова)», «Залишкова сума оплати, $»).
    Синтетичні партії без постачальника — маршрут «Море + Європа» без дат Польщі, тож усе «У дорозі» = «пливе»."""
    import re
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
    out = json.loads(json.dumps(res, ensure_ascii=False))
    ren = {"1-ша частина, $": "1-ша частина авансу 20%, $", "2-га частина, $": "2-га частина авансу 60%, $",
           "Планова дата оплати 1-ї частини": "Планова дата оплати авансу 20%",
           "Планова дата оплати 2-ї частини": "Планова дата оплати авансу 60%",
           "Дата завершальної оплати (планова)": "Дата оплати залишкових 20% (планова)",
           "Завершальна оплата, $": "Залишкова сума оплати, $", "У дорозі (пливе)": "У дорозі"}
    for ds in out.values():
        rows = ds.get("Зведення")
        if not rows or len(rows) < 2:
            continue
        lg = [k for k, v in enumerate(rows[0]) if str(v or "").startswith("Легенда:")]   # 1.32.0: легенда праворуч
        if lg:
            rows = ds["Зведення"] = [r[:lg[0] - 1] for r in rows]
        hdr = rows[1]
        drop = {k for k, v in enumerate(hdr) if v in ("У дорозі (їде Європою)", "Планова дата поставки в Європу", "Очікує транспорту для перевезення Європою")
                or str(v or "").startswith("Націнка (COMPANY - Intermediary)")}
        if not drop:
            continue
        eu = hdr.index("У дорозі (їде Європою)") if "У дорозі (їде Європою)" in hdr else None
        aw = hdr.index("Очікує транспорту для перевезення Європою") if "Очікує транспорту для перевезення Європою" in hdr else None
        newi = {}
        n = 0
        for k in range(len(hdr)):
            if k not in drop:
                newi[k + 1] = n + 1
                n += 1

        def fx(v):
            if not (isinstance(v, str) and v.startswith("=")):
                return v
            if eu is not None:
                v = re.sub(r"\+N\(" + gl(eu + 1) + r"\d+\)", "", v)
            if aw is not None:   # 0.7.0: «Очікує транспорту…» — доданок у «Всього»
                v = re.sub(r"\+N\(" + gl(aw + 1) + r"\d+\)", "", v)
            return re.sub(r"(?<![A-Z])([A-Z]{1,3})(\d+)",
                          lambda m: (gl(newi[ci(m.group(1))]) if ci(m.group(1)) in newi else m.group(1)) + m.group(2), v)
        new = [[fx(v) for k, v in enumerate(r) if k not in drop] for r in rows]
        new[1] = [(ren.get(v.replace(" (Intermediary - виробник)", ""), v.replace(" (Intermediary - виробник)", ""))
                   if isinstance(v, str) else v) for v in new[1]]
        ds["Зведення"] = new
    return out

if __name__ == "__main__":
    root, out, ov = sys.argv[1], sys.argv[2], json.loads(sys.argv[3])
    sys.path.insert(0, root)
    json.dump(dump(ov), open(out, "w", encoding="utf-8"), ensure_ascii=False)
