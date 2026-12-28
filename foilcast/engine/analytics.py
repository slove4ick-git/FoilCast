"""Аналітика закупівель (C2–C4): «Що змінилося» (порівняння з попереднім звітом), «Графік запасу», «Ціни».

Дані для порівняння — прихований лист «_Знімок» у кожному результаті (стан на дату звіту).
"""
import datetime as dt
import glob
import os

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from . import notes, readers, terms
from foilcast import i18n as _i18n
from foilcast.i18n import _L

FONT = "Arial"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR = PatternFill("solid", start_color="D9E1F2")
# Назви аркушів (текст поточної мови); рішення й читання — за ідентифікаторами (terms.sheet / terms.get_sheet)
# Назви аркушів — мовою ЗВІТУ, обчислюються ПРИ ДОСТУПІ (`analytics.STOCK`), а не при імпорті
_SHEET_IDS = {"SNAP": "snapshot", "STOCK_DATA": "stock_data", "CHANGES": "changes", "STOCK": "stock", "PRICES": "prices"}


def __getattr__(name):
    if name in _SHEET_IDS:
        return terms.sheet(_SHEET_IDS[name])
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


def _sh(name):
    return terms.sheet(_SHEET_IDS[name])


def _f(size=9, **kw):
    return Font(name=FONT, size=size, **kw)


def _head(ws, r, titles, widths=None):
    for k, t in enumerate(titles, 1):
        c = ws.cell(r, k, t)
        c.font, c.fill, c.border = _f(bold=True), HDR, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30
    for k, w in enumerate(widths or [], 1):
        if w:
            ws.column_dimensions[get_column_letter(k)].width = max(ws.column_dimensions[get_column_letter(k)].width
                                                                  or 0, w)


def _row(ws, r, vals, fmts=None):
    for k, v in enumerate(vals, 1):
        c = ws.cell(r, k, v)
        c.font, c.border = _f(), BORDER
        f = (fmts or {}).get(k)
        if f:
            c.number_format = f
    return r


def _code(v):
    return readers.norm_code(v)


def batch_key(code, date_req, qty, total):
    d = date_req.isoformat() if isinstance(date_req, (dt.date, dt.datetime)) else ""
    n = lambda x: f"{x:g}" if isinstance(x, (int, float)) else ""
    return f"{_code(code)}|{d}|{n(qty)}|{n(total)}"


def _cur_of(batch_row):
    """Валюта рядка «batch» знімка (з 1.20.0 — 9-й елемент; старі знімки — USD)."""
    return (batch_row[8] if len(batch_row) > 8 and batch_row[8] else "USD")


def _by_cur(pairs):
    out = {}
    for cur, v in pairs:
        out[cur] = round(out.get(cur, 0) + (v or 0), 2)
    return out


def money_text(by_cur, digits=0, default="USD"):
    """{"USD": 7500, "EUR": 1200} -> «7 500 $ · 1 200 €» (порядок USD, EUR, UAH)."""
    CURRENCIES, CUR_SYMBOL = terms.currencies(), terms.cur_symbol
    keys = [c for c in CURRENCIES if c in by_cur] + [c for c in by_cur if c not in CURRENCIES]
    parts = [f"{by_cur[c]:,.{digits}f} {CUR_SYMBOL(c)}".replace(*_i18n.thousands_sep()) for c in keys if by_cur[c]]
    return " · ".join(parts) if parts else f"0 {CUR_SYMBOL(default)}"


# ---------------------------------------------------------------- C2: знімок і порівняння
def snapshot_rows(items, price_log, meta):
    rows = [("meta", meta.get("version"), (meta.get("today") or dt.date.today()).isoformat(),
             meta["started"].strftime("%Y-%m-%d %H:%M:%S"))]
    for it in items:
        code = _code(it.get("code"))
        batches = it.get("batches") or []
        ost = it.get("ost_qty") if isinstance(it.get("ost_qty"), (int, float)) else 0
        qty_b = sum(b.get("qty") or 0 for b in batches if isinstance(b.get("qty"), (int, float)))
        unpaid = sum((b["v"].get("unpaid") or 0) for b in batches if isinstance(b["v"].get("unpaid"), (int, float)))
        # 1.24.0: 8-й елемент — % націнки посередник коду (для «Що змінилося»); старі знімки — без нього
        mk = next((b.get("markup_pct") for b in batches if b.get("markup_pct") is not None), None)
        if mk is None and meta.get("markup_of"):
            mk = meta["markup_of"](it.get("code"))[0]
        rows.append(("item", code, it.get("name"), ost, qty_b, ost + qty_b, unpaid, mk))
        for b in batches:
            # стан партії й вид оплати в знімку — ідентифікатори (знімок не залежить від мови звіту)
            opened = ";".join(f"{p.get('type_id') or p['type']}={p['sum']:.2f}" for p in b.get("payments") or [])
            rows.append(("batch", batch_key(code, b.get("date_req"), b.get("qty_plan"), b.get("total_plan")),
                         code, it.get("name"), b.get("state"), b.get("qty"), opened, b.get("supplier"),
                         b.get("currency") or terms.default_currency()))
    for rec in price_log or []:
        if rec.get("arrived"):
            rows.append(("arrived", batch_key(rec["code"], rec.get("date"), rec.get("qty"), rec.get("total")),
                         _code(rec["code"]), rec.get("name"), rec.get("qty")))
    return rows


def write_snapshot(wb, rows):
    ws = wb.create_sheet(_sh("SNAP"))
    ws.append([_L("Службовий лист: стан звіту для порівняння з наступним (не змінюйте)")])
    for r in rows:
        ws.append(list(r))
    ws.sheet_state = "hidden"


def find_previous(out_dir, current):
    """Найновіший інший result_*.xlsx у папці результату, що містить «_Знімок»."""
    import openpyxl
    files = [p for p in glob.glob(os.path.join(out_dir or ".", "result_*.xlsx"))
             if os.path.normcase(os.path.abspath(p)) != os.path.normcase(os.path.abspath(current))
             and not os.path.basename(p).startswith("~$")
             # 1.21.0: лаки порівнюються лише з лаками, фольга — з фольгою
             and terms.material_of_filename(os.path.basename(p)) == terms.material_of_filename(os.path.basename(current))]
    files.sort(key=os.path.getmtime, reverse=True)
    for p in files[:20]:
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        except Exception:
            continue
        try:
            snap_ws = terms.get_sheet(wb, "snapshot")
            if snap_ws is None:
                continue
            rows = [r for r in snap_ws.iter_rows(min_row=2, values_only=True) if r and r[0]]
            return p, rows
        finally:
            wb.close()
    return None, None


def _parse(rows):
    snap = {"meta": None, "item": {}, "batch": {}, "arrived": set()}
    for r in rows:
        kind = r[0]
        if kind == "meta":
            snap["meta"] = r
        elif kind == "item":
            snap["item"][str(r[1])] = r
        elif kind == "batch":
            snap["batch"][str(r[1])] = r
        elif kind == "arrived":
            snap["arrived"].add(str(r[1]))
    return snap


def _sid(state):
    """Стан зі знімка (id або назва в будь-якій мові) -> id; невпізнане лишається текстом."""
    return terms.state_id(state) or (state or "")


def _opened(s):
    out = {}
    for part in (s or "").split(";"):
        if "=" in part:
            t, v = part.split("=", 1)
            t = terms.part_id(t) or t
            try:
                out[t] = float(v)
            except ValueError:
                pass
    return out


def compare(prev_rows, cur_rows, stock_drop_percent=70):
    p, c = _parse(prev_rows), _parse(cur_rows)
    res = {"new": [], "arrived": [], "gone": [], "paid": [], "state": [], "stock": [], "stock_drops": [],
           "markup": []}
    for k, r in c["batch"].items():
        if k not in p["batch"] and k not in p["arrived"]:
            res["new"].append(r)
    for k, r in p["batch"].items():
        if k in c["batch"]:
            now = c["batch"][k]
            if _sid(r[4]) != _sid(now[4]):          # старі знімки зберігали назву стану — порівнюємо за ідентифікатором
                res["state"].append((r, now))
            before, after = _opened(r[6]), _opened(now[6])
            for t, v in before.items():
                if t not in after:
                    res["paid"].append((now, t, v))
        elif k in c["arrived"]:
            res["arrived"].append(r)
        else:
            res["gone"].append(r)
    for code, r in c["item"].items():
        o = p["item"].get(code)
        o_ost, o_tot = (o[3] or 0, o[5] or 0) if o else (0, 0)
        if round((r[3] or 0) - o_ost, 3) or round((r[5] or 0) - o_tot, 3):
            res["stock"].append((code, r[2], o_ost, r[3] or 0, o_tot, r[5] or 0))
        # 1.24.0: зміна % націнки посередник (лише якщо обидва знімки її містять)
        if o and len(o) > 7 and len(r) > 7 and isinstance(o[7], (int, float)) and isinstance(r[7], (int, float)) \
                and round(float(o[7]) - float(r[7]), 6):
            res["markup"].append((code, r[2], float(o[7]), float(r[7])))
        if o_ost > 0:
            drop = (o_ost - (r[3] or 0)) / o_ost * 100
            if drop >= float(stock_drop_percent):
                res["stock_drops"].append((code, r[2], round(o_ost, 3), round(r[3] or 0, 3), round(drop, 1)))
    res["counts"] = {"new": len(res["new"]), "paid": len(res["paid"]),
                     "arrived": len(res["arrived"]), "state": len(res["state"]), "markup": len(res["markup"]),
                     "paid_sum": round(sum(v for _r, _t, v in res["paid"]), 2),
                     "paid_by_cur": _by_cur((_cur_of(r_), v) for r_, _t, v in res["paid"])}
    res["prev_meta"] = p["meta"]
    return res


def write_changes(wb, res, prev_path, meta, settings=None):
    ws = wb.create_sheet(_sh("CHANGES"))
    st = lambda s: terms.state_label(_sid(s), settings)       # назва стану для показу
    pt = lambda t: terms.part_label(terms.part_id(t, settings) or t, settings)
    ws.cell(1, 1, _L("ЩО ЗМІНИЛОСЯ з попереднього звіту")).font = _f(14, bold=True)
    for k, w in enumerate([14, 44, 22, 14, 14, 16, 16, 22], 1):
        ws.column_dimensions[get_column_letter(k)].width = w
    if res is None:
        ws.cell(3, 1, _L("Попереднього звіту в папці результату не знайдено — порівняння з'явиться з "
            "наступного запуску (кожен звіт зберігає свій стан на прихованому листі «_Знімок»).")).font = _f(10, italic=True)
        return
    pm = res["prev_meta"] or ("", "", "", "")
    fmt = lambda v: dt.date.fromisoformat(str(v)[:10]).strftime(_i18n.strf_date()) if v else "—"
    ws.cell(2, 1, _L("Порівняно з: {p1} (стан на {p2}, сформовано {p3} {p4}). Поточний звіт — стан на "
            "{p5:%d.%m.%Y}.", p1=os.path.basename(prev_path), p2=fmt(pm[2]), p3=fmt(pm[3]), p4=str(pm[3])[11:16], p5=meta.get('today') or dt.date.today())).font = \
        _f(9, italic=True, color="595959")
    cnt = res["counts"]
    ws.cell(3, 1, _L("Нових заявок: {p1} · Оплачено частин: {p2} на {p3} · Прийшло партій: {p4} · "
            "Змінився стан: {p5}", p1=cnt['new'], p2=cnt['paid'], p3=money_text(cnt.get('paid_by_cur') or {'USD': cnt['paid_sum']}), p4=cnt['arrived'], p5=cnt['state'])
                  + (_L(" · Змінився % націнки: {p1}", p1=cnt['markup']) if cnt.get("markup") else "")).font = \
        _f(11, bold=True)
    r = 5
    sections = [
        (_L("НОВІ ЗАЯВКИ"), [_L("Код"), _L("Наименование"), _L("Постачальник"), _L("Кількість, @@UNIT@@"), _L("Стан")],
         [(x[2], x[3], x[7], x[5], st(x[4])) for x in res["new"]], {4: "#,##0"}),
        (_L("ОПЛАЧЕНО (частина була відкрита в попередньому звіті, тепер оплачена)"),
         [_L("Код"), _L("Наименование"), _L("Вид оплати"), _L("Сума"), _L("Стан зараз"), _L("Валюта")],
         [(x[2], x[3], pt(t), v, st(x[4]), _cur_of(x)) for x, t, v in res["paid"]], {4: "#,##0.00"}),
        (_L("ПРИЙШЛО (відмічено «Прихід»)"), [_L("Код"), _L("Наименование"), _L("Постачальник"), _L("Кількість, @@UNIT@@"), _L("Стан до приходу")],
         [(x[2], x[3], x[7], x[5], st(x[4])) for x in res["arrived"]], {4: "#,##0"}),
        (_L("ЗМІНИВСЯ СТАН ПАРТІЇ"), [_L("Код"), _L("Наименование"), _L("Постачальник"), _L("Кількість, @@UNIT@@"), _L("Було"), _L("Стало")],
         [(b[2], b[3], b[7], b[5], st(a[4]), st(b[4])) for a, b in res["state"]], {4: "#,##0"}),
        (_L("ЗНИКЛИ З ФАЙЛА ЗАЯВОК (без позначки «Прихід»)"), [_L("Код"), _L("Наименование"), _L("Постачальник"), _L("Кількість, @@UNIT@@"),
                                                          _L("Стан")],
         [(x[2], x[3], x[7], x[5], st(x[4])) for x in res["gone"]], {4: "#,##0"}),
        (_L("ЗМІНИВСЯ % НАЦІНКИ @@INT_UP@@ (@@INT_PAIR@@)"),
         [_L("Код"), _L("Наименование"), _L("Було, %"), _L("Стало, %"), _L("Δ, п.п.")],
         [(c, n, a, b, b - a) for c, n, a, b in sorted(res.get("markup") or [], key=lambda x: str(x[0]))],
         {3: "0.00", 4: "0.00", 5: "+0.00;-0.00;0"}),
        (_L("ЗМІНА ЗАПАСУ ЗА КОДОМ"), [_L("Код"), _L("Наименование"), _L("Склад було"), _L("Склад стало"), _L("Δ склад"),
                                   _L("Всього було"), _L("Всього стало"), _L("Δ всього")],
         [(c, n, a, b, b - a, ta, tb, tb - ta) for c, n, a, b, ta, tb in
          sorted(res["stock"], key=lambda x: -abs(x[5] - x[4]))],
         {3: "#,##0", 4: "#,##0", 5: "+#,##0;-#,##0;0", 6: "#,##0", 7: "#,##0", 8: "+#,##0;-#,##0;0"}),
    ]
    for title, head, data, fmts in sections:
        ws.cell(r, 1, f"{title}: {len(data)}").font = _f(11, bold=True, color="1F3864")
        r += 1
        if not data:
            ws.cell(r, 1, "—").font = _f()
            r += 2
            continue
        _head(ws, r, head)
        for vals in data:
            r += 1
            _row(ws, r, vals, fmts)
        r += 2
    notes.put(ws["A3"], _L("Порівняння з найновішим попереднім звітом у тій самій папці результату. Партія "
            "впізнається за кодом, датою заявки, кількістю й сумою: якщо їх змінили у файлі "
            "заявок — вона вважатиметься новою, а стара — «зниклою»."))


# ---------------------------------------------------------------- C3: графік запасу
def write_stock(wb, fc, meta, settings):
    traj = (fc or {}).get("traj") or {}
    ws = wb.create_sheet(_sh("STOCK"))
    ws.cell(1, 1, _L("ГРАФІК ЗАПАСУ ПО МІСЯЦЯХ (оберіть матеріал у жовтій клітинці)")).font = _f(13, bold=True)
    if not traj:
        ws.cell(3, 1, _L("Немає матеріалів зі списанням за останні місяці — графік будувати нема з чого.")).font = _f(10)
        return None
    ds = wb.create_sheet(_sh("STOCK_DATA"))
    cols = [_L("Ключ"), _L("Матеріал"), "№", _L("Місяць"), _L("Запас на початок"), _L("Надходження (замовлено)"),
            _L("Рекомендовані заявки"), _L("Списання (прогноз)"), _L("Запас без нових заявок"), _L("Запас із рекомендованими"),
            _L("Страховий запас")]
    ds.append(cols)
    keys = ["month", "start", "arrivals", "new", "consumption", "end_no", "end_with", "safety"]
    order = sorted(traj.values(), key=lambda t: (not t["deficit"], str(t["name"] or ""), str(t["code"])))
    labels = []
    for t in order:
        lab = f"{t['code']} — {readers.norm_text(t['name'])}"[:90]
        labels.append(lab)
        for i, m in enumerate(t["rows"], 1):
            ds.append([f"{lab}|{i}", lab, i] + [m[k] for k in keys])
    for i, lab in enumerate(labels, 1):
        ds.cell(i, 13, lab)
    n = ds.max_row
    ds.sheet_state = "hidden"
    D = f"'{_sh('STOCK_DATA')}'"
    sel = ws.cell(2, 2, labels[0])
    ws.cell(2, 1, _L("Матеріал")).font = _f(10, bold=True)
    sel.fill, sel.border, sel.font = PatternFill("solid", start_color="FFF2CC"), BORDER, _f(10, bold=True)
    ws.merge_cells("B2:F2")
    dv = DataValidation(type="list", formula1=f"{D}!$M$1:$M${len(labels)}", allow_blank=False)
    dv.add("B2")
    ws.add_data_validation(dv)
    notes.put(ws["A2"], _L("Оберіть код зі списку (спершу — матеріали, яким загрожує дефіцит). Таблиця й графік "
            "перебудуються."))
    head = [_L("Місяць"), _L("Запас на початок"), _L("Надходження (замовлено)"), _L("Рекомендовані заявки"), _L("Списання (прогноз)"),
            _L("Запас без нових заявок"), _L("Запас із рекомендованими"), _L("Страховий запас")]
    _head(ws, 4, head, [18, 14, 16, 16, 14, 16, 16, 14])
    h = len(next(iter(traj.values()))["rows"])
    for i in range(1, h + 1):
        r = 4 + i
        for k in range(len(head)):
            src_col = get_column_letter(4 + k)
            c = ws.cell(r, k + 1, f'=IFERROR(INDEX({D}!${src_col}$2:${src_col}${n},'
                                  f'MATCH($B$2&"|"&{i},{D}!$A$2:$A${n},0)),"")')
            c.font, c.border = _f(), BORDER
            if k:
                c.number_format = "#,##0"
    last = 4 + h
    tips = {"B4": _L("Скільки матеріалу на початок місяця (склад + усе, що вже прийшло)."),
            "C4": _L("Партії з файла заявок, що прийдуть цього місяця (у дорозі, склад постачальника, "
            "виробництво)."),
            "D4": _L("Рекомендовані заявки з «Прогнозу закупівель» — у місяці фактичного приходу (заявка "
            "+ виготовлення + доставка). Запізніла заявка з'являється пізніше за місяць "
            "дефіциту; прихід за горизонтом не показано."),
            "E4": _L("Прогнозне списання у виробництво за місяць (середнє; з сезонністю, якщо її увімкнено)."),
            "F4": _L("Якщо нічого не замовляти: опускається нижче страхового — буде дефіцит; нижче 0 — "
            "матеріал закінчиться."),
            "G4": _L("Запас, якщо подати рекомендовані заявки в дати з «Прогнозу закупівель»: кожна "
            "заявка додається в місяці свого приходу. Нижче страхового (червоне) — до приходу "
            "запізнілої заявки матеріалу не вистачить."),
            "H4": _L("Мінімальний запас «про всяк випадок» = страхові місяці × місячне списання.")}
    for ref, t in tips.items():
        notes.put(ws[ref], t)
    ws.conditional_formatting.add(
        f"F5:F{last}", _rule(f'AND(ISNUMBER(F5),F5<H5)', "FFC7CE", "9C0006"))
    ws.conditional_formatting.add(  # 1.18.0 Ф2: запас із рекомендованими нижче страхового — запізніла заявка
        f"G5:G{last}", _rule(f'AND(ISNUMBER(G5),G5<H5)', "FFC7CE", "9C0006"))
    bar = BarChart()
    bar.style = 6
    bar.type = "col"
    bar.add_data(Reference(ws, min_col=3, max_col=5, min_row=4, max_row=last), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    line = LineChart()
    line.add_data(Reference(ws, min_col=6, max_col=8, min_row=4, max_row=last), titles_from_data=True)
    for i, (sr, color, dash) in enumerate(zip(
            line.series, ("C00000", "2F5597", "7F7F7F"), (None, None, "dash"))):
        sr.graphicalProperties.line.solidFill = color
        sr.graphicalProperties.line.width = 28000
        if dash:
            sr.graphicalProperties.line.dashStyle = dash
        if i < 2:
            sr.marker = Marker(symbol="circle", size=5)
            sr.marker.spPr = GraphicalProperties(solidFill=color, ln=LineProperties(solidFill=color))
        sr.smooth = False
    bar.title = _L("Запас, надходження і списання по місяцях, @@UNIT@@")
    bar.x_axis.title = _L("Місяць")
    bar.x_axis.tickLblPos = "low"
    bar.x_axis.majorTickMark = "out"
    bar.x_axis.majorGridlines = ChartLines()
    bar.y_axis.title = _L("@@UNIT@@")
    bar.y_axis.numFmt = "#,##0"
    bar.y_axis.tickLblPos = "nextTo"
    bar.y_axis.majorGridlines = ChartLines()
    for ax in (bar.x_axis, bar.y_axis, line.x_axis, line.y_axis):
        ax.delete = False  # openpyxl 3.1+ за замовчуванням ховає осі
    for t in (bar.title, bar.x_axis.title, bar.y_axis.title):
        t.overlay = False  # без overlay=0 Excel кладе підписи поверх області побудови
    bar += line
    bar.height, bar.width = 10, 26
    bar.legend.position = "b"
    bar.legend.overlay = False
    ws.add_chart(bar, f"A{last + 2}")
    ws.freeze_panes = "A5"
    from .writer import _print_setup
    _print_setup(ws, _sh("STOCK"), meta, fit_height=1)
    return len(labels)


def _rule(formula, fill, font):
    from openpyxl.formatting.rule import FormulaRule
    return FormulaRule(formula=[formula], fill=PatternFill("solid", start_color=fill, end_color=fill),
                       font=Font(color=font, bold=True))


# ---------------------------------------------------------------- C4: ціни
def write_prices(wb, price_log, item_codes, meta):
    ws = wb.create_sheet(_sh("PRICES"))
    ws.cell(1, 1, _L("ЦІНИ В ДИНАМІЦІ (ціна за @@UNIT@@ = Загальна вартість / Кількість у заявці, у валюті "
            "заявки; різні валюти одного коду — окремими рядками)")).font = _f(13, bold=True)
    recs = [r for r in price_log or [] if _code(r["code"]) in item_codes]
    if not recs:
        ws.cell(3, 1, _L("У файлі заявок немає заявок із сумою й кількістю — ціни рахувати нема з чого.")).font = _f(10)
        return {"codes": 0, "up": 0}
    by = {}
    for r in recs:
        by.setdefault((_code(r["code"]), r.get("currency") or terms.default_currency()), []).append(r)
    for v in by.values():
        v.sort(key=lambda r: (r.get("date") or dt.date.min, r.get("row") or 0))
    head = [_L("Код"), _L("Наименование"), _L("Заявок"), _L("Перша заявка"), _L("Остання заявка"), _L("Перша ціна"), _L("Остання ціна"),
            _L("Зміна, %"), _L("Середньозважена ціна"), _L("Мін. ціна"), _L("Макс. ціна"), _L("Постачальник (остання)"), _L("Валюта")]
    _head(ws, 3, head, [12, 40, 8, 12, 12, 11, 11, 10, 13, 11, 11, 22, 8])
    tips = {"H3": _L("Остання ціна порівняно з першою: червоне — подорожчало, зелене — подешевшало."),
            "I3": _L("Σ вартість / Σ @@UNIT@@ за всіма заявками коду — реальна середня ціна закупівлі."),
            "C3": _L("Скільки заявок цього коду у файлі (включно з тими, що вже прийшли).")}
    for ref, t in tips.items():
        notes.put(ws[ref], t)
    r = 3
    up = 0
    for code, rs in sorted(by.items(), key=lambda kv: readers.norm_text(kv[1][-1].get("name"))):
        r += 1
        first, last = rs[0], rs[-1]
        ch = (last["price"] / first["price"] - 1) if first["price"] else None
        wavg = sum(x["total"] for x in rs) / sum(x["qty"] for x in rs)
        vals = [first["code_raw"], last.get("name"), len(rs), first.get("date"), last.get("date"), first["price"],
                last["price"], ch, wavg, min(x["price"] for x in rs), max(x["price"] for x in rs), last.get("supplier"),
                code[1]]
        _row(ws, r, vals, {4: _i18n.xl_date(), 5: _i18n.xl_date(), 6: "#,##0.00", 7: "#,##0.00", 8: "+0.0%;-0.0%;0%",
                           9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"})
        if ch and abs(ch) >= 0.0005:
            up += 1 if ch > 0 else 0
            ws.cell(r, 8).font = _f(bold=True, color="9C0006" if ch > 0 else "006100")
            ws.cell(r, 8).fill = PatternFill("solid", start_color="FFC7CE" if ch > 0 else "C6EFCE")
    r += 3
    ws.cell(r, 1, _L("Усі заявки за датою")).font = _f(11, bold=True, color="1F3864")
    r += 1
    _head(ws, r, [_L("Код"), _L("Наименование"), _L("Дата заявки"), _L("Постачальник"), _L("Кількість, @@UNIT@@"), _L("Загальна вартість"),
                  _L("Ціна / @@UNIT@@"), _L("Зміна до попередньої"), _L("Прийшла"), _L("Валюта")])
    for code, rs in sorted(by.items(), key=lambda kv: readers.norm_text(kv[1][-1].get("name"))):
        prev = None
        for x in rs:
            r += 1
            ch = (x["price"] / prev - 1) if prev else None
            _row(ws, r, [x["code_raw"], x.get("name"), x.get("date"), x.get("supplier"), x["qty"], x["total"],
                         x["price"], ch, _L("так") if x.get("arrived") else "", code[1]],
                 {3: _i18n.xl_date(), 5: "#,##0", 6: "#,##0.00", 7: "#,##0.00", 8: "+0.0%;-0.0%;0%"})
            if ch and abs(ch) >= 0.0005:
                ws.cell(r, 8).font = _f(bold=True, color="9C0006" if ch > 0 else "006100")
            prev = x["price"]
    ws.freeze_panes = "C4"
    return {"codes": len({k[0] for k in by}), "up": up}
