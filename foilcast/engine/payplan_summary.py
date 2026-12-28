"""1.23.0: окремий підсумковий Excel-файл плану оплат по фользі та лаках.

Джерело — лист «Оплати_список» двох останніх результатів у папці результату: фольга (result_….xlsx) і лаки
(result_…_Лаки.xlsx). Беруться лише реальні заявки (джерело «Заявка»), прогнозні закупівлі — ні. Суми не
перераховуються між валютами: кожна валюта — окрема таблиця. Значення статичні — станом на дату формування
(файл перебудовується після кожного формування звіту фольги або лаків).
"""
import datetime as dt
import glob
import os
import re

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import readers, terms
from foilcast import i18n as _i18n
from foilcast.i18n import _L
from foilcast.i18n import lazy

PREFIX_KEY = "file.payplan_prefix"          # префікс імені файла — термін каталогу (мова звіту), обчислюється при запису
def _materials():
    """(id, підпис) мовою звіту — обчислюється при виклику."""
    return tuple((m, terms.material_label(m)) for m in terms.MATERIALS)
MK = "@@INT_MARKUP@@"
TOT = "@@INT_PAY_TOTAL@@"
BUCKETS = lazy((("overdue", "Протерміновано"), ("d7", "0–7 дн."), ("d30", "8–30 дн."), ("later", "> 30 дн."),
           ("nodate", "Без планової дати")), "report")
FONT = "Arial"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR = PatternFill("solid", start_color="F2F2F2")
_STAMP = re.compile(r"result_(\d{4}-\d{2}-\d{2})_(\d{6})")


def _is_result(path):
    b = os.path.basename(path)
    return (b.startswith("result_") and b.lower().endswith(".xlsx") and not b.startswith("~$")
            and not terms.contains_label("file.summary_suffix", b))


def find_latest(out_dir, profile):
    """Найновіший результат профілю ('foil' / 'lak') у папці (за часом зміни файла)."""
    files = [p for p in glob.glob(os.path.join(out_dir or ".", "result_*.xlsx")) if _is_result(p)
             and (terms.material_of_filename(os.path.basename(p)) == profile)]
    return max(files, key=os.path.getmtime) if files else None


def _formed(path):
    m = _STAMP.search(os.path.basename(path))
    if m:
        try:
            return dt.datetime.strptime(m.group(1) + m.group(2), "%Y-%m-%d%H%M%S")
        except ValueError:
            pass
    return dt.datetime.fromtimestamp(os.path.getmtime(path))


def _d(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def read_payments(path, sheet="Оплати_список"):
    """Платежі реальних заявок із листа «Оплати_список» (за назвами колонок; старі результати теж читаються)."""
    import warnings as _w
    with _w.catch_warnings():
        _w.simplefilter("ignore")   # динамічна область друку «План оплат» — openpyxl попереджає, на дані не впливає
        wb = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet_name = terms.find_sheet_name(wb.sheetnames, "payments_list", extra=(sheet,))
        if sheet_name is None:
            return []
        rows = wb[sheet_name].iter_rows(values_only=True)
        head = [terms.norm(h) for h in next(rows, ())]

        def ix(cid=None, prefix=None, literal=None):
            """Колонка за ідентифікатором (підпис у будь-якій мові каталогів), за початком підпису або за точним текстом."""
            names = [terms.norm(x) for x in terms.labels("paycol." + cid)] if cid else []
            if literal:
                names.append(terms.norm(literal))
            for n in names:
                if n in head:
                    return head.index(n)
            if prefix:
                pf = [terms.norm(x) for x in terms.labels(prefix)]
                for i, h in enumerate(head):
                    if any(h.startswith(x) for x in pf):
                        return i
            return None
        col = {"type": ix("type"), "plan": ix("plan"), "code": ix("code"),
               "name": ix("name"), "qty": ix("qty"), "sum": ix(prefix="paycol.sum_prefix"),
               "state": ix("state"), "date_req": ix("date_req"), "src": ix("source"),
               "supplier": ix("supplier"), "cur": ix("currency"), "markup": ix("markup"),
               "share": ix("share"), "shares": ix(prefix="paycol.shares_prefix")}
        out = []
        for r in rows:
            g = lambda k: (r[col[k]] if col[k] is not None and col[k] < len(r) else None)
            if not g("type"):
                continue
            if terms.row_source_id(g("src")) != terms.SRC_REQUEST:
                continue          # прогнозні закупівлі не входять у підсумок
            amount = g("sum")
            if not isinstance(amount, (int, float)) or isinstance(amount, bool):
                continue
            mk = g("markup")
            out.append({"type": g("type"), "plan": _d(g("plan")), "code": g("code"), "name": g("name"),
                        "qty": g("qty"), "sum": float(amount), "state": terms.state_id(g("state")) or g("state"), "date_req": _d(g("date_req")),
                        "supplier": g("supplier"), "currency": readers.norm_text(g("cur")) or terms.default_currency(),
                        "markup": float(mk) if isinstance(mk, (int, float)) and not isinstance(mk, bool) else 0.0,
                        "share": g("share"), "shares": g("shares")})
        return out
    finally:
        wb.close()


def _bucket(p, today):
    if p["plan"] is None:
        return "nodate"
    days = (p["plan"] - today).days
    if days < 0:
        return "overdue"
    return "d7" if days <= 7 else ("d30" if days <= 30 else "later")


def summarize(payments, today):
    """{(матеріал, валюта): {bucket: [сума, націнка, к-сть]}} і {(матеріал, валюта, вид): [сума, націнка, к-сть]}."""
    by_b, by_t = {}, {}
    for p in payments:
        k = (p["material"], p["currency"])
        b = by_b.setdefault(k, {kk: [0.0, 0.0, 0] for kk, _t in BUCKETS})
        x = b[_bucket(p, today)]
        x[0] += p["sum"]
        x[1] += p["markup"]
        x[2] += 1
        t = by_t.setdefault((p["material"], p["currency"], terms.part_id(p["type"]) or p["type"]), [0.0, 0.0, 0])
        t[0] += p["sum"]
        t[1] += p["markup"]
        t[2] += 1
    return by_b, by_t


def _fmt(cur):
    return f'#,##0.00" {terms.cur_symbol(cur)}"'


def _hdr(ws, r, titles, c0=1):
    for k, t in enumerate(titles, c0):
        c = ws.cell(r, k, t)
        c.font, c.fill, c.border = Font(name=FONT, size=9, bold=True), HDR, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build(out_dir, current_path=None, current_profile="foil", today=None, weeks=13, stale_days=7):
    """Будує файл підсумкового плану оплат. -> {"path", "materials": {...}, "payments", "warnings"}."""
    if today is None:                                 # 0.10.0: системна дата — через єдину точку (freshness.system_today)
        from .freshness import system_today
        today = system_today()
    srcs, warnings = {}, []
    for prof, title in _materials():
        path = current_path if (current_path and prof == current_profile) else find_latest(out_dir, prof)
        srcs[prof] = {"title": title, "path": path, "formed": _formed(path) if path else None}
    pays = []
    for prof, info in srcs.items():
        if not info["path"]:
            info["status"] = _L("звіт не знайдено в папці результату — сформуйте звіт «") + info["title"] + "»"
            info["n"] = 0
            warnings.append(_L("План оплат (фольга + лаки): {p1} — {p2}", p1=info['title'], p2=info['status']))
            continue
        try:
            ps = read_payments(info["path"])
        except Exception as exc:  # noqa: BLE001 — пошкоджений / відкритий файл не зупиняє підсумок
            info["status"] = _L("не прочитано ({p1}: {exc})", p1=type(exc).__name__, exc=exc)
            info["n"] = 0
            warnings.append(_L("План оплат (фольга + лаки): {p1} — {p2}", p1=info['title'], p2=info['status']))
            continue
        for p in ps:
            p["material"] = prof                    # ідентифікатор матеріалу (foil | lak); підпис — terms.material_label
        pays += ps
        info["n"] = len(ps)
        age = (today - info["formed"].date()).days
        info["current"] = age <= stale_days
        info["status"] = terms.label("payplan.status_ok") if age <= stale_days else _L("старший за {stale_days} дн. ({age} дн.) — оновіть", stale_days=stale_days, age=age)
        if age > stale_days:
            warnings.append(_L("План оплат (фольга + лаки): звіт «{p1}» сформовано {age} дн. тому", p1=info['title'], age=age))
    by_b, by_t = summarize(pays, today)
    curs = [c for c in terms.currencies() if any(k[1] == c for k in by_b)] + \
        sorted({k[1] for k in by_b} - set(terms.currencies()))

    wb = Workbook()
    ws = wb.active
    ws.title = terms.sheet("summary_total")
    bold = Font(name=FONT, size=9, bold=True)
    base = Font(name=FONT, size=9)
    ws.cell(1, 1, _L("ПЛАН ОПЛАТ: ФОЛЬГА + ЛАКИ — станом на {today:%d.%m.%Y}", today=today)).font = Font(name=FONT, size=13, bold=True)
    ws.cell(2, 1, _L("Суми платежів виробнику {SUP} і націнка посередника {MK}. Кожна валюта — окремо, "
            "без перерахунку. Лише реальні заявки (прогнозні закупівлі не входять). Значення — "
            "на дату формування; файл оновлюється після кожного формування звіту фольги або "
            "лаків.", SUP=terms.sup_suffix(), MK=MK)).font = \
        Font(name=FONT, size=9, italic=True, color="595959")
    r = 4
    _hdr(ws, r, [_L("Матеріал"), _L("Файл результату"), _L("Сформовано"), _L("Платежів"), _L("Стан")])
    for prof, info in srcs.items():
        r += 1
        vals = [info["title"], os.path.basename(info["path"]) if info["path"] else "—",
                info["formed"], info.get("n", 0), info.get("status")]
        for k, v in enumerate(vals, 1):
            c = ws.cell(r, k, v)
            c.font, c.border = base, BORDER
        ws.cell(r, 3).number_format = _i18n.xl_datetime()
        if not info.get("current"):
            ws.cell(r, 5).font = Font(name=FONT, size=9, bold=True, color="9C0006")
    r += 2
    if not curs:
        ws.cell(r, 1, _L("Відкритих платежів немає.")).font = bold
    for cur in curs:
        ws.cell(r, 1, _L("Валюта {cur} ({p1})", cur=cur, p1=terms.cur_symbol(cur))).font = Font(name=FONT, size=11, bold=True)
        r += 1
        heads = [_L("Матеріал")] + [t for _k, t in BUCKETS] + [_L("Разом {SUP}", SUP=terms.sup_suffix()), MK, TOT, _L("Платежів")]
        _hdr(ws, r, heads)
        rows_ = []
        for mat, _t in _materials():
            b = by_b.get((mat, cur))
            if b:
                rows_.append((mat, b))
        tot = {kk: [sum(b[kk][0] for _m, b in rows_), sum(b[kk][1] for _m, b in rows_),
                    sum(b[kk][2] for _m, b in rows_)] for kk, _t in BUCKETS}
        rows_.append(("total", tot))
        for mat, b in rows_:
            r += 1
            s_ = sum(b[kk][0] for kk, _t in BUCKETS)
            m_ = sum(b[kk][1] for kk, _t in BUCKETS)
            n_ = sum(b[kk][2] for kk, _t in BUCKETS)
            vals = [terms.material_label(mat)] + [round(b[kk][0], 2) for kk, _t in BUCKETS] + [round(s_, 2), round(m_, 2),
                                                                           round(s_ + m_, 2), n_]
            for k, v in enumerate(vals, 1):
                c = ws.cell(r, k, v)
                c.font = bold if mat == "total" else base
                c.border = BORDER
                if 2 <= k <= len(vals) - 1:
                    c.number_format = _fmt(cur)
            if b["overdue"][0]:
                ws.cell(r, 2).font = Font(name=FONT, size=9, bold=True, color="9C0006")
        r += 1
        ws.cell(r, 1, _L("Протерміновано з націнкою:")).font = base
        ov = tot["overdue"][0] + tot["overdue"][1]
        c = ws.cell(r, 2, round(ov, 2))
        c.number_format, c.font = _fmt(cur), Font(name=FONT, size=9, bold=True, color="9C0006" if ov else "000000")
        r += 2
        # За видами оплат
        _hdr(ws, r, [_L("Вид оплати"), _L("Матеріал"), _L("Сума {SUP}", SUP=terms.sup_suffix()), MK, TOT, _L("Платежів")])
        for (mat, c_, typ), v in sorted(by_t.items(), key=lambda kv: (kv[0][2], kv[0][0])):
            if c_ != cur:
                continue
            r += 1
            vals = [terms.part_label(typ) if typ in terms.PART_IDS else typ, terms.material_label(mat), round(v[0], 2), round(v[1], 2), round(v[0] + v[1], 2), v[2]]
            for k, x in enumerate(vals, 1):
                c = ws.cell(r, k, x)
                c.font, c.border = base, BORDER
                if 3 <= k <= 5:
                    c.number_format = _fmt(cur)
        r += 3
    for k, w in enumerate([26, 40, 17, 14, 30, 14, 16, 18, 16, 18, 10], 1):
        ws.column_dimensions[get_column_letter(k)].width = w
    ws.freeze_panes = "A4"

    # Графік по тижнях: окремо для кожної валюти, стовпці — фольга і лаки
    wg = wb.create_sheet(terms.sheet("weekly_chart"))
    wg.cell(1, 1, _L("Оплати по тижнях від {today:%d.%m.%Y} {SUP} + націнка; «Протерміновано» — дата вже "
            "минула", today=today, SUP=terms.sup_suffix()))\
        .font = Font(name=FONT, size=11, bold=True)
    gr = 3
    for cur in curs:
        _hdr(wg, gr, [_L("Період"), terms.material_label("foil"), terms.material_label("lak"), _L("Разом {SUP}", SUP=terms.sup_suffix()), MK, TOT])
        wg.cell(gr - 1, 1, _L("Валюта {cur}", cur=cur)).font = bold
        periods = [(_L("Протерміновано"), None, today - dt.timedelta(days=1))]
        for w in range(weeks):
            st = today + dt.timedelta(days=7 * w)
            periods.append((f"{st.strftime(_i18n.strf_date(with_year=False))}–{(st + dt.timedelta(days=6)).strftime(_i18n.strf_date(with_year=False))}", st, st + dt.timedelta(days=6)))
        for i, (lab, st, en) in enumerate(periods, 1):
            sel = [p for p in pays if p["currency"] == cur and p["plan"] is not None
                   and (p["plan"] <= en if st is None else st <= p["plan"] <= en)]
            f_ = sum(p["sum"] for p in sel if p["material"] == "foil")
            l_ = sum(p["sum"] for p in sel if p["material"] == "lak")
            m_ = sum(p["markup"] for p in sel)
            vals = [lab, round(f_, 2), round(l_, 2), round(f_ + l_, 2), round(m_, 2), round(f_ + l_ + m_, 2)]
            for k, v in enumerate(vals, 1):
                c = wg.cell(gr + i, k, v)
                c.font, c.border = base, BORDER
                if k > 1:
                    c.number_format = '#,##0;-#,##0;""'
        last = gr + len(periods)
        ch = BarChart()
        ch.type, ch.grouping, ch.overlap, ch.style = "col", "stacked", 100, 8
        ch.title = _L("Оплати по тижнях, {p1} ({cur})", p1=terms.cur_symbol(cur), cur=cur)
        ch.y_axis.title = terms.cur_symbol(cur)
        ch.y_axis.numFmt = "#,##0"
        ch.y_axis.majorGridlines = ChartLines()
        ch.x_axis.tickLblPos = "low"
        for ax in (ch.x_axis, ch.y_axis):
            ax.delete = False
        ch.add_data(Reference(wg, min_col=2, max_col=3, min_row=gr, max_row=last), titles_from_data=True)
        ch.add_data(Reference(wg, min_col=5, max_col=5, min_row=gr, max_row=last), titles_from_data=True)
        ch.set_categories(Reference(wg, min_col=1, min_row=gr + 1, max_row=last))
        ch.height, ch.width = 8, 24
        ch.legend.position = "b"
        wg.add_chart(ch, f"H{gr}")
        gr = max(last + 3, gr + 19)
    for k, w in enumerate([18, 14, 14, 18, 16, 18], 1):
        wg.column_dimensions[get_column_letter(k)].width = w

    # Платежі: об'єднаний список
    wp = wb.create_sheet(terms.sheet("payments"))
    head = [_L("Матеріал"), _L("Вид оплати"), _L("Частка, %"), _L("Умови партії, %"), _L("Планова дата"), _L("Днів до оплати"),
            _L("Внутренний код ТМЦ"), _L("Наименование"), _L("Кількість, @@UNIT@@"), _L("Сума {SUP}", SUP=terms.sup_suffix()), MK, TOT, _L("Валюта"),
            _L("Постачальник"), _L("Стан партії"), _L("Дата заявки")]
    _hdr(wp, 1, head)
    red = Font(name=FONT, size=9, color="9C0006")
    order = sorted(pays, key=lambda p: (p["plan"] is None, p["plan"] or dt.date.max, p["material"], str(p["code"])))
    for i, p in enumerate(order, 2):
        days = (p["plan"] - today).days if p["plan"] else None
        vals = [terms.material_label(p["material"]), p["type"], p.get("share"), p.get("shares"), p["plan"], days,
                p["code"], p["name"], p["qty"], round(p["sum"], 2), round(p["markup"], 2),
                round(p["sum"] + p["markup"], 2), p["currency"], p.get("supplier"),
                terms.state_label(p.get("state")) if p.get("state") else p.get("state"), p.get("date_req")]
        for k, v in enumerate(vals, 1):
            c = wp.cell(i, k, v)
            c.font = red if days is not None and days < 0 else base
        for k in (5, 16):
            wp.cell(i, k).number_format = _i18n.xl_date()
        for k in (10, 11, 12):
            wp.cell(i, k).number_format = _fmt(p["currency"])
        wp.cell(i, 9).number_format = "#,##0.000"
        if p.get("share") is not None:
            wp.cell(i, 2).comment = Comment(_L("Фактично: {p1:g} % від вартості", p1=p['share'])
                                            + (_L(" (умови партії {p1} %)", p1=p['shares']) if p.get("shares") else ""),
                                            "FoilCast", width=240, height=60)
    for k, w in enumerate([10, 18, 9, 14, 12, 10, 12, 44, 12, 18, 16, 18, 8, 24, 20, 12], 1):
        wp.column_dimensions[get_column_letter(k)].width = w
    wp.freeze_panes = "A2"
    if order:
        wp.auto_filter.ref = f"A1:P{len(order) + 1}"

    stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    path = os.path.join(out_dir, f"{terms.label(PREFIX_KEY)}_{stamp}.xlsx")
    n_ = 2
    while os.path.exists(path):
        path = os.path.join(out_dir, f"{terms.label(PREFIX_KEY)}_{stamp}_{n_}.xlsx")
        n_ += 1
    _i18n.apply_names_workbook(wb)
    wb.save(path)
    return {"path": path, "payments": len(pays), "currencies": curs, "warnings": warnings,
            "materials": {srcs[p]["title"]: {"path": srcs[p]["path"], "n": srcs[p].get("n", 0),
                                              "status": srcs[p].get("status")} for p in srcs}}
