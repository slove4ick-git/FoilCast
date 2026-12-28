"""Лист «План оплат» (SSOT правил — settings.zayavky.payment_types / payment_plan).

Оплати_список — усі відкриті (неоплачені) платежі партій: вид, планова дата, код, назва, кількість, сума.
План оплат — керування у клітинках (режим, днів наперед, вид оплат — випадні списки) і вибірка формулами
INDEX/MATCH (працює в усіх версіях Excel, без FILTER). «Сьогодні» — TODAY(), тобто дата відкриття файла.
"""
import datetime as dt
import itertools

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from foilcast import i18n as _i18n
from foilcast.i18n import _L

FONT = "Arial"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.axis import ChartLines

from . import notes, terms
from . import terms as _terms
from .terms import C_ERROR, C_ERROR_FONT

DATA_COLS = ("type", "plan", "code", "name", "qty", "sum", "state", "date_req", "row", "include", "order", "forecast",
             "source", "supplier", "currency", "markup", "share", "shares", "group")
# заголовки службового аркуша «Оплати_список» — з каталогу (ідентифікатор колонки -> підпис); читання — за будь-якою мовою
def data_head():
    """Заголовки аркуша «Оплати_список» — мовою звіту, обчислюються при записі (а не при імпорті модуля)."""
    return [terms.label("paycol." + c) for c in DATA_COLS]
# 1.28.0: S — група контейнера (рядки, згруповані в Excel)
# 1.23.0: «Вид оплати» — нейтральний («1-ша частина», «2-га частина», «Завершальна оплата»); фактична частка — у Q,
# умови партії — у R, і в примітці до клітинки «Вид оплати»
# 1.20.0: сума платежу — у валюті партії (колонка O «Валюта»); кожна валюта — окремі підсумки й графік
# Джерело рядка платежу — ідентифікатор (request | forecast); у клітинках «Оплати_список» і в формулах Excel — його підпис
SRC_REAL, SRC_FC = terms.SRC_REQUEST, terms.SRC_FORECAST


def _no_sup():
    """Підпис «постачальника не вказано» — мовою звіту (обчислюється при виклику)."""
    return _L("(не вказано)")


def src_label(src):
    return terms.row_source_label(src)

# Клітинки керування на листі «План оплат»
R_MODE, R_DAYS, R_TYPE, R_FC, R_CHART, R_TODAY, R_TOTAL, R_OVERDUE, R_COUNT, R_OVERPAID, R_SUP = range(2, 13)


def type_options(types):
    """«Усі» + усі комбінації видів (1, 2, … видів), назви з'єднані « + »."""
    titles = [t["title"] for t in types]
    out = [_L("Усі")]
    for n in range(1, len(titles)):
        for combo in itertools.combinations(titles, n):
            out.append(" + ".join(combo))
    return out


def collect(items, extra=None, order=()):
    """Плоский список відкритих платежів (лише додатні суми): за пріоритетом виду (order — назви видів), потім за датою."""
    rows = []
    for it in items:
        for b in it.get("batches") or []:
            for p in b.get("payments") or []:
                rows.append({"type": p["type"], "type_id": p.get("type_id"), "plan": p["plan"], "code": it.get("code"), "name": it.get("name"),
                             "qty": b.get("qty"), "sum": p["sum"], "state": b.get("state"),
                             "date_req": b["v"].get("date_req"), "row": b["row"],
                             "forecast": _L("так") if p.get("forecast") else None, "source": SRC_REAL,
                             "currency": p.get("currency") or b.get("currency") or terms.default_currency(),
                             "markup": p.get("markup"), "share": p.get("share"), "shares": p.get("shares"),
                             "share_src": p.get("share_src"), "group": p.get("group"),
                             "supplier": b.get("supplier") or _no_sup()})
    rows += list(extra or [])
    rank = {t: i for i, t in enumerate(order)}
    # 1.32.0: за датою, у кожній даті — за контейнером, далі за видом оплати
    rows.sort(key=lambda r: (r["plan"] is None, r["plan"] or dt.date.max, _grp_key(r.get("group")),
                             rank.get(r["type"], len(rank)), str(r["code"]), r["row"] or 0))
    for r in rows:
        r["pay_to"] = pay_to(r)
    return rows


def _grp_key(g):
    import re
    if not g:
        return (2, 0, "")
    m = re.search(r"№(\d+)", g)
    return (0, int(m.group(1)), g) if m else (1, 0, g)


def pay_to(p):
    """«Кому платити»: постачальник (реквізити не ведуться — рішення користувача 1.33.0)."""
    sup = p.get("supplier") or _no_sup()
    return sup


def overpaid(items):
    tot = n = 0
    for it in items:
        for b in it.get("batches") or []:
            if b.get("overpaid"):
                tot += b["overpaid"]
                n += 1
    return round(tot, 2), n


def overpaid_by_cur(items):
    out = {}
    for it in items:
        for b in it.get("batches") or []:
            if b.get("overpaid"):
                c = b.get("currency") or terms.default_currency()
                out[c] = round(out.get(c, 0) + b["overpaid"], 2)
    return out


def currencies(pays):
    got = {p.get("currency") or terms.default_currency() for p in pays}
    return [c for c in terms.currencies() if c in got] or [terms.default_currency()]


def sym(cur):
    return terms.cur_symbol(cur)


def mfmt0(cur, single):
    return "#,##0.00" if single else money_fmt(cur)


def money_fmt(cur, dec=2):
    return ("#,##0." + "0" * dec if dec else "#,##0") + f'" {sym(cur)}"'


def write(wb, items, settings, fc_payments=None, meta=None):
    zs = settings["zayavky"]
    pp = zs.get("payment_plan", {})
    modes = pp["modes"]
    ALL_, YES_, NO_ = _L("Усі"), _L("Так"), _L("Ні")       # токени фільтрів: ті самі в клітинках, списках і ФОРМУЛАХ
    pays = collect(items, fc_payments, pp.get("list_order", ()))
    curs = currencies(pays)
    single = curs == ["USD"]          # як до 1.20.0: одна колонка, заголовки «…, $»
    base = Font(name=FONT, size=9)
    bold = Font(name=FONT, size=9, bold=True)
    hdr_fill = PatternFill("solid", start_color="F2F2F2")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    plan = wb.create_sheet(pp.get("sheet", "План оплат"))
    data = wb.create_sheet(pp.get("data_sheet", "Оплати_список"))
    P = f"'{plan.title}'"
    D = f"'{data.title}'"
    n = len(pays)
    last = max(n + 1, 2)
    rng = lambda c: f"{D}!${c}$2:${c}${last}"
    cell = lambda r: f"$B${r}"
    curc = lambda cur: f'{rng("O")},"{cur}"'     # критерій валюти для SUMIFS / COUNTIFS

    # --- Оплати_список ---
    # 1.22.0: «Сума» — платіж виробнику (посередник - виробник); P — націнка посередника (компанія - посередник)
    data.append([(_L("Сума {SUP_SUFFIX}", SUP_SUFFIX=terms.sup_suffix()) + (", $" if single else "") if c_ == "sum" else h)
                 for c_, h in zip(DATA_COLS, data_head())])
    for k in range(1, len(DATA_COLS) + 1):
        c = data.cell(1, k)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, BORDER
    for i, p in enumerate(pays, start=2):
        data.append([p["type"], p["plan"], p["code"], p["name"], p["qty"], p["sum"], terms.state_label(p["state"], settings), p["date_req"],
                     p["row"], None, None, p["forecast"], src_label(p.get("source", SRC_REAL)), p.get("supplier") or _no_sup(),
                     p.get("currency") or terms.default_currency(), p.get("markup"), p.get("share"), p.get("shares"), p.get("group")])
        if p.get("share") is not None:
            from openpyxl.comments import Comment
            data.cell(i, 1).comment = Comment(
                _L("Фактично: {p1:g} % від вартості", p1=p['share'])
                + (_L(" (умови партії {p1} %", p1=p['shares']) + (f", {p['share_src']}" if p.get("share_src") else "") + ")"
                   if p.get("shares") else ""), "FoilCast", width=260, height=70)
        data.cell(i, 10, (
            f'=IF(AND(OR({P}!{cell(R_TYPE)}="{ALL_}",ISNUMBER(SEARCH(A{i},{P}!{cell(R_TYPE)}))),ISNUMBER(B{i}),'
            f'OR(M{i}="{src_label(SRC_REAL)}",{P}!{cell(R_FC)}="{YES_}"),OR({P}!{cell(R_SUP)}="{ALL_}",N{i}={P}!{cell(R_SUP)}),'
            f'OR(AND({P}!{cell(R_MODE)}<>"{modes[1]}",B{i}<{P}!{cell(R_TODAY)}),'
            f'AND({P}!{cell(R_MODE)}<>"{modes[0]}",B{i}>={P}!{cell(R_TODAY)},'
            f'B{i}<={P}!{cell(R_TODAY)}+{P}!{cell(R_DAYS)}))),1,0)'))
        data.cell(i, 11, f"=IF(J{i}=1,COUNTIF($J$2:J{i},1),\"\")")
        data.cell(i, 21, p.get("pay_to") or pay_to(p)).font = base
        for k in range(1, 20):
            data.cell(i, k).font = base
        data.cell(i, 16).number_format = "#,##0.00" if single else money_fmt(p.get("currency") or terms.default_currency())
        data.cell(i, 2).number_format = _i18n.xl_date()
        data.cell(i, 8).number_format = _i18n.xl_date()
        data.cell(i, 5).number_format = "#,##0.000"
        data.cell(i, 6).number_format = "#,##0.00" if single else money_fmt(p.get("currency") or terms.default_currency())
    sups = sorted({p.get("supplier") or _no_sup() for p in pays}, key=lambda x: (x == _no_sup(), x.casefold()))
    data.cell(1, 20, _L("Усі"))
    for i_, nm in enumerate(sups, start=2):
        data.cell(i_, 20, nm)
    sup_list = f"{D}!$T$1:$T${len(sups) + 1}"
    data.cell(1, 21, _terms.PAY_TO).font = bold
    for k, w in enumerate([16, 12, 11, 50, 12, 14, 18, 12, 10, 9, 9, 9, 18, 22, 8, 14, 9, 14, 22, 22], 1):
        data.column_dimensions[get_column_letter(k)].width = w
    if not bool((settings.get("markup") or {}).get("enabled")):
        data.column_dimensions["P"].hidden = True          # 6.0: колонка націнки без посередника не потрібна
    data.freeze_panes = "A2"
    if n:
        data.auto_filter.ref = f"A1:S{n + 1}"

    # --- План оплат: керування ---
    ov_sum, ov_n = overpaid(items)
    ov_cur = overpaid_by_cur(items)
    ctl = [(R_MODE, _L("Режим"), pp.get("default_mode", modes[2]), "mode"),
           (R_DAYS, _L("Днів наперед"), int(pp.get("plan_days", 14)), "days"),     # 1.32.0: прострочено + 14 днів
           (R_TYPE, _L("Вид оплат"), _L("Усі"), "type"),
           (R_FC, _L("Прогнозні закупівлі в плані"), pp.get("include_forecast_default", "Ні"), "forecast"),
           (R_CHART, _L("Горизонт графіка, днів"), int(pp.get("chart_days", 30)), "chart_days"),
           (R_TODAY, _L("Сьогодні"), "=TODAY()", "today"),
           (R_TOTAL, _L("Разом до оплати {SUP_SUFFIX}", SUP_SUFFIX=terms.sup_suffix()) + (", $" if single else _L(" (кожна валюта окремо)")),
            lambda cur: f'=SUMIFS({rng("F")},{rng("J")},1,{curc(cur)})', "total"),
           (R_OVERDUE, _L("  з них протерміновано"),
            lambda cur: f'=SUMIFS({rng("F")},{rng("J")},1,{rng("B")},"<"&$B${R_TODAY},{curc(cur)})', "overdue"),
           (R_COUNT, _L("Платежів у плані"), f"=COUNTIF({rng('J')},1)", "count"),
           (R_OVERPAID, zs.get("overpaid_title", "Переплата / до повернення") + (", $" if single else ""),
            lambda cur: ov_cur.get(cur, 0) if not single else ov_sum, "overpaid"),
           (R_SUP, _L("Постачальник"), _L("Усі"), "supplier")]
    plan.cell(1, 1, _L("ПЛАН ОПЛАТ (неоплачені частини партій; змініть жовті клітинки — план перерахується")
              + ("" if single else _L("; суми — окремо за кожною валютою, без перерахунку")) + ")").font = \
        Font(name=FONT, size=11, bold=True)
    for r, lab, v, key in ctl:
        a = plan.cell(r, 1, lab)
        a.font = bold
        notes.put(a, notes.PLAN.get(key))
        if callable(v):
            for j, cur in enumerate(curs):
                c = plan.cell(r, 2 + j, v(cur))
                c.font, c.border = base, BORDER
                c.number_format = "#,##0.00" if single else money_fmt(cur)
        else:
            c = plan.cell(r, 2, v)
            c.font = base
            c.border = BORDER
    plan.cell(R_OVERPAID, 2 + len(curs), _L("партій: {ov_n}", ov_n=ov_n) if ov_n else "").font = base
    ctrl_fill = PatternFill("solid", start_color="FFF2CC")
    for r in (R_MODE, R_DAYS, R_TYPE, R_FC, R_CHART, R_SUP):
        plan.cell(r, 2).fill = ctrl_fill
    plan.cell(R_TODAY, 2).number_format = _i18n.xl_date()
    dvs = [
        (DataValidation(type="list", formula1='"' + ",".join(modes) + '"', allow_blank=False), R_MODE),
        (DataValidation(type="whole", operator="between", formula1="0", formula2="3650", showErrorMessage=True,
                        errorTitle=_L("Днів наперед"), error=_L("Ціле число 0…3650")), R_DAYS),
        (DataValidation(type="list", formula1='"' + ",".join(type_options(zs["payment_types"])) + '"',
                        allow_blank=False), R_TYPE),
        (DataValidation(type="list", formula1=f'"{YES_},{NO_}"', allow_blank=False), R_FC),
        (DataValidation(type="whole", operator="between", formula1="1",
                        formula2=str(7 * int(pp.get("chart_weeks", 13))), showErrorMessage=True,
                        errorTitle=_L("Горизонт графіка"), error=_L("Ціле число днів 1…") + str(7 * int(pp.get(
                            "chart_weeks", 13)))), R_CHART),
    ]
    dvs.append((DataValidation(type="list", formula1=sup_list, allow_blank=False), R_SUP))
    for dv, r in dvs:
        dv.add(f"B{r}")
        plan.add_data_validation(dv)
    nc = len(curs)
    stitle = lambda cur: _L("Сума {SUP_SUFFIX}, $", SUP_SUFFIX=terms.sup_suffix()) if single else _L("Сума {SUP_SUFFIX}, {p1}", SUP_SUFFIX=terms.sup_suffix(), p1=sym(cur))
    mtitle = lambda cur: _L("@@INT_MARKUP@@, ") + ("$" if single else sym(cur))
    mfmt = lambda cur: "#,##0.00" if single else money_fmt(cur)

    # 1.22.0: націнка посередника за тими самими умовами вибірки (компанія - посередник) і разом посереднику
    mk_on = bool((settings.get("markup") or {}).get("enabled"))      # 6.0: посередник вимкнено — рядків і колонок націнки немає
    rm = R_SUP + 2
    if mk_on:
        plan.cell(rm, 1, _L("Націнка до оплати (@@INT_PAIR@@)") + (", $" if single else "")).font = bold
        plan.cell(rm + 1, 1, _L("@@INT_PAY_TOTAL@@ (сума + націнка)") + (", $" if single else "")).font = bold
        notes.put(plan.cell(rm, 1), _L("Націнка посередника @@INT@@ на платежі у плані (ті самі фільтри). % — типовий з "
                "«Налаштування» (5 %) або за папкою / кодом — шаблон виключень, лист «Націнка "
                "посередника»."))
        for j, cur in enumerate(curs):
            c = plan.cell(rm, 2 + j, f'=SUMIFS({rng("P")},{rng("J")},1,{curc(cur)})')
            c.number_format, c.font, c.border = mfmt0(cur, single), base, BORDER
            c = plan.cell(rm + 1, 2 + j, f"={get_column_letter(2 + j)}{R_TOTAL}+{get_column_letter(2 + j)}{rm}")
            c.number_format, c.font, c.border = mfmt0(cur, single), bold, BORDER
    # Підсумки за видами (кожна валюта — окрема колонка)
    r0 = rm + 3 if mk_on else rm + 1
    for k, t in enumerate([_L("За видами оплат")] + [stitle(c) for c in curs] + [_L("Платежів")]
                          + ([mtitle(c) for c in curs] if mk_on else []), 1):
        plan.cell(r0, k, t).font = bold
    notes.put(plan.cell(r0, 1), notes.PLAN["by_type"])
    types = [pt["title"] for pt in zs["payment_types"]]
    for j, t in enumerate(types, start=1):
        r = r0 + j
        plan.cell(r, 1, t).font = base
        for q, cur in enumerate(curs):
            c = plan.cell(r, 2 + q, f'=SUMIFS({rng("F")},{rng("J")},1,{rng("A")},A{r},{curc(cur)})')
            c.number_format, c.font = mfmt(cur), base
        c = plan.cell(r, 2 + nc, f'=COUNTIFS({rng("J")},1,{rng("A")},A{r})')
        c.font = base
        for q, cur in enumerate(curs if mk_on else []):
            c = plan.cell(r, 3 + nc + q, f'=SUMIFS({rng("P")},{rng("J")},1,{rng("A")},A{r},{curc(cur)})')
            c.number_format, c.font = mfmt(cur), base
    rn = r0 + len(types) + 1
    plan.cell(rn, 1, _L("Без планової дати (не в плані)")).font = base
    notes.put(plan.cell(rn, 1), notes.PLAN["no_date"])
    for q, cur in enumerate(curs):
        c = plan.cell(rn, 2 + q, f'=SUMPRODUCT(({rng("A")}<>"")*({rng("B")}="")*({rng("O")}="{cur}"),{rng("F")})')
        c.number_format = mfmt(cur)
    plan.cell(rn, 2 + nc, f'=SUMPRODUCT(({rng("A")}<>"")*({rng("B")}=""))')

    # C1: оплати за постачальниками (ті самі умови вибірки, що й список нижче)
    rs = rn + 2
    for k, t in enumerate([_L("За постачальниками")] + [stitle(c) for c in curs] + [_L("Платежів")]
                          + [(_L("з них протерміновано, $") if single else _L("протерміновано, {p1}", p1=sym(c))) for c in curs], 1):
        plan.cell(rs, k, t).font = bold
    notes.put(plan.cell(rs, 1), notes.PLAN["by_supplier"])
    for j, nm in enumerate(sups, start=1):
        r = rs + j
        plan.cell(r, 1, nm).font = base
        for q, cur in enumerate(curs):
            c = plan.cell(r, 2 + q, f'=SUMIFS({rng("F")},{rng("J")},1,{rng("N")},A{r},{curc(cur)})')
            c.number_format, c.font = mfmt(cur), base
            c = plan.cell(r, 3 + nc + q, f'=SUMIFS({rng("F")},{rng("J")},1,{rng("N")},A{r},{rng("B")},"<"&$B${R_TODAY},'
                                         f'{curc(cur)})')
            c.number_format, c.font = mfmt(cur), base
        plan.cell(r, 2 + nc, f'=COUNTIFS({rng("J")},1,{rng("N")},A{r})').font = base
    rn = rs + len(sups)
    # 1.29.0: оплати за контейнерами (№ контейнера) — ті самі умови вибірки
    import re as _re
    grps = sorted({p.get("group") for p in pays if p.get("group")},
                  key=lambda x: (0, int(_re.search(r"№(\d+)", x).group(1)), x) if _re.search(r"№(\d+)", x) else (1, 0, x))
    if grps:
        rg = rn + 2
        for k, t in enumerate([_L("За контейнерами")] + [stitle(c) for c in curs] + [_L("Платежів")], 1):
            plan.cell(rg, k, t).font = bold
        notes.put(plan.cell(rg, 1), _L("Заявки одного «№ контейнера»: сума платежів контейнера (з доставкою контейнера, "
            "поділеною між заявками за вагою) за тими самими умовами, що й список."))
        for j, nm in enumerate(grps, start=1):
            r = rg + j
            plan.cell(r, 1, nm).font = base
            for q, cur in enumerate(curs):
                c = plan.cell(r, 2 + q, f'=SUMIFS({rng("F")},{rng("J")},1,{rng("S")},A{r},{curc(cur)})')
                c.number_format, c.font = mfmt(cur), base
            plan.cell(r, 2 + nc, f'=COUNTIFS({rng("J")},1,{rng("S")},A{r})').font = base
        rn = rg + len(grps)

    # --- Графік по тижнях: окрема таблиця + стовпчикова діаграма з накопиченням для кожної валюти ---
    weeks = int(pp.get("chart_weeks", 13))
    T, H, M = f"$B${R_TODAY}", f"$B${R_CHART}", f"$B${R_MODE}"
    gr0 = rn + 2
    gr = gr0
    for cur in curs:
        g = plan.cell(gr, 1, _L("Графік оплат, $") if single else _L("Графік оплат, {p1} ({cur})", p1=sym(cur), cur=cur))
        g.font = bold
        notes.put(g, notes.PLAN["chart"])
        plan.cell(gr, 2, _L("Протерміновано"))
        for w in range(1, weeks + 1):
            st = f"({T}+7*{w - 1})"
            en = f"MIN({T}+7*{w}-1,{T}+{H})"
            plan.cell(gr, 2 + w, f'=IF({st}>{T}+{H},"",RIGHT("0"&DAY({st}),2)&"."&RIGHT("0"&MONTH({st}),2)&"–"&'
                                 f'RIGHT("0"&DAY({en}),2)&"."&RIGHT("0"&MONTH({en}),2))')
        for k in range(1, weeks + 3):
            c = plan.cell(gr, k)
            c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, BORDER

        def src_sum(crit, cur=cur):
            supc = f'{rng("N")},IF($B${R_SUP}="{ALL_}","*",$B${R_SUP})'
            real = f'SUMIFS({rng("F")},{rng("A")},$A{{r}},{crit},{rng("M")},"{src_label(SRC_REAL)}",{supc},{curc(cur)})'
            fcs = f'SUMIFS({rng("F")},{rng("A")},$A{{r}},{crit},{rng("M")},"{src_label(SRC_FC)}",{supc},{curc(cur)})'
            return f'{real}+IF($B${R_FC}="{YES_}",{fcs},0)'

        for j, t in enumerate(types, start=1):
            r = gr + j
            plan.cell(r, 1, t).font = base
            sel = f'OR($B${R_TYPE}="{ALL_}",ISNUMBER(SEARCH($A{r},$B${R_TYPE})))'
            crit = f'{rng("B")},"<"&{T}'
            plan.cell(r, 2, f'=IF(OR(NOT({sel}),{M}="{modes[1]}"),0,' + src_sum(crit).format(r=r) + ")")
            for w in range(1, weeks + 1):
                st = f"({T}+7*{w - 1})"
                en = f"MIN({T}+7*{w}-1,{T}+{H})"
                crit = f'{rng("B")},">="&{st},{rng("B")},"<="&{en}'
                plan.cell(r, 2 + w, f'=IF(OR(NOT({sel}),{M}="{modes[0]}",{st}>{T}+{H}),0,'
                                    + src_sum(crit).format(r=r) + ")")
        rt = gr + len(types) + 1
        plan.cell(rt, 1, _L("Разом")).font = bold
        for k in range(2, weeks + 3):
            L = get_column_letter(k)
            plan.cell(rt, k, f"=SUM({L}{gr + 1}:{L}{rt - 1})").font = bold
        for r in range(gr + 1, rt + 1):
            for k in range(2, weeks + 3):
                c = plan.cell(r, k)
                c.number_format = '#,##0;-#,##0;""'
                c.border = BORDER
                if r < rt:
                    c.font = base
        chart = BarChart()
        chart.style = 8
        chart.type = "col"
        chart.grouping = "stacked"
        chart.overlap = 100
        chart.title = _L("Графік оплат по тижнях, $") if single else _L("Графік оплат по тижнях, {p1} ({cur})", p1=sym(cur), cur=cur)
        chart.x_axis.title = _L("Тиждень (дати)")
        chart.x_axis.tickLblPos = "low"
        chart.x_axis.majorTickMark = "out"
        chart.x_axis.majorGridlines = ChartLines()
        chart.y_axis.title = "$" if single else sym(cur)
        chart.y_axis.numFmt = "#,##0"
        chart.y_axis.tickLblPos = "nextTo"
        chart.y_axis.majorGridlines = ChartLines()
        chart.add_data(Reference(plan, min_col=1, max_col=weeks + 2, min_row=gr + 1, max_row=rt - 1),
                       from_rows=True, titles_from_data=True)
        chart.set_categories(Reference(plan, min_col=2, max_col=weeks + 2, min_row=gr, max_row=gr))
        chart.height, chart.width = 8.5, max(26, 2.5 * (weeks + 1) + 3)  # ~2,5 см на підпис «дд.мм–дд.мм»
        for ax in (chart.x_axis, chart.y_axis):
            ax.delete = False  # openpyxl 3.1+ за замовчуванням ховає осі
        for t in (chart.title, chart.x_axis.title, chart.y_axis.title):
            t.overlay = False  # без overlay=0 Excel кладе підписи поверх області побудови
        chart.legend.position = "b"
        chart.legend.overlay = False
        plan.add_chart(chart, f"A{rt + 2}")
        gr = rt + 2 + 18

    # --- Вибірка ---
    head = ["№", _L("Вид оплати"), _L("Планова дата"), _L("Днів до оплати"), _L("Внутренний код ТМЦ"), _L("Кількість, @@UNIT@@"),
            _L("Сума {SUP_SUFFIX}", SUP_SUFFIX=terms.sup_suffix()) + (", $" if single else ""), _L("Стан партії"), _L("Прогноз"), _L("Джерело"), _L("Наименование"),
            _L("Постачальник"), _L("Валюта"), _L("@@INT_MARKUP@@"), _L("Частка, %"), _L("Група контейнера"), _terms.PAY_TO]
    src_col = {2: "A", 3: "B", 5: "C", 6: "E", 7: "F", 8: "G", 9: "L", 10: "M", 11: "D", 12: "N", 13: "O", 14: "P",
               15: "Q", 16: "S", 17: "U"}
    if not mk_on:                                  # 6.0: без посередника колонка націнки у списку порожня (колонки листа спільні з графіком)
        head[13] = ""
        src_col.pop(14, None)
    hr = gr
    for k, t in enumerate(head, 1):
        c = plan.cell(hr, k, t)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, BORDER
    notes.put(plan.cell(hr, 1), notes.PLAN["list"])
    fr = hr + 1
    for i in range(max(n, 1)):
        r = fr + i
        plan.cell(r, 1, f'=IF({i + 1}<=$B${R_COUNT},{i + 1},"")')
        for k, sc in src_col.items():
            tail = '&""' if k in (9, 10, 12, 13, 16, 17) else ""
            plan.cell(r, k, f'=IF($A{r}="","",INDEX({D}!${sc}$2:${sc}${last},MATCH($A{r},{D}!$K$2:$K${last},0))'
                            f'{tail})')
        plan.cell(r, 4, f'=IF($A{r}="","",C{r}-{T})')
        for k in range(1, 18):
            plan.cell(r, k).font = base
        plan.cell(r, 14).number_format = "#,##0.00"
        plan.cell(r, 3).number_format = _i18n.xl_date()
        plan.cell(r, 6).number_format = "#,##0.000"
        plan.cell(r, 7).number_format = "#,##0.00"
        plan.cell(r, 4).number_format = '0;[Red]-0'
    lr = fr + max(n, 1) - 1
    # 1.32.0: групування за датою, у даті — за контейнером: жирна лінія над новою датою, тонка — над новим контейнером
    if lr > fr:
      plan.conditional_formatting.add(
        f"A{fr + 1}:Q{lr}", FormulaRule(formula=[f'AND($A{fr + 1}<>"",$C{fr + 1}<>$C{fr})'],
                                        border=Border(top=Side(style="medium", color="000000"))))
      plan.conditional_formatting.add(
        f"P{fr + 1}:P{lr}", FormulaRule(formula=[f'AND($A{fr + 1}<>"",$C{fr + 1}=$C{fr},$P{fr + 1}<>$P{fr})'],
                                        border=Border(top=Side(style="thin", color="7F7F7F"))))
    plan.conditional_formatting.add(
        f"A{fr}:Q{lr}",
        FormulaRule(formula=[f'AND($C{fr}<>"",$C{fr}<{T})'],
                    fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"),
                    font=Font(color="9C0006")))
    # Таблиця: рамки лише для заповнених рядків, смуги (нижчий пріоритет за червоний), автофільтр
    plan.conditional_formatting.add(f"A{fr}:Q{lr}", FormulaRule(formula=[f'$A{fr}<>""'], border=BORDER))
    plan.conditional_formatting.add(
        f"A{fr}:Q{lr}",
        FormulaRule(formula=[f'AND($A{fr}<>"",MOD(ROW(),2)=0)'],
                    fill=PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")))
    plan.auto_filter.ref = f"A{hr}:Q{lr}"
    for k, w in enumerate([30, 14, 12, 22, 12, 13, 14, 18, 12, 16, 44, 22, 8, 14, 9, 22, 40] + [12] * (weeks - 15), 1):
        plan.column_dimensions[get_column_letter(k)].width = w
    plan.freeze_panes = "A2"
    # B6: готовий друк — альбомна A4, 1 сторінка в ширину, заголовок списку на кожній сторінці
    from .writer import _print_setup
    _print_setup(plan, _L("План оплат"), meta or {}, fit_height=0, title_rows=f"{hr}:{hr}")
    # Динамічна область друку: до останнього рядка списку за поточними умовами (без порожніх сторінок)
    from openpyxl.workbook.defined_name import DefinedName
    lastc = get_column_letter(max(17, weeks + 2))
    plan.defined_names["_xlnm.Print_Area"] = DefinedName(
        "_xlnm.Print_Area", attr_text=f"OFFSET({P}!$A$1,0,0,{hr}+MAX(1,{P}!$B${R_COUNT}),"
                                       f"COLUMNS({P}!$A$1:${lastc}$1))")
    write_accounting(wb, pays, meta or {}, int(pp.get("plan_days", 14)), single)
    return {"payments": n, "no_date": sum(1 for p in pays if p["plan"] is None),
            "overpaid": ov_sum, "overpaid_n": ov_n, "chart_row": gr0, "list_row": hr, "currencies": curs,
            "forecast_payments": sum(1 for p in pays if p.get("source") == SRC_FC)}


def write_accounting(wb, pays, meta, days=14, single=False):
    """1.32.0: лист «Для бухгалтерії» — готовий до друку перелік: прострочено + N днів від дати звіту, за датою, у
    кожній даті — за контейнером; «Кому платити», призначення, сума; підсумки за датою й валютою. Значення (не
    формули): друкується однаково на будь-якому комп'ютері."""
    import datetime as _dt
    from .writer import _print_setup
    today = (meta.get("dates") or {}).get("system") or meta.get("today") or _dt.date.today()
    ws = wb.create_sheet(_terms.ACCOUNTING_SHEET)
    sel = [p for p in pays if p.get("plan") and p.get("source", SRC_REAL) == SRC_REAL
           and p["plan"] <= today + _dt.timedelta(days=days)]
    ws.cell(1, 1, _L("ОПЛАТИ ДЛЯ БУХГАЛТЕРІЇ: прострочено + {days} днів (до {p1:%d.%m.%Y})", days=days, p1=today + _dt.timedelta(days=days))
            ).font = Font(name=FONT, size=12, bold=True)
    mk_on = bool((meta.get("markup") or {}).get("enabled"))
    ws.cell(2, 1, (_L("Станом на {today:%d.%m.%Y}. Суми — платіж виробнику {SUP_SUFFIX}, у валюті партії; "
            "націнка @@INT@@ — окремою колонкою.", today=today, SUP_SUFFIX=terms.sup_suffix()) if mk_on else
            _L("Станом на {today:%d.%m.%Y}. Суми — у валюті партії.", today=today))).font = Font(name=FONT, size=9, italic=True, color="595959")
    head = [_L("Дата оплати"), _L("Днів"), _terms.PAY_TO, _L("Контейнер"), _L("Призначення (вид оплати · код · найменування)"), _L("Сума"),
            _L("Валюта"), _L("Націнка"), _L("Рядок у файлі заявок")]
    hr = 4
    bold = Font(name=FONT, size=9, bold=True)
    base = Font(name=FONT, size=9)
    for k, t in enumerate(head, 1):
        c = ws.cell(hr, k, t)
        c.font, c.border = bold, BORDER
        c.fill = PatternFill("solid", start_color="F2F2F2")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = hr
    totals = {}
    prev_date = None
    day_tot = {}

    def flush_day():
        nonlocal r
        if prev_date is None or not day_tot:
            return
        for cur, v in sorted(day_tot.items()):
            r += 1
            ws.cell(r, 5, _L("Разом за {prev_date:%d.%m.%Y}", prev_date=prev_date)).font = bold
            c = ws.cell(r, 6, round(v, 2))
            c.font, c.number_format = bold, money_fmt(cur)
            ws.cell(r, 7, cur).font = bold
        day_tot.clear()

    for p in sel:
        if p["plan"] != prev_date:
            flush_day()
            prev_date = p["plan"]
            r += 1                                       # порожній рядок-розділювач між датами
        r += 1
        cur = p.get("currency") or terms.default_currency()
        late = (p["plan"] - today).days
        vals = [p["plan"], late, p.get("pay_to") or pay_to(p), p.get("group") or "",
                f"{p['type']} · {p['code']} · {p.get('name') or ''}", round(p["sum"], 2), cur,
                round(p["markup"], 2) if p.get("markup") else None, p.get("row")]
        for k, v in enumerate(vals, 1):
            c = ws.cell(r, k, v)
            c.font, c.border = base, BORDER
            c.alignment = Alignment(vertical="top", wrap_text=k in (3, 5))
        ws.cell(r, 1).number_format = _i18n.xl_date()
        ws.cell(r, 6).number_format = money_fmt(cur)
        ws.cell(r, 8).number_format = money_fmt(cur)
        if late < 0:
            for k in (1, 2):
                ws.cell(r, k).fill = PatternFill("solid", start_color=C_ERROR)
                ws.cell(r, k).font = Font(name=FONT, size=9, bold=True, color=C_ERROR_FONT)
        totals[cur] = totals.get(cur, 0) + p["sum"]
        day_tot[cur] = day_tot.get(cur, 0) + p["sum"]
    flush_day()
    r += 2
    if not sel:
        ws.cell(r, 1, _L("Оплат у цьому періоді немає.")).font = base
    for cur, v in sorted(totals.items()):
        ws.cell(r, 5, _L("РАЗОМ ДО ОПЛАТИ ({cur})", cur=cur)).font = Font(name=FONT, size=10, bold=True)
        c = ws.cell(r, 6, round(v, 2))
        c.font, c.number_format = Font(name=FONT, size=10, bold=True), money_fmt(cur)
        r += 1
    for k, w in enumerate([12, 7, 40, 14, 60, 14, 8, 12, 10], 1):
        ws.column_dimensions[get_column_letter(k)].width = w
    if not mk_on:
        ws.column_dimensions["H"].hidden = True
    ws.freeze_panes = f"A{hr + 1}"
    _print_setup(ws, _terms.ACCOUNTING_SHEET, meta, fit_height=0, title_rows=f"{hr}:{hr}")
    return {"rows": len(sel), "totals": totals}
