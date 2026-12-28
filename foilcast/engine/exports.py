"""Фаза 7: звіт без Excel — самодостатній HTML (один файл) і CSV (зведення, оплати, прогноз закупівель).

Джерело — ЗАПИСАНИЙ result.xlsx (одна істина: HTML і CSV показують ті самі клітинки, що й книга). Формули «Зведення» (SUBTOTAL(9,…),
N(…)+N(…), SUM) обчислюються тут же, бо openpyxl не має кешу формул; інші формули книги (інтерактивний «План оплат», «Графік запасу»)
у HTML/CSV не переносяться — замість них таблиця оплат (лист «Оплати_список») і дані запасу. Без PySide6, без мережі."""
import csv
import datetime as dt
import html
import json
import logging
import os
import re
import warnings

from foilcast import htmlfont
from foilcast import i18n as _i18n
from foilcast.i18n import _L

from . import terms

log = logging.getLogger("foilcast")

# порядок листів у HTML; CSV — лише CSV_SHEETS
HTML_SHEETS = ("overview", "summary", "payments_list", "purchase_forecast", "prices", "changes", "problems", "accounting", "conditions")
CSV_SHEETS = ("summary", "payments_list", "purchase_forecast")
CSV_NAMES = {"summary": "summary", "payments_list": "payments", "purchase_forecast": "purchase_forecast"}
_REF = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")



def _load_wb(path, **kw):
    """openpyxl без попередження про динамічну область друку (OFFSET): її читає compat.workbook_features із XML."""
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        return openpyxl.load_workbook(path, **kw)


class Unevaluated:
    """Значення формули, яку цей модуль не обчислює (у HTML/CSV — порожньо; колонка з лише такими клітинками не виводиться)."""

    def __init__(self, formula):
        self.formula = formula

    def __repr__(self):
        return "Unevaluated(%r)" % self.formula


def _col(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


class _Eval:
    """Мінімальний обчислювач формул листа: SUBTOTAL(9, діапазон), SUM(діапазон / посилання), N(посилання), «+», числа.
    SUBTOTAL, як і в Excel, пропускає клітинки, що самі є SUBTOTAL (вкладені проміжні підсумки)."""

    def __init__(self, ws):
        self.ws = ws
        self.cache = {}

    def raw(self, r, c):
        return self.ws.cell(r, c).value

    def value(self, r, c):
        key = (r, c)
        if key in self.cache:
            return self.cache[key]
        v = self.raw(r, c)
        if isinstance(v, str) and v.startswith("="):
            self.cache[key] = Unevaluated(v)          # захист від циклів
            v = self._formula(v[1:])
        self.cache[key] = v
        return v

    def _num(self, v):
        if isinstance(v, bool) or v is None or isinstance(v, Unevaluated):
            return 0
        if isinstance(v, (int, float)):
            return v
        return None                                     # текст: N() -> 0; у сумі — пропускається

    def _range(self, a, b, skip_subtotal):
        (c1, r1), (c2, r2) = a, b
        tot = 0
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                raw = self.raw(r, c)
                if skip_subtotal and isinstance(raw, str) and raw.upper().startswith("=SUBTOTAL("):
                    continue
                v = self.value(r, c)
                if isinstance(v, Unevaluated):
                    raise ValueError("nested")
                n = self._num(v)
                tot += n or 0
        return tot

    def _ref(self, s):
        m = _REF.fullmatch(s.strip())
        if not m:
            raise ValueError(s)
        return _col(m.group(1)), int(m.group(2))

    def _formula(self, f):
        f = f.strip()
        try:
            m = re.fullmatch(r"SUBTOTAL\(\s*(9|109)\s*,\s*([$A-Z0-9]+):([$A-Z0-9]+)\s*\)", f, re.I)
            if m:
                return self._range(self._ref(m.group(2)), self._ref(m.group(3)), True)
            terms_ = [t.strip() for t in f.split("+")]
            tot = 0
            for t in terms_:
                m = re.fullmatch(r"N\(([$A-Z0-9]+)\)", t, re.I)
                if m:
                    c, r = self._ref(m.group(1))
                    v = self.value(r, c)
                    if isinstance(v, Unevaluated):
                        raise ValueError("nested")
                    tot += self._num(v) or 0
                    continue
                m = re.fullmatch(r"SUM\(([$A-Z0-9]+):([$A-Z0-9]+)\)", t, re.I)
                if m:
                    tot += self._range(self._ref(m.group(1)), self._ref(m.group(2)), False)
                    continue
                if re.fullmatch(r"-?\d+(\.\d+)?", t):
                    tot += float(t) if "." in t else int(t)
                    continue
                if _REF.fullmatch(t):
                    c, r = self._ref(t)
                    v = self.value(r, c)
                    n = self._num(v)
                    if n is None or isinstance(v, Unevaluated):
                        raise ValueError("ref")
                    tot += n
                    continue
                raise ValueError(t)
            return tot
        except (ValueError, RecursionError):
            return Unevaluated("=" + f)


class Table:
    """Таблиця листа: header — кількість рядків заголовка; rows — значення (вже обчислені); formats — number_format клітинок."""

    def __init__(self, sid, title, header, rows, formats, hidden_sheet, columns, unevaluated):
        self.sid, self.title, self.header, self.rows, self.formats = sid, title, header, rows, formats
        self.hidden_sheet, self.columns, self.unevaluated = hidden_sheet, columns, unevaluated


def _header_rows(ws):
    """Рядки заголовка: за закріпленою областю, інакше за автофільтром; інакше 0 (лист — вільна форма)."""
    fp = ws.freeze_panes
    if fp:
        m = _REF.fullmatch(str(fp))
        if m and int(m.group(2)) > 1:
            return int(m.group(2)) - 1
    if ws.auto_filter and ws.auto_filter.ref:
        m = _REF.match(ws.auto_filter.ref)
        if m:
            return int(m.group(2))
    return 0


def sheet_ids(lang):
    """{назва аркуша в книзі: id} для мови звіту книги."""
    return {terms.safe_sheet_name(terms.label_in("sheet." + s, lang)): s for s in HTML_SHEETS}


def read_tables(xlsx_path, lang=None):
    """result.xlsx -> [Table] у порядку HTML_SHEETS (листи, яких немає, пропускаються). Приховані колонки й рядки не виводяться;
    колонки, де всі клітинки даних — необчислені формули (службові прапорці «Оплати_список»), теж."""
    import openpyxl
    from openpyxl.utils import column_index_from_string
    lang = lang or _i18n.report_lang()
    wb = _load_wb(xlsx_path)
    ids = {}
    for lg in (lang, "uk", "en", "zh-CN"):
        for name, sid in sheet_ids(lg).items():
            ids.setdefault(name, sid)
    found = {ids[ws.title]: ws for ws in wb.worksheets if ws.title in ids}
    out = []
    for sid in HTML_SHEETS:
        ws = found.get(sid)
        if ws is None:
            continue
        ev = _Eval(ws)
        # приховане назовсім (не згорнуте групування) — не виводиться; згорнуті групи (рядки партій) — виводяться з позначкою
        hidden_cols = set()
        for k, d in ws.column_dimensions.items():
            if d.hidden and not d.outline_level:
                hidden_cols.add(column_index_from_string(k))
                if d.min and d.max:
                    hidden_cols.update(range(d.min, d.max + 1))
        hidden_rows = {k for k, d in ws.row_dimensions.items() if d.hidden and not d.outline_level}
        self_levels = {k: d.outline_level for k, d in ws.row_dimensions.items() if d.outline_level}
        max_r, max_c = ws.max_row, ws.max_column
        # обрізати порожні хвости
        while max_r > 0 and all(ws.cell(max_r, c).value in (None, "") for c in range(1, max_c + 1)):
            max_r -= 1
        while max_c > 0 and all(ws.cell(r, max_c).value in (None, "") for r in range(1, max_r + 1)):
            max_c -= 1
        hdr = min(_header_rows(ws), max_r)
        cols = [c for c in range(1, max_c + 1) if c not in hidden_cols]
        rows_idx = [r for r in range(1, max_r + 1) if r not in hidden_rows]
        vals = {(r, c): ev.value(r, c) for r in rows_idx for c in cols}
        # колонки лише з необчисленими формулами в даних
        keep = []
        for c in cols:
            data = [vals[(r, c)] for r in rows_idx if r > hdr and vals[(r, c)] not in (None, "")]
            if data and all(isinstance(v, Unevaluated) for v in data):
                continue
            keep.append(c)
        rows, fmts, unev = [], [], 0
        for r in rows_idx:
            row, fr = [], []
            for c in keep:
                v = vals[(r, c)]
                if isinstance(v, Unevaluated):
                    unev += 1
                    v = None
                row.append(v)
                fr.append(ws.cell(r, c).number_format)
            rows.append(row)
            fmts.append(fr)
        tb = Table(sid, ws.title, sum(1 for r in rows_idx if r <= hdr), rows, fmts, ws.sheet_state != "visible", keep, unev)
        tb.levels = [self_levels.get(r, 0) for r in rows_idx]
        # об'єднані клітинки шапки -> колонки таблиці (для назв колонок і груп у HTML)
        pos = {c: k for k, c in enumerate(keep)}
        tb.merges = []
        for mr in ws.merged_cells.ranges:
            if mr.min_row <= hdr:
                ks = [pos[c] for c in range(mr.min_col, mr.max_col + 1) if c in pos]
                if ks:
                    tb.merges.append((mr.min_row, min(ks), mr.max_row, max(ks)))
        tb.row_numbers = rows_idx
        # межа таблиці для CSV: автофільтр аркуша (праворуч від нього — легенда / роздільники, не колонки даних)
        tb.filter_last = None
        if ws.auto_filter and ws.auto_filter.ref and ":" in ws.auto_filter.ref:
            m2 = _REF.fullmatch(ws.auto_filter.ref.split(":")[1].replace("$", ""))
            if m2:
                tb.filter_last = column_index_from_string(m2.group(1))
        out.append(tb)
    return out


# ------------------------------------------------------------------------------------------------ CSV
def csv_value(v):
    """Значення для CSV: числа — з крапкою, без розділювачів розрядів; дати — ISO 8601; None — порожньо."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time(0) else v.isoformat(sep=" ", timespec="seconds")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        return repr(round(v, 10)).rstrip("0").rstrip(".") if "." in repr(round(v, 10)) else repr(v)
    return str(v)


def csv_header(t):
    """Один рядок назв колонок для CSV: усі непорожні рядки шапки (об'єднані клітинки — на всю ширину) через « / ».
    Так колонки з однаковою назвою в різних блоках («Стоимость» у «Остаток» / «Зарезервировано») розрізняються."""
    h = t.header
    n = len(t.rows[0]) if t.rows else 0
    grid = [list(t.rows[i]) for i in range(h)]
    pos = {rn: i for i, rn in enumerate(t.row_numbers[:h])}
    for (r1, k1, r2, k2) in getattr(t, "merges", []):
        i0 = pos.get(r1)
        if i0 is None:
            continue
        v = grid[i0][k1]
        for rn in range(r1, r2 + 1):
            i = pos.get(rn)
            if i is None:
                continue
            for k in range(k1, k2 + 1):
                if grid[i][k] in (None, ""):
                    grid[i][k] = v
    out = []
    for k in range(n):
        parts = []
        for i in range(h):
            v = grid[i][k]
            if v not in (None, "") and str(v) not in parts:
                parts.append(str(v))
        out.append(" / ".join(parts) or f"#{k + 1}")
    return out


def csv_columns(t):
    """Індекси колонок для CSV: у межах автофільтра (якщо є) — усі; поза ним — лише ті, де є дані."""
    n = len(t.rows[0]) if t.rows else 0
    data = t.rows[t.header:]
    keep = []
    for k in range(n):
        inside = t.filter_last is not None and t.columns[k] <= t.filter_last
        if inside or t.filter_last is None or any(row[k] not in (None, "") for row in data):
            keep.append(k)
    return keep


def write_csv(tables, out_dir, base, delimiter=";", ids=CSV_SHEETS):
    """CSV (UTF-8 з BOM — Excel відкриває кирилицю й китайський) для зведення, оплат і прогнозу закупівель. -> {id: шлях}."""
    os.makedirs(out_dir, exist_ok=True)
    res = {}
    for t in tables:
        if t.sid not in ids:
            continue
        p = os.path.join(out_dir, f"{base}_{CSV_NAMES[t.sid]}.csv")
        with open(p, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL, lineterminator="\r\n")
            # один рядок заголовка (останній рядок шапки: назви колонок); рядки над ним (назви блоків, легенда) — лише в книзі й HTML
            ks = csv_columns(t)
            if t.header:
                hd = csv_header(t)
                w.writerow([hd[k] for k in ks])
            for row in (t.rows[t.header:] if t.header else t.rows):
                w.writerow([csv_value(row[k]) for k in ks])
        res[t.sid] = p
    return res


def read_csv(path, delimiter=";"):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        return [row for row in csv.reader(fh, delimiter=delimiter)]


# ------------------------------------------------------------------------------------------------ HTML
def _decimals(fmt):
    m = re.search(r"0\.(0+)", fmt or "")
    return len(m.group(1)) if m else 0


def display(v, fmt, lang):
    """Текст клітинки мовою звіту (як у книзі: кількість знаків — з формату клітинки; дати — короткий формат мови)."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "✓" if v else ""
    if isinstance(v, (dt.datetime, dt.date)):
        return _i18n.fmt_date(v, lang)
    if isinstance(v, (int, float)):
        f = fmt or "General"
        if "%" in f:
            return _i18n.fmt_percent(v * 100, _decimals(f), lang)
        if f == "General":
            d = 0 if float(v).is_integer() else min(6, len(repr(float(v)).split(".")[1]))
        else:
            d = _decimals(f)
        s = _i18n.fmt_number(v, d, lang)
        if "," not in f:                     # як у Excel: без «#,##» у форматі — без розділювачів розрядів (коди, номери)
            s = s.replace("\u00a0", "").replace(",", "") if lang != "uk" else s.replace("\u00a0", "")
        return s
    return str(v)


def _sort_key(v):
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return None


_CSS = """
nav { position: sticky; top: 0; background: #fff; padding: 6px 0; border-bottom: 1px solid #d0d7de; z-index: 2; }
nav button { margin: 2px 4px 2px 0; padding: 4px 10px; border: 1px solid #d0d7de; background: #f6f8fa; border-radius: 6px; cursor: pointer; font: inherit; }
nav button[aria-selected="true"] { background: #0969da; color: #fff; border-color: #0969da; }
section { display: none; margin-top: 12px; } section.on { display: block; }
.tools { margin: 8px 0; } .tools input { padding: 4px 8px; min-width: 280px; font: inherit; }
.wrap { overflow: auto; max-height: 78vh; border: 1px solid #d0d7de; }
table.t { font-size: 13px; } table.t thead { position: sticky; top: 0; z-index: 1; } table.t thead th { background: #f6f8fa; cursor: pointer; white-space: nowrap; }
table.t thead tr.grp th { cursor: default; font-weight: 600; color: #57606a; } table.t thead tr.f th { cursor: default; padding: 2px; } table.t thead tr.f input { width: 100%; box-sizing: border-box; font: inherit; font-size: 12px; }
tr.lvl1 td, tr.lvl2 td { color: #57606a; font-size: 12px; } tr.lvl1 td:first-child, tr.lvl2 td:first-child { padding-left: 18px; }
td.n { text-align: right; white-space: nowrap; } th.s-asc::after { content: " ▲"; } th.s-desc::after { content: " ▼"; }
.note { color: #57606a; font-size: 12px; } .muted { color: #57606a; }
@media (prefers-color-scheme: dark) { body { background: #0d1117; color: #e6edf3; } nav { background: #0d1117; }
  table.t thead th, nav button { background: #161b22; color: #e6edf3; } td, th { border-color: #30363d; } }
@media print { nav, .tools, tr.f { display: none; } section { display: block !important; page-break-after: always; } .wrap { max-height: none; overflow: visible; } }
"""

_JS = r"""
(function(){
  var tabs=document.querySelectorAll('nav button'), secs=document.querySelectorAll('section');
  function show(id){ secs.forEach(function(s){ s.classList.toggle('on', s.id===id); });
    tabs.forEach(function(b){ b.setAttribute('aria-selected', b.dataset.t===id ? 'true':'false'); });
    if(history.replaceState) history.replaceState(null,'','#'+id); }
  tabs.forEach(function(b){ b.addEventListener('click', function(){ show(b.dataset.t); }); });
  show((location.hash||'').slice(1) && document.getElementById(location.hash.slice(1)) ? location.hash.slice(1) : secs[0].id);
  function norm(s){ return (s||'').toString().toLowerCase(); }
  document.querySelectorAll('section').forEach(function(sec){
    var t=sec.querySelector('table.t'); if(!t) return;
    var body=t.tBodies[0], rows=Array.prototype.slice.call(body.rows), q=sec.querySelector('.tools input'), cnt=sec.querySelector('.cnt');
    var fl=Array.prototype.slice.call(t.querySelectorAll('tr.f input'));
    function apply(){ var g=norm(q&&q.value), n=0;
      rows.forEach(function(r){ var ok=!g || norm(r.textContent).indexOf(g)>=0;
        if(ok) fl.forEach(function(inp){ var v=norm(inp.value); if(v){ var c=r.cells[+inp.dataset.c]; if(!c || norm(c.textContent).indexOf(v)<0) ok=false; } });
        r.style.display=ok?'':'none'; if(ok) n++; });
      if(cnt) cnt.textContent=n+' / '+rows.length; }
    if(q) q.addEventListener('input', apply); fl.forEach(function(i){ i.addEventListener('input', apply); });
    var heads=t.querySelectorAll('thead tr.h th');
    heads.forEach(function(th, k){ th.addEventListener('click', function(){
      var asc=!th.classList.contains('s-asc'); heads.forEach(function(h){ h.classList.remove('s-asc','s-desc'); });
      th.classList.add(asc?'s-asc':'s-desc');
      rows.sort(function(a,b){ var x=a.cells[k], y=b.cells[k]; if(!x||!y) return 0;
        var u=x.dataset.v, v=y.dataset.v, p, w;
        if(u!==undefined && v!==undefined){ p=parseFloat(u); w=parseFloat(v);
          if(!isNaN(p)&&!isNaN(w)) return asc? p-w : w-p; if(u<v) return asc?-1:1; if(u>v) return asc?1:-1; return 0; }
        if(u!==undefined) return -1; if(v!==undefined) return 1;
        p=x.textContent; w=y.textContent; var c=p.localeCompare(w); return asc?c:-c; });
      rows.forEach(function(r){ body.appendChild(r); }); apply(); }); });
    apply();
  });
})();
"""


def _cell_html(v, fmt, lang, tag="td"):
    txt = html.escape(display(v, fmt, lang))
    key = _sort_key(v)
    num = isinstance(v, (int, float)) and not isinstance(v, bool)
    attrs = ""
    if key is not None:
        attrs += f' data-v="{html.escape(str(key))}"'
    if num:
        attrs += ' class="n"'
    return f"<{tag}{attrs}>{txt}</{tag}>"


def column_titles(t):
    """Назва кожної колонки: нижній непорожній рядок шапки (з урахуванням вертикально об'єднаних клітинок)."""
    n = len(t.rows[0]) if t.rows else 0
    out = []
    for k in range(n):
        title = ""
        for i in range(t.header - 1, -1, -1):
            v = t.rows[i][k]
            if v not in (None, ""):
                title = str(v)
                break
        out.append(title)
    return out


def header_rows(t):
    """HTML шапки: рядок груп (назви блоків над кількома колонками, colspan з об'єднаних клітинок) і рядок назв колонок."""
    titles = column_titles(t)
    res = []
    if t.header >= 2:
        n = len(titles)
        grp = [None] * n
        span = {}
        for (r1, k1, r2, k2) in getattr(t, "merges", []):
            if r1 == 1 and r2 < t.header and k2 > k1:          # блок над кількома колонками
                span[k1] = k2 - k1 + 1
        k = 0
        cells = []
        while k < n:
            v = t.rows[0][k]
            s = span.get(k, 1)
            txt = "" if v in (None, "") or str(v) == titles[k] and s == 1 else str(v)
            cells.append(f'<th colspan="{s}" class="g">{html.escape(txt)}</th>' if s > 1 else f'<th class="g">{html.escape(txt)}</th>')
            k += s
        if any(not c.endswith("></th>") for c in cells):
            res.append('<tr class="grp">' + "".join(cells) + "</tr>")
    res.append('<tr class="h">' + "".join(f"<th>{html.escape(x)}</th>" for x in titles) + "</tr>")
    return res


def table_html(t, lang):
    parts = [f'<section id="{t.sid}" aria-label="{html.escape(t.title)}"><h2>{html.escape(t.title)}</h2>']
    if t.header and len(t.rows) > t.header:
        parts.append('<div class="tools"><label>' + html.escape(_L("Пошук")) + ': <input type="search" aria-label="'
                     + html.escape(_L("Пошук")) + '"></label> <span class="cnt muted"></span> <span class="note">'
                     + html.escape(_L("Клік по заголовку — сортування; рядок під заголовком — фільтр колонки.")) + "</span></div>")
        parts.append('<div class="wrap"><table class="t"><thead>')
        for row in header_rows(t):
            parts.append(row)
        parts.append('<tr class="f">' + "".join(f'<th><input data-c="{k}" aria-label="{html.escape(column_titles(t)[k])}"></th>'
                                                for k in range(len(t.rows[0]))) + "</tr></thead><tbody>")
        lv = getattr(t, "levels", [0] * len(t.rows))
        for row, fr, l_ in zip(t.rows[t.header:], t.formats[t.header:], lv[t.header:]):
            cls = f' class="lvl{l_}"' if l_ else ""
            parts.append(f"<tr{cls}>" + "".join(_cell_html(v, f, lang) for v, f in zip(row, fr)) + "</tr>")
        parts.append("</tbody></table></div>")
    else:                                   # вільна форма (Огляд, Умови обробки, шапки) — таблиця без фільтрів
        parts.append('<div class="wrap"><table class="plain"><tbody>')
        for row, fr in zip(t.rows, t.formats):
            if all(v in (None, "") for v in row):
                continue
            parts.append("<tr>" + "".join(_cell_html(v, f, lang) for v, f in zip(row, fr)) + "</tr>")
        parts.append("</tbody></table></div>")
    parts.append("</section>")
    return "".join(parts)


def write_html(tables, path, lang=None, title="FoilCast", source_name=""):
    lang = lang or _i18n.report_lang()
    nav = "".join(f'<button type="button" data-t="{t.sid}" aria-selected="false">{html.escape(t.title)}</button>' for t in tables)
    head = (f"<h1>{html.escape(title)}</h1><p class='muted'>" + html.escape(_L(
        "Копія звіту {p1} для перегляду без Excel: ті самі значення, що й у книзі. Інтерактивний «План оплат» і графіки є лише в "
        "книзі; тут — таблиця оплат із фільтрами.", p1=source_name)) + "</p>")
    body = head + f"<nav role='tablist'>{nav}</nav>" + "".join(table_html(t, lang) for t in tables) + f"<script>{_JS}</script>"
    # вбудований CJK-шрифт (≈ 2,8 МБ) — лише якщо у звіті є китайські символи; uk / en показують системні шрифти
    cjk = lang == "zh-CN" or bool(re.search(r"[\u2e80-\u9fff\uf900-\ufaff]", body))
    page = htmlfont.page(title, body, lang, embed_font=cjk, extra_css=_CSS)
    if not cjk:
        page = page.replace(htmlfont.font_face_css(False), "")
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(page)
    os.replace(tmp, path)
    return path


def export_report(xlsx_path, formats=("html", "csv"), out_dir=None, lang=None, delimiter=";"):
    """Створює HTML / CSV поруч із книгою (або в out_dir). -> {"html": шлях, "csv": {id: шлях}, "unevaluated": n}."""
    lang = lang or _i18n.report_lang()
    out_dir = out_dir or os.path.dirname(os.path.abspath(xlsx_path))
    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    tables = read_tables(xlsx_path, lang)
    res = {"html": None, "csv": {}, "unevaluated": sum(t.unevaluated for t in tables)}
    if "html" in formats:
        res["html"] = write_html(tables, os.path.join(out_dir, base + ".html"), lang, title=f"FoilCast — {base}",
                                 source_name=os.path.basename(xlsx_path))
    if "csv" in formats:
        res["csv"] = write_csv(tables, os.path.join(out_dir, base + "_csv"), base, delimiter)
    return res


def parse_html_tables(path):
    """Для автотестів: HTML-звіт -> {id: [[текст клітинки]]} (усі рядки, включно із заголовком; без рядка фільтрів)."""
    from html.parser import HTMLParser

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.res, self.sec, self.row, self.cell, self.skip = {}, None, None, None, 0

        def handle_starttag(self, tag, a):
            a = dict(a)
            if tag == "section":
                self.sec = a.get("id")
                self.res[self.sec] = []
            elif tag == "tr" and self.sec:
                self.skip = "f" in (a.get("class") or "").split()
                self.row = []
            elif tag in ("td", "th") and self.row is not None and not self.skip:
                self.cell = {"t": "", "v": a.get("data-v")}

        def handle_endtag(self, tag):
            if tag in ("td", "th") and self.cell is not None:
                self.row.append(self.cell)
                self.cell = None
            elif tag == "tr" and self.row is not None:
                if not self.skip:
                    self.res[self.sec].append(self.row)
                self.row = None
            elif tag == "section":
                self.sec = None

        def handle_data(self, d):
            if self.cell is not None:
                self.cell["t"] += d

    p = P()
    with open(path, encoding="utf-8") as fh:
        p.feed(fh.read())
    return p.res


def settings_formats(settings):
    ex = settings.get("exports") or {}
    return tuple(f for f in ("html", "csv") if ex.get(f))
