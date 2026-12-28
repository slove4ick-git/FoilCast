"""Запис result.xlsx: Зведення (групування з підсумками), Проблеми, Умови_обробки."""
import datetime as dt
import os
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import Outline

from .processor import PROBLEM_TITLES
from .settings import MK as _MK
from . import terms, zayavky
from foilcast import i18n as _i18n
from foilcast.i18n import _L

FONT = "Arial"
FMT = {
    "qty": "#,##0.000",
    "money": "#,##0.00",
    "price": "#,##0.00##",
    "int": "0",
    "date": "DD.MM.YYYY",   # лише для uk; у коді використовується _i18n.xl_date()
    "text": "@",
}
SUB_FMT = {"qty": '#,##0.000;-#,##0.000;"–"', "money": '#,##0.00;-#,##0.00;"–"'}
LEVEL_FILLS = ["D9E1F2", "E2EFDA", "FFF2CC", "FCE4D6", "EDEDED", "DDEBF7", "F2F2F2"]
WIDTH = {"group": 42, "code": 11, "name": 58, "currency": 9, "unit": 7}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _ref(sid, cell="A1"):
    """Посилання на клітинку аркуша за ідентифікатором: 'Назва аркуша'!A1."""
    return f"'{terms.sheet(sid)}'!{cell}"


def _safe(v):
    """Неіснуючі роки (до 1901 / після 2100) і текстові помилки Excel (#…) — порожньо."""
    if isinstance(v, (dt.date, dt.datetime)) and not (1901 <= v.year <= 2100):
        return None
    if isinstance(v, str) and v.strip().startswith("#"):
        return None
    if isinstance(v, float) and v != v:
        return None
    return v


def _available(meta, settings):
    """Усі доступні колонки: id -> специфікація (top/sub з джерела, format, subtotal, key для приміток)."""
    av, order = {}, []
    srcs = meta["sources"]
    for col in settings["output_columns"]:
        sid = col.get("src")
        top, sub = col.get("title", ""), ""
        if sid:
            lab = srcs[sid]["labels"].get(col["id"]) if sid in srcs else None
            if lab:
                top, sub = lab
            top = col.get("title") or top or col["id"]
        av[col["id"]] = {"id": col["id"], "src_top": top, "src_sub": sub, "format": col.get("format", "text"),
                         "subtotal": bool(col.get("subtotal")), "key": col["id"]}
        order.append(col["id"])
    for i, title in enumerate(meta["month_titles"]):
        k = ("month", meta["month_keys"][i])
        av[k] = {"id": k, "src_top": settings["writeoff_block_title"], "src_sub": title, "format": "qty",
                 "subtotal": True, "key": "months"}
        order.append(k)
    # 1.15.1: «Рекомендована дія» і «Чому?» у «Зведенні» не формуються
    for cid, title, fmt in (("stock_days", _L("Запасу вистачить, днів"), "int"), ("status", _L("Статус"), "text")):
        k = ("calc", cid)
        av[k] = {"id": k, "src_top": "", "src_sub": title, "format": fmt, "subtotal": False, "key": "calc:" + cid}
    if meta.get("zayavky") is not None:
        for c in zayavky.output_columns(settings):
            av[c["id"]] = {"id": c["id"], "src_top": c["top"], "src_sub": c["sub"], "format": c["format"],
                           "subtotal": c["subtotal"], "key": "z:" + c["id"][1]}
            order.append(c["id"])
        # 1.20.0: є не лише USD — кожна грошова колонка ділиться на підколонки за валютами
        curs = zayavky.currency_split(meta)
        if curs:
            for mid in zayavky.money_column_ids(settings):
                base = av.pop(("z", mid), None)
                if base is None:
                    continue
                pos = order.index(("z", mid))
                order.pop(pos)
                title = _strip_cur(base["src_sub"])
                for j, cur in enumerate(curs):
                    k = ("z", f"{mid}@{cur}")
                    av[k] = dict(base, id=k, src_top=title, src_sub=cur, split=title, split_of=mid)
                    order.insert(pos + j, k)
        k = ("calc", "total_all")
        av[k] = {"id": k, "src_top": "", "src_sub": _L("Всього"), "format": "qty", "subtotal": True,
                 "key": "calc:total_all"}
        order.append(k)
    order += [("calc", "stock_days"), ("calc", "status")]
    return av, order


def _sym(cur):
    return terms.cur_symbol(cur or terms.default_currency())


_SHARE_KEYS = {"adv1": 0, "adv2": 1, "rest_sum": 2}


def _share_note(cell, cid, b):
    """1.23.0: примітка на сумі частини оплати — фактична частка й умови партії (назва колонки — нейтральна).
    Лише якщо умови партії відрізняються від 20 / 60 / 20."""
    base = str(cid).split("@")[0]
    if base not in _SHARE_KEYS or not b.get("shares_txt") or b["shares_txt"] == _i18n.get_names().get("SCHEME_SP"):
        return
    from . import notes as _n
    try:
        parts = [float(x) for x in b["shares_txt"].split(" / ")]
    except ValueError:
        return
    i = _SHARE_KEYS[base]
    if base == "rest_sum" and b.get("final_second"):
        i = 1
    _n.put(cell, _L("Фактично: {p1:g} % (умови партії {p2} %", p1=parts[i], p2=b['shares_txt'])
                 + (f", {b['share_src']}" if b.get("share_src") else "") + ")"
                 + (_L("; 2-га частина — завершальна") if b.get("final_second") else ""))


def _strip_cur(title):
    """«1-ша частина авансу 20%, $» -> «1-ша частина авансу 20%»."""
    t = str(title or "")
    return t[:-3] if t.endswith(", $") else t


def _layout(settings):
    """settings.layout + B3/B4: якщо у користувацькому layout (settings.json від 1.8–1.9) немає колонок
    «Запасу вистачить, днів» і «Статус» — вставляються одразу після «Всього» (або після «Остаток»)."""
    import copy
    lay = copy.deepcopy(settings.get("layout") or [])
    if settings.get("layout_no_auto_calc"):
        return lay   # 1.21.0: профіль без прогнозу (лаки) — «Запасу вистачить» / «Статус» не додаються
    # 1.19.0: layout зі старого settings.json — «У дорозі» замінюється на «пливе» / «їде Європою» / дату в Європу
    for b in lay:
        cols_ = b.get("columns", [])
        for j, c in enumerate(cols_):
            if c.get("id") == "z:in_transit":
                w = c.get("width", 13)
                cols_[j:j + 1] = [{"id": "z:in_transit_sea", "width": w}, {"id": "z:awaiting_eu", "width": w},
                                  {"id": "z:in_transit_eu", "width": w},
                                  {"id": "z:eu_plan", "width": w}]
                break
    # 0.7.0: макет без «Очікує транспорту для перевезення Європою» (зі старого settings.json) — колонка вставляється після
    # «У дорозі (пливе)», якщо стан описано в колонках заявок
    zcols = {c.get("id") for c in (settings.get("zayavky") or {}).get("columns") or []}
    if "awaiting_eu" in zcols and not any(c.get("id") == "z:awaiting_eu" for b in lay for c in b.get("columns", [])):
        for b in lay:
            cols_ = b.get("columns", [])
            j = next((k for k, c in enumerate(cols_) if c.get("id") == "z:in_transit_sea"), None)
            if j is not None:
                cols_.insert(j + 1, {"id": "z:awaiting_eu", "width": 15})
                break
    ids = {c["id"] for b in lay for c in b.get("columns", [])}
    add = [{"id": i, "width": w} for i, w in (("calc:stock_days", 11), ("calc:status", 16)) if i not in ids]
    if not add:
        return lay
    for anchor in ("calc:total_all", "ost_qty"):
        for b in lay:
            cols = b.get("columns", [])
            for j, c in enumerate(cols):
                if c["id"] == anchor:
                    if anchor == "ost_qty":
                        lay.insert(lay.index(b) + 1, {"title": "", "header": "row2", "columns": add})
                    else:
                        cols[j + 1:j + 1] = add
                    return lay
    lay.append({"title": "", "header": "row2", "columns": add})
    return lay


def _block_id(block):
    """Ідентифікатор блоку колонок за ЇХНІМИ ідентифікаторами (не за назвою блоку): stock | writeoff | payments | orders_dates."""
    ids = {c.get("id") for c in block.get("columns", [])}
    for bid, marker in (("stock", "ost_qty"), ("writeoff", "months"), ("payments", "z:total"),
                        ("orders_dates", "z:date_req")):
        if marker in ids:
            return bid
    return None


def _columns(meta, settings):
    """Колонки в порядку settings.layout (блоки, назви, ширини, приховані). Невказані — у кінці."""
    av, order = _available(meta, settings)
    out, used = [], set()
    layout = _layout(settings)
    for bi, block in enumerate(layout):
        btitle = (block.get("title") or "").replace("{writeoff}", settings["writeoff_block_title"])
        bid = _block_id(block)
        mode = block.get("header") or ("block" if btitle else "merge")
        for spec in block.get("columns", []):
            sid = spec["id"]
            if sid == "months":
                keys = [k for k in order if isinstance(k, tuple) and k[0] == "month"]
            elif sid.startswith("z:"):
                keys = [("z", sid[2:])]
                if keys[0] not in av:   # 1.20.0: розбито за валютами
                    keys = [k for k in order if isinstance(k, tuple) and k[0] == "z"
                            and av.get(k, {}).get("split_of") == sid[2:]]
            elif sid.startswith("calc:"):
                keys = [("calc", sid[5:])]
            else:
                keys = [sid]
            for k in keys:
                if k not in av or k in used:
                    continue
                used.add(k)
                a = av[k]
                tpl = spec.get("title")
                if tpl:
                    name = tpl.format(top=a["src_top"], sub=a["src_sub"]).strip()
                elif isinstance(k, tuple):
                    name = a["src_sub"]
                else:
                    name = (a["src_top"] + (" " + a["src_sub"] if a["src_sub"] else "")).strip()
                c = dict(a, block=bi, hmode=mode, btitle=btitle, bid=bid, name=name, width=spec.get("width"),
                         hidden=bool(spec.get("hidden")))
                if a.get("split"):
                    # 1.20.0: заголовок колонки — над підколонками валют (рядок 1), валюта — у рядку 2
                    c.update(block=bi + (block.get("columns", []).index(spec) + 1) / 1000.0, hmode="block",
                             btitle=a["split"], name=f"{a['split']}, {a['src_sub']}")
                c["top"], c["sub"] = (btitle, name) if mode == "block" else ((name, "") if mode == "merge"
                                                                             else ("", name))
                if a.get("split"):
                    c["top"], c["sub"] = a["split"], a["src_sub"]
                out.append(c)
    nb = len(layout)
    for k in order:
        if k in used or settings.get("layout_strict"):   # 1.21.0: лаки — лише колонки з layout
            continue
        a = av[k]
        nb += 1
        name = a["src_sub"] if isinstance(k, tuple) else a["src_top"]
        top, sub = (a["src_top"], a["src_sub"]) if a["src_sub"] else (a["src_top"], "")
        bid_ = {"z": "orders_dates", "month": "writeoff"}.get(k[0]) if isinstance(k, tuple) else None
        out.append(dict(a, block=nb, hmode="block" if sub else "merge", btitle=top, bid=bid_, name=name, width=None,
                        hidden=False, top=top, sub=sub))
    # сусідні «доповнені» колонки одного блоку джерела — в один блок
    for x, y in zip(out, out[1:]):
        if y["block"] > len(layout) and y["hmode"] == "block" and x["hmode"] == "block" \
                and x["btitle"] == y["btitle"]:
            y["block"] = x["block"]
    return out


def _write_header(ws, cols, bold, hdr_fill, center):
    from . import notes
    ncol = len(cols)
    c = 0
    while c < ncol:
        col = cols[c]
        e = c
        while e + 1 < ncol and cols[e + 1]["block"] == col["block"]:
            e += 1
        if col["hmode"] == "block":
            ws.cell(1, c + 1, col["btitle"])
            notes.put(ws.cell(1, c + 1), notes.BLOCK.get(col.get("bid"))
                      or (notes.COLUMN.get(col["key"]) if col.get("split") else None))
            for k in range(c, e + 1):
                ws.cell(2, k + 1, cols[k]["sub"])
                notes.put(ws.cell(2, k + 1), notes.COLUMN.get(cols[k]["key"]))
            if e > c:
                ws.merge_cells(start_row=1, start_column=c + 1, end_row=1, end_column=e + 1)
        elif col["hmode"] == "row2":
            for k in range(c, e + 1):
                ws.cell(2, k + 1, cols[k]["sub"])
                notes.put(ws.cell(2, k + 1), notes.COLUMN.get(cols[k]["key"]))
        else:
            for k in range(c, e + 1):
                ws.cell(1, k + 1, cols[k]["top"])
                notes.put(ws.cell(1, k + 1), notes.COLUMN.get(cols[k]["key"]))
                ws.merge_cells(start_row=1, start_column=k + 1, end_row=2, end_column=k + 1)
        c = e + 1
    for r in (1, 2):
        for k in range(1, ncol + 1):
            cell = ws.cell(r, k)
            cell.font, cell.fill, cell.alignment, cell.border = bold, hdr_fill, center, BORDER


def _entries(items):
    """Плоский список рядків з вузлами груп. Повертає [(type, depth, payload)]."""
    entries, stack = [], []
    for it in items:
        path = it["_path"]
        common = 0
        while common < len(stack) and common < len(path) and stack[common] == path[common]:
            common += 1
        stack = stack[:common]
        for d in range(common, len(path)):
            stack.append(path[d])
            entries.append(["group", d, path[d], " - ".join(path[:d + 1])])
        entries.append(["item", len(path), it])
        batches = it.get("batches") or []
        if len(batches) > 1:  # одна партія — у рядку позиції; кілька — згорнуті рядки під позицією
            for b in batches:
                entries.append(["batch", min(len(path) + 1, 7), it, b])
    return entries


def _hide_row(it, settings, meta, zagg):
    """«Всього» = 0 і позиція не ходова (середнє списання ≤ 0) — рядок у «Зведенні» ховаємо."""
    batches = it.get("batches") or []
    nb = len(batches)
    tv = _total_all(it, batches, nb, zagg, settings, [])
    if tv is None:
        if nb:
            return False  # є партії заявок, але «Всього» не визначено (напр. одиниця виміру) — не ховаємо
        tv = 0  # даних немає зовсім — рахуємо як нуль
    if tv != 0:
        return False
    return not _moving(it, meta, settings)  # ходова позиція (матиме списання, тому буде закупівля) — не ховаємо


# «Зведення» без грошових / планових колонок оплат (файл «…_Зведення.xlsx»): колонки визначаються за ІДЕНТИФІКАТОРАМИ
SUMMARY_DROP_Z = frozenset({"date_req", "prod_date", "delivery_date", "total", "unpaid", "adv1", "adv1_plan", "adv2_plan",
                            "adv2", "rest_date", "rest_sum"})
SUMMARY_DROP_CALC = frozenset({"stock_days", "status"})


def _summary_drops(col, keep_prod_date=False):
    """Колонку (елемент _columns) не потрібно в файлі «…_Зведення.xlsx»?
    0.7.0: чи лишати планову дату виготовлення — прапорець матеріалу `summary_keep_prod_date` (у профілі лаків — так)."""
    k = col.get("id")
    if not isinstance(k, tuple):
        return False
    base = col.get("split_of") or k[1]
    if k[0] == "z":
        drop_z = SUMMARY_DROP_Z - {"prod_date"} if keep_prod_date else SUMMARY_DROP_Z
        return base in drop_z or str(base).endswith(_MK)       # суми виробнику й колонки націнки
    return k[0] == "calc" and k[1] in SUMMARY_DROP_CALC


def _write_summary_only(out_path, drop_cols):
    """drop_cols — номери колонок аркуша «Зведення» (з 1), яких не повинно бути у другому файлі."""
    wb = load_workbook(out_path)
    summary_name = terms.sheet("summary")
    for name in list(wb.sheetnames):
        if name != summary_name:
            del wb[name]
    ws = wb[summary_name]
    wb.active = 0
    ws.sheet_view.tabSelected = True

    hidden = set()
    for dimension in ws.column_dimensions.values():
        if not dimension.hidden:
            continue
        first = dimension.min
        last = dimension.max or first
        if first:
            hidden.update(range(first, last + 1))

    removed = set(hidden) | {c for c in drop_cols if c <= ws.max_column}

    retained = [col for col in range(1, ws.max_column + 1) if col not in removed]
    new_col = {old: index for index, old in enumerate(retained, 1)}
    dimensions = {
        col: (ws.column_dimensions[get_column_letter(col)].width,
              ws.column_dimensions[get_column_letter(col)].outlineLevel,
              ws.column_dimensions[get_column_letter(col)].collapsed)
        for col in retained
    }
    formulas = [
        (cell.row, cell.column, cell.coordinate, cell.value)
        for cell in ws._cells.values()
        if cell.data_type == "f" and cell.column in new_col
    ]
    merges = []
    for merged in list(ws.merged_cells.ranges):
        start = ws.cell(merged.min_row, merged.min_col)
        merges.append((merged.min_row, merged.max_row, merged.min_col, merged.max_col,
                       start.value, copy(start._style), copy(start.comment)))
        ws.unmerge_cells(str(merged))

    for col in sorted(removed, reverse=True):
        ws.delete_cols(col)

    for row, col, origin, formula in formulas:
        target = f"{get_column_letter(new_col[col])}{row}"
        ws[target] = Translator(formula, origin=origin).translate_formula(target)

    for key in list(ws.column_dimensions):
        del ws.column_dimensions[key]
    for col, (width, outline_level, collapsed) in dimensions.items():
        dimension = ws.column_dimensions[get_column_letter(new_col[col])]
        dimension.width = width
        dimension.outlineLevel = outline_level
        dimension.collapsed = collapsed
    for row_min, row_max, col_min, col_max, value, style, comment in merges:
        segment = []
        for col in range(col_min, col_max + 1):
            if col in new_col and (not segment or col == segment[-1] + 1):
                segment.append(col)
            elif segment:
                _restore_merge(ws, row_min, row_max, segment, new_col, value, style, comment)
                segment = [col] if col in new_col else []
        if segment:
            _restore_merge(ws, row_min, row_max, segment, new_col, value, style, comment)

    if ws.max_column:
        ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"
    ws.conditional_formatting._cf_rules.clear()

    second_path = os.path.splitext(out_path)[0] + terms.label("file.summary_suffix") + ".xlsx"
    tmp = second_path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, second_path)


def _restore_merge(ws, row_min, row_max, columns, new_col, value, style, comment):
    first = new_col[columns[0]]
    last = new_col[columns[-1]]
    anchor = ws.cell(row_min, first)
    anchor.value = value
    anchor._style = copy(style)
    anchor.comment = copy(comment)
    if first != last or row_min != row_max:
        ws.merge_cells(start_row=row_min, start_column=first, end_row=row_max, end_column=last)


def write_result(out_path, items, problems, meta, settings, ctx):
    wb = Workbook()
    ws = wb.active
    ws.title = terms.sheet("summary")
    cols = _columns(meta, settings)
    ncol = len(cols)
    base_font = Font(name=FONT, size=9)
    bold = Font(name=FONT, size=9, bold=True)
    hdr_fill = PatternFill("solid", start_color="F2F2F2")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    _write_header(ws, cols, bold, hdr_fill, center)
    from . import notes as _notes
    for k_, c_ in enumerate(cols):
        if c_["id"] == ("calc", "stock_days"):
            for rr_ in (1, 2):
                if ws.cell(rr_, k_ + 1).value:
                    _notes.put(ws.cell(rr_, k_ + 1), stock_days_note(settings, meta), height=150)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 24

    # «Всього» = 0 і позиція не ходова — рядок у «Зведенні» не показуємо (інші листи рахують усі items)
    zagg = {}
    if any(c["id"] == ("calc", "total_all") for c in cols):
        shown_items = [it for it in items if not _hide_row(it, settings, meta, zagg)]
    else:
        shown_items = items

    # Рядок 3 — РАЗОМ; дані з рядка 4
    entries = _entries(shown_items)
    first_row = 4
    for i, e in enumerate(entries):
        e.append(first_row + i)
    last_row = first_row + len(entries) - 1

    open_nodes = []
    ends = {}
    for e in entries:
        if e[0] != "group":
            continue
        while open_nodes and open_nodes[-1][1] >= e[1]:
            n = open_nodes.pop()
            ends[id(n)] = e[-1] - 1
        open_nodes.append(e)
    for n in open_nodes:
        ends[id(n)] = last_row

    sub_idx = [i for i, col in enumerate(cols) if col["subtotal"]]
    batch_font = Font(name=FONT, size=9, italic=True)
    fc_font = Font(name=FONT, size=9, italic=True,
                   color=settings.get("zayavky", {}).get("forecast", {}).get("font_color", "808080"))
    batch_rows = []
    tot_ids = ("ost_qty", ("z", "qty"), ("z", "in_production"), ("z", "supplier_stock"), ("z", "in_transit"),
               ("z", "in_transit_sea"), ("z", "awaiting_eu"), ("z", "in_transit_eu"))
    tot_k = [k for k, c_ in enumerate(cols) if c_["id"] in tot_ids]
    use_formulas = settings.get("subtotals") == "formulas"
    row_total, row_total_ref, stock_rows, stock_cells = {}, {}, [], []
    group_values = []
    ost_k = next((k for k, c_ in enumerate(cols) if c_["id"] == "ost_qty"), None)
    item_values = {}
    stats = {"rows": len(entries), "items": 0, "groups": 0, "formulas": 0, "batches": 0}

    item_rows = {}
    meta["_item_rows"] = item_rows      # 1.32.0: код -> рядок «Зведення» (посилання з «Огляду»)
    for n, e in enumerate(entries):
        if n % 1000 == 0:
            ctx.check()
        r = e[-1]
        if e[0] == "item":
            it = e[2]
            item_rows.setdefault(str(it.get("code")), r)
            stats["items"] += 1
            if not any(c_["id"] == ("calc", "total_all") for c_ in cols) or \
                    (not it.get("batches") and ost_k is not None):
                ov = it.get("ost_qty")
                if isinstance(ov, (int, float)) and not isinstance(ov, bool):
                    row_total[r] = ov
                    if ost_k is not None:
                        row_total_ref[r] = f"{get_column_letter(ost_k + 1)}{r}"
            ws.row_dimensions[r].outline_level = min(e[1], 7)
            for k, col in enumerate(cols):
                batches = it.get("batches") or []
                nb = len(batches)
                if nb > 1 and k == 0:
                    multi_fill = PatternFill("solid", start_color=settings["zayavky"].get("multi_batch_fill", "E4DFEC"))
                    for kk in range(1, ncol + 1):
                        ws.cell(r, kk).fill = multi_fill
                if col["id"] == ("calc", "stock_days"):
                    info = _stock_info(it, row_total.get(r), meta, settings)
                    sd = info["days"]
                    stock_rows.append(dict(_stock_row(it, row_total.get(r), info, meta, settings), r=r))
                    if sd is None:
                        continue
                    ref = row_total_ref.get(r)
                    avg = meta.get("avg", {}).get(str(it.get("code"))) or 0
                    if _basis(settings) == "forecast":
                        # прохід уперед по прогнозу — число (у Excel формулою не відтворюється); «> N» — текст,
                        # умовне форматування «менше N» на нього не спрацьовує (запасу досить)
                        cell = ws.cell(r, k + 1, days_text(info))
                    elif use_formulas and ref:
                        cell = ws.cell(r, k + 1, f"=IF(N({ref})<=0,0,ROUND(N({ref})/({avg!r}*12/365),0))")
                    else:
                        cell = ws.cell(r, k + 1, sd)
                    cell.font = base_font
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="center")
                    if info.get("spec"):
                        _notes.put(cell, _L("За специфікацією {p1} (коди: {p2}): склад і прогноз списання всіх кодів групи "
            "разом, замовлені партії — у місяці приходу. Заявка оформлюється на специфікацію в "
            "цілому.", p1=info['spec']['spec'], p2=', '.join(info['spec']['codes'])))
                    stock_cells.append(f"{get_column_letter(k + 1)}{r}")
                    continue
                if col["id"] == ("calc", "status"):
                    st = stock_rows[-1]["status"] if stock_rows and stock_rows[-1]["r"] == r else \
                        _status(it, meta, settings)
                    if st:
                        cell = ws.cell(r, k + 1, st[0])
                        cell.font = Font(name=FONT, size=9, bold=True, color=st[2])
                        cell.fill = PatternFill("solid", start_color=st[1])
                        cell.alignment = Alignment(horizontal="center")
                    continue
                if col["id"] == ("calc", "total_all"):
                    tv = _total_all(it, batches, nb, zagg, settings, problems)
                    if tv is None:
                        continue
                    row_total[r] = tv
                    row_total_ref[r] = f"{get_column_letter(k + 1)}{r}"
                    if use_formulas:
                        refs = [f"N({get_column_letter(kk + 1)}{r})" for kk in tot_k]
                        cell = ws.cell(r, k + 1, "=" + "+".join(refs))
                    else:
                        cell = ws.cell(r, k + 1, tv)
                    cell.font = base_font
                    cell.number_format = FMT["qty"]
                    later = (((meta.get("demand") or {}).get("codes") or {}).get(str(it.get("code"))) or {}).get("later")
                    if later and _basis(settings) == "forecast":
                        # 1.18.0 Ф4: партії з приходом за горизонтом — у «Всього», але не в днях запасу
                        keys_ = (meta.get("demand") or {}).get("keys") or []
                        _notes.put(cell, _L("З них {later:,.0f} @@UNIT@@ прийде після горизонту прогнозу ({p1} {p2}): у «Запасу "
            "вистачить, днів» не враховано.", later=later, p1=settings['month_names'][keys_[-1][1] - 1], p2=keys_[-1][0]).replace(*_i18n.thousands_sep()) if keys_ else None)
                    item_values.setdefault(r, {})[k] = tv
                    continue
                if isinstance(col["id"], tuple) and col["id"][0] == "z":
                    if nb == 1:
                        v = batches[0]["v"].get(col["id"][1])
                    elif nb > 1:
                        v = zagg.setdefault(id(it), zayavky.aggregate(batches, settings)).get(col["id"][1])
                        if v is not None and k in sub_idx and use_formulas:
                            # SUBTOTAL у рядку позиції: групові SUBTOTAL його не враховують (без подвоєння)
                            L = get_column_letter(k + 1)
                            cell = ws.cell(r, k + 1, f"=SUBTOTAL(9,{L}{r + 1}:{L}{r + nb})")
                            cell.font = base_font
                            cell.number_format = FMT[col["format"]]
                            stats["formulas"] += 1
                            continue
                    else:
                        v = None
                elif isinstance(col["id"], tuple):
                    v = it["months"].get(col["id"][1])
                else:
                    v = it.get(col["id"])
                v = _safe(v)
                if v is None or v == "":
                    continue
                cell = ws.cell(r, k + 1, v)
                cell.font = base_font
                if isinstance(col["id"], tuple) and col["id"][0] == "z" and nb and col["id"][1] in (
                        batches[0]["v"] if nb == 1 else zagg.get(id(it), {})).get("_fc", ()):
                    cell.font = fc_font
                fmt = col["format"]
                if fmt == "date" and isinstance(v, (dt.date, dt.datetime)):
                    cell.number_format = _i18n.xl_date()
                elif fmt in ("qty", "money", "price", "int") and isinstance(v, (int, float)):
                    cell.number_format = FMT[fmt]
                if k in sub_idx and isinstance(v, (int, float)) and not isinstance(v, bool):
                    item_values.setdefault(r, {})[k] = v
                if nb == 1 and isinstance(col["id"], tuple):
                    _share_note(cell, col["id"][1], batches[0])
        elif e[0] == "batch":
            # Партія з «Заявки та оплати»: окремий рядок під позицією; залишки/списання порожні
            it, b = e[2], e[3]
            stats["batches"] += 1
            batch_rows.append(r)
            ws.row_dimensions[r].outline_level = e[1]
            ws.row_dimensions[r].hidden = True  # згорнуто під рядком позиції
            for k, col in enumerate(cols):
                cid = col["id"]
                if isinstance(cid, tuple) and cid[0] == "z":
                    v = b["v"].get(cid[1])
                elif cid in ("group", "code", "name"):
                    v = it.get(cid)
                else:
                    v = None
                v = _safe(v)
                if v is None or v == "":
                    continue
                cell = ws.cell(r, k + 1, v)
                cell.font = batch_font
                if isinstance(cid, tuple) and cid[1] in b["v"].get("_fc", ()):
                    cell.font = fc_font
                if isinstance(cid, tuple):
                    _share_note(cell, cid[1], b)
                fmt = col["format"]
                if fmt == "date" and isinstance(v, (dt.date, dt.datetime)):
                    cell.number_format = _i18n.xl_date()
                elif fmt in ("qty", "money", "price", "int") and isinstance(v, (int, float)):
                    cell.number_format = FMT[fmt]
                # у режимі values підсумки рахуються з рядка позиції, рядки партій не додаються
        else:
            stats["groups"] += 1
            depth = e[1]
            ws.row_dimensions[r].outline_level = depth
            fill = PatternFill("solid", start_color=LEVEL_FILLS[depth % len(LEVEL_FILLS)])
            a = ws.cell(r, 1, e[2])
            a.alignment = Alignment(indent=depth)
            for k in range(1, ncol + 1):
                cell = ws.cell(r, k)
                cell.font, cell.fill = bold, fill
            s, t = r + 1, ends[id(e)]
            n_items = sum(1 for x in entries[s - first_row:t - first_row + 1] if x[0] == "item")
            ws.cell(r, 3, _L("({n_items} поз.)", n_items=n_items)).font = bold
            for k in sub_idx:
                L = get_column_letter(k + 1)
                if use_formulas:
                    ws.cell(r, k + 1, f"=SUBTOTAL(9,{L}{s}:{L}{t})")
                    stats["formulas"] += 1
                else:
                    group_values.append((r, k, s, t))   # рядки позицій групи йдуть ПІСЛЯ рядка групи — суму рахуємо після циклу
                ws.cell(r, k + 1).number_format = SUB_FMT.get(cols[k]["format"], FMT["qty"])

    for r, k, s_, t in group_values:
        ws.cell(r, k + 1, round(sum(item_values.get(x, {}).get(k, 0) for x in range(s_, t + 1)), 6))

    tot_fill = PatternFill("solid", start_color="BDD7EE")
    ws.cell(3, 1, _L("РАЗОМ"))
    ws.cell(3, 3, _L("({p1} поз.)", p1=stats['items']))
    for k in range(1, ncol + 1):
        ws.cell(3, k).font, ws.cell(3, k).fill = bold, tot_fill
    for k in sub_idx:
        L = get_column_letter(k + 1)
        if entries:
            if use_formulas:
                ws.cell(3, k + 1, f"=SUBTOTAL(9,{L}{first_row}:{L}{last_row})")
                stats["formulas"] += 1
            else:
                ws.cell(3, k + 1, sum(v.get(k, 0) for v in item_values.values()))
        ws.cell(3, k + 1).number_format = SUB_FMT.get(cols[k]["format"], FMT["qty"])

    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=True)
    ws.freeze_panes = "D3"
    # 1.32.0: легенда вгорі (праворуч від заголовків) і друк A4 альбомно з назвою й датою
    from .terms import FORECAST_LEGEND
    lg = ws.cell(1, ncol + 2, _L("Легенда: {FORECAST_LEGEND}. Партії — під «+» ліворуч від номерів рядків (кнопки «1» "
            "/ «2» над ними — згорнути / розгорнути всі).", FORECAST_LEGEND=FORECAST_LEGEND))
    lg.font = Font(name=FONT, size=9, italic=True, color="808080")
    lg.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=1, start_column=ncol + 2, end_row=2, end_column=ncol + 7)
    _print_setup(ws, _L("Зведення"), meta, fit_height=0, title_rows="1:2")
    for k, col in enumerate(cols):
        w = col.get("width") or (WIDTH.get(col["id"]) if isinstance(col["id"], str) else None)
        dim = ws.column_dimensions[get_column_letter(k + 1)]
        dim.width = w or {"date": 11, "money": 15, "qty": 13}.get(col["format"], 12)
        if col.get("hidden"):
            dim.hidden = True
    if entries:
        ws.auto_filter.ref = f"A2:{get_column_letter(ncol)}{last_row}"
    sd_k = next((k for k, c_ in enumerate(cols) if c_["id"] == ("calc", "stock_days")), None)
    if sd_k is not None and entries:
        from openpyxl.formatting.rule import CellIsRule
        # 1.18.0 Ф5: пороги — за строками постачальника коду; рядки з однаковими порогами — одним правилом
        col_l = get_column_letter(sd_k + 1)
        by_thr = {}
        for x in stock_rows:
            by_thr.setdefault((x["red"], x["yellow"]), []).append(x["r"])
        dflt = stock_thresholds(settings)
        listed = {x["r"] for x in stock_rows}
        rest = [r_ for r_ in range(first_row, last_row + 1) if r_ not in listed]
        if rest:
            by_thr.setdefault(dflt, []).extend(rest)
        for (red, yellow), rows_ in sorted(by_thr.items()):
            rows_ = sorted(rows_)
            parts, a_ = [], rows_[0]
            for p_, q_ in zip(rows_, rows_[1:] + [None]):
                if q_ != p_ + 1:
                    parts.append(f"{col_l}{a_}" if a_ == p_ else f"{col_l}{a_}:{col_l}{p_}")
                    a_ = q_
            rng = " ".join(parts)
            ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=[str(red)], stopIfTrue=True,
                                                          fill=PatternFill("solid", start_color="FFC7CE",
                                                                           end_color="FFC7CE"),
                                                          font=Font(color="9C0006", bold=True)))
            ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=[str(yellow)],
                                                          fill=PatternFill("solid", start_color="FFEB9C",
                                                                           end_color="FFEB9C"),
                                                          font=Font(color="7F6000")))
    stats["stock_rows"] = stock_rows

    if meta.get("zayavky") is not None:
        ws.row_dimensions[2].height = 48

    # Різні одиниці виміру в підсумку групи
    unit_k = next((k for k, c_ in enumerate(cols) if c_["id"] == "unit"), None)
    if unit_k is not None:
        for e in entries:
            if e[0] != "group":
                continue
            s, t = e[-1] + 1, ends[id(e)]
            units = {x[2].get("unit") for x in entries[s - first_row:t - first_row + 1]
                     if x[0] == "item" and x[2].get("unit") and x[-1] in item_values}
            if len(units) > 1:
                from .processor import Problem
                problems.append(Problem("MixedUnits", _L("Зведення"), e[-1], "",
                                        _L("група «{p1}»: підсумок кількості складає різні од. виміру ({p2})", p1=e[3], p2=', '.join(sorted(map(str, units))))))

    fc = meta.get("forecast")
    if meta.get("zayavky") is not None:
        from . import payplan
        stats["payplan"] = payplan.write(wb, items, settings, fc["payments"] if fc else None, meta)
    if fc is not None:
        from . import forecast
        stats["forecast"] = forecast.write(wb, fc, settings,
                                           {str(x["code"]): x for x in stock_rows},
                                           sys_today=(meta.get("dates") or {}).get("system"))
    # C2–C4: графік запасу, ціни, «Що змінилося» (знімок стану — для наступного порівняння)
    from . import analytics, readers as _rd
    if fc is not None:
        stats["stock_chart"] = analytics.write_stock(wb, fc, meta, settings)
    if meta.get("zayavky") is not None:
        stats["prices"] = analytics.write_prices(wb, meta.get("price_log"),
                                                 {_rd.norm_code(it.get("code")) for it in items}, meta)
    snap = analytics.snapshot_rows(items, meta.get("price_log"), meta)
    cmp_res, prev = None, None
    if settings.get("compare_previous", {}).get("enabled", True):
        prev, prev_rows = analytics.find_previous(os.path.dirname(out_path), out_path)
        if prev_rows:
            cmp_res = analytics.compare(prev_rows, snap,
                                        settings.get("risk_checks", {}).get("stock_drop_percent", 70))
        analytics.write_changes(wb, cmp_res, prev, meta, settings)
    analytics.write_snapshot(wb, snap)
    meta["changes"] = cmp_res
    meta["changes_prev"] = prev
    stats["changes"] = (cmp_res or {}).get("counts")
    wb.calculation.fullCalcOnLoad = True
    # 1.20.0: у файл — лише попередження, увімкнені для файла (settings.json → problems_visibility)
    from . import problem_info as _pi
    pfile = _pi.filter_visible(problems, settings, "file")
    stats["problems_hidden_file"] = len(problems) - len(pfile)
    _write_problems(wb, pfile, meta, base_font, bold, hdr_fill, center)
    _write_conditions(wb, meta, settings, cols, pfile, stats, base_font, bold)
    # B1: «Огляд» першим листом; B5: службові листи приховано; порядок листів
    meta["_items"] = items
    ov = _write_overview(wb, meta, settings, stats, pfile, cols)
    wanted = [terms.sheet("overview"), terms.sheet("summary"),
              settings["zayavky"].get("payment_plan", {}).get("sheet", terms.sheet("payment_plan")),
              settings.get("purchase_forecast", {}).get("sheet", terms.sheet("purchase_forecast")), analytics.STOCK,
              analytics.PRICES, analytics.CHANGES, terms.sheet("problems")]
    wb._sheets.sort(key=lambda w: (wanted.index(w.title) if w.title in wanted else len(wanted)))
    for name in (settings["zayavky"].get("payment_plan", {}).get("data_sheet", terms.sheet("payments_list")),
                 terms.sheet("conditions")):
        if name in wb.sheetnames and settings.get("hide_service_sheets", True):
            wb[name].sheet_state = "hidden"
    for w in wb.worksheets:
        w.sheet_view.tabSelected = False
    ov.sheet_view.tabSelected = True
    wb.active = 0
    meta.pop("_items", None)

    _i18n.apply_names_workbook(wb)                       # назви профілю в усіх клітинках (страховка для тексту поза _L)
    tmp = out_path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, out_path)
    _write_summary_only(out_path, [k + 1 for k, c_ in enumerate(cols) if _summary_drops(c_, bool(settings.get("summary_keep_prod_date")))])
    stats["item_values"] = item_values
    stats["subtotal_cols"] = [get_column_letter(k + 1) for k in sub_idx]
    stats["first_row"], stats["last_row"] = first_row, last_row
    return stats


def _total_all(it, batches, nb, zagg, settings, problems):
    """«Всього» = залишок + заявки + у виробництві + склад постачальника + у дорозі (лише кг)."""
    from .processor import Problem
    if nb == 1:
        zv = batches[0]["v"]
    elif nb > 1:
        zv = zagg.setdefault(id(it), zayavky.aggregate(batches, settings))
    else:
        zv = {}
    parts = [it.get("ost_qty")] + [zv.get(k) for k in ("qty", "in_production", "supplier_stock", "in_transit",
                                                       "in_transit_sea", "awaiting_eu", "in_transit_eu")]
    nums = [p for p in parts if isinstance(p, (int, float)) and not isinstance(p, bool)]
    if not nums:
        return None
    kg = {u.casefold() for u in settings.get("unit_kg", ["@@UNIT@@", "kg", ""])}
    unit = str(it.get("unit") or "").strip().casefold()
    if nb and unit not in kg:
        problems.append(Problem("UnitNotKg", _L("Зведення"), None, it.get("code"),
                                _L("од. виміру залишку «{p1}», а заявки — у @@UNIT@@: «Всього» не обчислено", p1=it.get('unit'))))
        return None
    return round(sum(nums), 6)


# ---------- B3 / B4: запас у днях і статус позиції ----------
STATUS_STYLE = {  # id статусу -> (заливка, колір шрифту); текст — terms.label("status.<id>")
    "order_now": ("FFC7CE", "9C0006"),
    "order_by": ("FFEB9C", "7F6000"),
    "in_transit": ("DDEBF7", "1F4E78"),
    "ordered": ("DDEBF7", "1F4E78"),
    "enough": ("C6EFCE", "006100"),
}


def stock_thresholds(settings, lead_days=None):
    """(червоний, жовтий) у днях: червоний = повний цикл закупівлі (виготовлення + доставка).

    1.18.0 Ф5: lead_days — цикл постачальника коду (forecast «lead_days»); None — типові lead_times."""
    if lead_days is None:
        lt = settings.get("lead_times", {})
        lead_days = int(lt.get("production_days", 50)) + int(lt.get("transit_days", 60))
    red = int(lead_days)
    return red, red + int(settings.get("stock_status", {}).get("yellow_extra_days", 40))


def code_lead(it, meta):
    """1.18.0 Ф5: {"days", "supplier"} циклу закупівлі коду з «Прогнозу закупівель» або None (типові строки)."""
    return ((meta.get("forecast") or {}).get("lead_days") or {}).get(str(it.get("code")))


def code_thresholds(it, meta, settings):
    """1.18.0 Ф5: (червоний, жовтий) для коду — за строками його постачальника, без постачальника — типові."""
    ld = code_lead(it, meta)
    return stock_thresholds(settings, ld["days"] if ld and ld.get("supplier") else None)


def _stock_days(it, total, meta):
    """«Днів (за середнім, 1.16)»: Всього / (середнє за avg_months × 12 / 365)."""
    avg = (meta.get("avg") or {}).get(str(it.get("code"))) or 0
    if avg <= 0:
        return None
    if total is None:
        total = it.get("ost_qty") if isinstance(it.get("ost_qty"), (int, float)) else 0
    return 0 if total <= 0 else int(round(total / (avg * 12 / 365)))


def _basis(settings):
    return settings.get("purchase_forecast", {}).get("stock_days_basis", "forecast")


def _series(it, meta):
    return ((meta.get("demand") or {}).get("codes") or {}).get(str(it.get("code")), {}).get("series") or []


def _moving(it, meta, settings):
    """Ходова позиція: є середнє списання (1.16.0) або — в режимі forecast — прогноз списання в горизонті > 0."""
    if ((meta.get("avg") or {}).get(str(it.get("code"))) or 0) > 0:
        return True
    return _basis(settings) == "forecast" and any(x > 0 for x in _series(it, meta))


def _stock_info(it, total, meta, settings):
    """«Запасу вистачить, днів» за stock_days_basis -> {"days", "beyond", "legacy", "rate"}.

    forecast — прохід уперед по помісячному прогнозу (engine/demand.py); запасу вистачає довше за горизонт —
    days = днів горизонту, beyond = True. history — як у 1.16.0 (Всього / середнє)."""
    from . import demand
    legacy = _stock_days(it, total, meta)
    avg = (meta.get("avg") or {}).get(str(it.get("code"))) or 0
    if _basis(settings) != "forecast":
        return {"days": legacy, "beyond": False, "legacy": legacy, "rate": avg}
    series = _series(it, meta)
    grp = spec_group(it, meta)
    if grp:
        # 1.18.0 Ф6: level=spec — дні за траєкторією групи (склад і прогноз усіх кодів разом, партії — у місяці приходу)
        return {"days": grp["days"], "beyond": grp["beyond"], "legacy": legacy,
                "rate": sum(series) / len(series) if series else 0, "spec": grp}
    if not _moving(it, meta, settings):
        return {"days": None, "beyond": False, "legacy": legacy, "rate": 0}
    # 1.18.0 Ф4: запас = залишок на складі, партії — у місяці приходу (як «Графік запасу»); «Всього» — лише показник
    stock = it.get("ost_qty") if isinstance(it.get("ost_qty"), (int, float)) else 0
    keys = (meta.get("demand") or {}).get("keys") or []
    arr = (((meta.get("demand") or {}).get("codes") or {}).get(str(it.get("code"))) or {}).get("arrivals") or {}
    days, beyond = demand.forward_days(stock, series, meta.get("today"), keys, arr)
    rate = sum(series) / len(series) if series else 0
    return {"days": days, "beyond": beyond, "legacy": legacy, "rate": rate}


def days_text(x):
    """Для показу: «> 169», якщо запасу вистачає довше за горизонт прогнозу."""
    return f"> {x['days']}" if x.get("beyond") else x["days"]


def stock_days_note(settings, meta):
    """Примітка до «Запасу вистачить, днів» — від чого рахуються дні (з тих самих налаштувань)."""
    red, yellow = stock_thresholds(settings)
    if _basis(settings) == "forecast":
        hd = (meta.get("demand") or {}).get("horizon_days") or 0
        head = (_L("На скільки днів вистачить матеріалу: залишок на складі витрачається за ПРОГНОЗОМ "
            "списання по місяцях уперед (метод — «Налаштування» → «Метод прогнозу»; сезонні піки "
            "враховано), а замовлені партії (у дорозі, склад постачальника, виробництво, заявки) "
            "додаються лише в місяці свого приходу — як у «Графіку запасу». Якщо склад "
            "закінчиться до приходу партії — днів мало, навіть коли «Всього» велике. "
            "Рекомендовані (ще не подані) заявки не враховуються. «> ") + str(hd) + _L("» — запасу вистачає довше за горизонт прогнозу."))
    else:
        head = (_L("На скільки днів вистачить матеріалу = «Всього» (склад + усе замовлене) / середнє "
            "денне списання за останні місяці (як у 1.16.0)."))
    ext = int(settings.get("stock_status", {}).get("yellow_extra_days", 40))
    return (head + _L(" Червоне — менше повного циклу закупівлі (виготовлення + доставка: нова заявка вже "
            "не встигне). Жовте — менше циклу + {ext} дн.: час замовляти. Пороги — за строками "
            "постачальника коду (остання заявка); без постачальника — типові {red} / {yellow} "
            "дн. Порожньо — списань не було й не очікується. У режимі «Рівень прогнозу = "
            "специфікація» код з кількох однакових за товщиною × шириною показує дні й статус "
            "групи в цілому.", ext=ext, red=red, yellow=yellow))


def _fc_by_code(meta):
    if "_fc_by_code" not in meta:
        m = {}
        for row in (meta.get("forecast") or {}).get("rows", []):
            k = str(row["code"])
            if k not in m or row["order_date"] < m[k]["order_date"]:
                m[k] = row
        meta["_fc_by_code"] = m
    return meta["_fc_by_code"]


def spec_group(it, meta):
    """1.18.0 Ф6: група специфікації коду (level=spec, ≥ 2 кодів) з «Прогнозу закупівель» або None."""
    return ((meta.get("forecast") or {}).get("spec_groups") or {}).get(str(it.get("code")))


def _status(it, meta, settings):
    """-> (текст, заливка, колір) або None. Пріоритет: замовити зараз → замовити до → в дорозі → замовлено →
    достатньо (є списання, дефіциту в горизонті немає)."""
    today = meta.get("today")
    days = int(settings["zayavky"].get("payment_plan", {}).get("default_days", 7))
    row = _fc_by_code(meta).get(str(it.get("code")))
    grp = spec_group(it, meta)
    if grp and grp.get("first") and today is not None:
        # 1.18.0 Ф6: level=spec — рекомендація групи стосується всіх її кодів (код з нульовою часткою чи без списань
        # теж «замовити»: заявка оформлюється на специфікацію в цілому)
        import datetime as _dt
        od = grp["first"]["order_date"]
        if row is None or row["order_date"] > od:
            if od <= today + _dt.timedelta(days=days):
                return (terms.label("status.order_now_spec"),) + STATUS_STYLE["order_now"]
            return (terms.label("status.order_by_spec", date=od.strftime(_i18n.strf_date(with_year=False))),) + STATUS_STYLE["order_by"]
    if row is not None and today is not None:
        import datetime as _dt
        if row["order_date"] <= today + _dt.timedelta(days=days):
            return (terms.label("status.order_now"),) + STATUS_STYLE["order_now"]
        return (terms.label("status.order_by_date", date=row['order_date'].strftime(_i18n.strf_date(with_year=False))),) + STATUS_STYLE["order_by"]
    states = {b.get("state") for b in (it.get("batches") or []) if (b.get("qty") or 0) > 0}
    if any(terms.is_transit(s_) for s_ in states):
        return (terms.label("status.in_transit"),) + STATUS_STYLE["in_transit"]
    if states:
        return (terms.label("status.ordered"),) + STATUS_STYLE["ordered"]
    if _moving(it, meta, settings):
        return (terms.label("status.enough"),) + STATUS_STYLE["enough"]
    return None


def _stock_row(it, total, info, meta, settings):
    st = _status(it, meta, settings)
    red, yellow = code_thresholds(it, meta, settings)
    ld = code_lead(it, meta) or {}
    return {"r": None, "red": red, "yellow": yellow, "supplier": ld.get("supplier"), "code": it.get("code"), "name": it.get("name"), "group": it.get("group"),
            "total": total if total is not None else it.get("ost_qty"),
            "avg": info["rate"], "days": info["days"], "beyond": info["beyond"], "legacy": info["legacy"],
            "status": st}


def spike_rows(settings):
    """1.18.0 Ф8: рядок «Умови_обробки» про перевірку різкого росту списання (з тих самих risk_checks, що й перевірка)."""
    cfg = settings.get("risk_checks", {})
    pct = float(cfg.get("consumption_spike_percent", 150))
    n = int(cfg.get("consumption_compare_months", 3))
    return [(_L("Різкий ріст списання (ConsumptionSpike)"),
             _L("останній повний місяць проти середнього {n} повних місяців перед ним (місяць без "
            "списань = 0), поріг +{pct:g}% (≥ {p1:g}×); поточний неповний місяць — за темпом "
            "(факт / днів минуло × днів у місяці) з тим самим порогом, перевірка — від {p2} дн. "
            "місяця", n=n, pct=pct, p1=1 + pct / 100, p2=int(cfg.get('consumption_pace_min_days', 7))))]


def writeoff_rows(meta):
    """1.18.0 Ф1: рядки «Умови_обробки» про якість історії списань (з тих самих даних, що й проблеми)."""
    wc = meta.get("writeoff_coverage")
    if not wc:
        return []
    if wc.get("last") is None:
        cov = _L("дат операцій немає — покриття не визначено")
    elif wc["complete"]:
        cov = (_L("до {p1:%d.%m.%Y}; останній повний місяць ({p2}) вивантажено повністю (допуск {p3} дн.)", p1=wc['last'], p2=wc['full_month'], p3=wc['tolerance']))
    else:
        cov = (_L("до {p1:%d.%m.%Y} — НЕПОВНО: {p2} (кінець місяця {p3:%d.%m.%Y}, допуск {p4} дн.). "
            "Місяць з розрахунку не виключено — середнє й прогноз можуть бути заниженими "
            "(PartialWriteoffMonth)", p1=wc['last'], p2=', '.join(wc['partial']), p3=wc['full_end'], p4=wc['tolerance']))
    return [(_L("Покриття «Списано»"), cov),
            (_L("Від'ємні місяці списання"), _L("{p1} — у колонках місяців показано як є, у прогноз узято 0 (NegativeWriteoff)", p1=wc['negative']))]


def _release_date(version):
    from .history import HISTORY
    d = next((d for v, d, _ in HISTORY if v == version), "")
    return f"{d[8:10]}.{d[5:7]}.{d[0:4]}" if d else "—"


def _problem_key(kind, source, row, code, text):
    return (str(kind or ""), str(source or ""), str(code or ""), str(text or "").strip())


def _prev_problem_keys(prev_path):
    """Ключі зауважень попереднього звіту (лист «Проблеми»: Джерело, Код ТМЦ, Деталі, Код). None — звіту немає."""
    if not prev_path or not os.path.isfile(prev_path):
        return None
    try:
        from openpyxl import load_workbook
        wb = load_workbook(prev_path, read_only=True, data_only=True)
        try:
            pws = terms.get_sheet(wb, "problems")
            if pws is None:
                return set()
            rows = list(pws.iter_rows(values_only=True))
        finally:
            wb.close()
    except Exception:  # noqa: BLE001
        return None
    head = [str(v or "") for v in rows[0]] if rows else []
    # колонки попереднього звіту — за ідентифікаторами (назва в будь-якій мові каталогів)
    ix = {}
    for cid in ("source", "row", "tmc", "details", "code"):
        al = {terms.norm(x) for x in terms.labels("problems.col." + cid)}
        pos = next((i_ for i_, h_ in enumerate(head) if terms.norm(h_) in al), None)
        if pos is not None:
            ix[cid] = pos
    if "code" not in ix:
        return set()
    g = lambda r, n: r[ix[n]] if n in ix and ix[n] < len(r) else None
    return {_problem_key(g(r, "code"), g(r, "source"), g(r, "row"), g(r, "tmc"), g(r, "details"))
            for r in rows[1:]}


def _write_problems(wb, problems, meta, base_font, bold, hdr_fill, center):
    """B2: «Важливість» і «Що зробити» простими словами; сортування — спершу критичні."""
    from . import problem_info as pi
    ws = wb.create_sheet(terms.sheet("problems"))
    L = terms.label
    head = [_L("Важливість"), _L("Що сталося"), _L("Що зробити"), L("problems.col.source"), _L("Файл (відкрити)"), _L("Аркуш"),
            L("problems.col.row"), _L("Поле"), _L("Клітинка"), L("problems.col.tmc"), L("problems.col.details"),
            L("problems.col.code"), _L("Перейти"), _L("Нове")]
    ws.append(head)
    for k in range(1, len(head) + 1):
        c = ws.cell(1, k)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, BORDER
    fills = {1: "FFC7CE", 2: "FFEB9C", 3: "F2F2F2"}
    prev_keys = _prev_problem_keys(meta.get("changes_prev"))   # 1.32.0: «Нове» — немає в попередньому звіті
    order = sorted(range(len(problems)), key=lambda i: (pi.level(problems[i].kind), problems[i].kind, i))
    for i in order:
        p = problems[i]
        lv = pi.level(p.kind)
        source = next((item for item in meta.get("sources", {}).values() if item["label"] == p.source), None)
        field_label, cell_ref = "", ""
        if source and p.field:
            labels = source.get("labels", {}).get(p.field, ())
            field_label = " / ".join(str(part) for part in labels if part)
            col = source.get("colmap", {}).get(p.field)
            if p.row and col is not None:
                cell_ref = f"{get_column_letter(col + 1)}{p.row}"
        filename = os.path.basename(source["path"]) if source else ""
        ws.append([pi.LEVELS[lv], PROBLEM_TITLES.get(p.kind, p.kind),
                   f"{pi.action(p.kind)}\n{pi.continuation(p.kind)}", p.source, filename,
                   source["sheet"] if source else "", p.row, field_label, cell_ref, p.code or None, p.text, p.kind])
        r = ws.max_row
        for c in ws[r]:
            c.font = base_font
            c.alignment = Alignment(vertical="top", wrap_text=c.column in (2, 3, 8, 11))
        ws.cell(r, 1).fill = PatternFill("solid", start_color=fills[lv])
        ws.cell(r, 1).font = Font(name=FONT, size=9, bold=True)
        if source and filename:
            ws.cell(r, 5).hyperlink = Path(source["path"]).resolve().as_uri()
            ws.cell(r, 5).style = "Hyperlink"
            # 1.32.0: «Перейти» — одразу на клітинку (рядок) у вхідному файлі
            go = ws.cell(r, 13, f"→ {cell_ref or (_L("рядок ") + str(p.row) if p.row else _L("файл"))}")
            target = str(Path(source["path"]).resolve())
            if p.row and source.get("sheet"):
                target += f"#'{source['sheet']}'!{cell_ref or 'A' + str(p.row)}"
            go.hyperlink = target
            go.style = "Hyperlink"
        if prev_keys is not None:
            ws.cell(r, 14, _L("так") if _problem_key(p.kind, p.source, p.row, p.code, p.text) not in prev_keys else "")
            ws.cell(r, 14).font = Font(name=FONT, size=9, bold=True, color="9C0006")
    for k, w in enumerate([15, 34, 60, 20, 34, 20, 10, 32, 12, 14, 80, 24, 14, 8], 1):
        ws.column_dimensions[get_column_letter(k)].width = w
    ws.freeze_panes = "E2"
    if problems:
        ws.auto_filter.ref = f"A1:N{len(problems) + 1}"
    from . import notes
    notes.put(ws["A1"], _L("🔴 Критично — впливає на суми або кількості у звіті, виправте першими. 🟡 Перевірити "
            "— можлива помилка в даних або потрібна дія. ⚪ Інфо — програма лише повідомляє, що "
            "зробила. Фільтр у заголовку: залиште лише 🔴."))
    notes.put(ws["C1"], _L("Конкретна дія, яку треба зробити, щоб проблема зникла з наступного звіту."))
    notes.put(ws["E1"], _L("Натисніть назву файла, щоб відкрити джерело. Номер рядка й клітинка допоможуть "
            "знайти дані."))
    notes.put(ws["L1"], _L("Службовий код проблеми (для фільтра й підтримки)."))
    ws.column_dimensions["L"].hidden = True     # 1.31.0: коди — для журналу й підтримки, не для читання
    notes.put(ws["M1"], _L("Перехід на рядок / клітинку у вхідному файлі (файл відкриється в Excel)."))
    notes.put(ws["N1"], _L("«так» — зауваження з'явилося після попереднього звіту в цій папці. Фільтр у "
            "заголовку: «так» — лише нові.") if prev_keys is not None else _L("Попереднього звіту не знайдено — усі зауваження нові."))
    _print_setup(ws, _L("Проблеми"), meta, fit_height=0, title_rows="1:1")


def _write_overview(wb, meta, settings, stats, problems, cols):
    """B1: перший лист «Огляд» — що робити сьогодні: головні цифри, найближчі оплати, найменший запас, дії."""
    import datetime as _dt
    from . import notes, problem_info as pi
    from .payplan import collect
    ws = wb.create_sheet(terms.sheet("overview"), 0)
    today = meta.get("today") or _dt.date.today()
    k = meta.get("kpi") or {}
    pp = settings["zayavky"].get("payment_plan", {})
    days = int(pp.get("default_days", 7))
    title = Font(name=FONT, size=14, bold=True)
    h2 = Font(name=FONT, size=11, bold=True, color="1F3864")
    base = Font(name=FONT, size=10)
    bold = Font(name=FONT, size=10, bold=True)
    hdr_fill = PatternFill("solid", start_color="D9E1F2")
    link_font = Font(name=FONT, size=10, color="0563C1", underline="single")
    money_fmt = '#,##0" $"'
    ws.cell(1, 1, _L("ОГЛЯД: що робити сьогодні")).font = title
    ws.cell(2, 1, _L("Станом на {today:%d.%m.%Y} — {p1}. Сформовано {p2:%d.%m.%Y %H:%M}. FoilCast {p3}.", today=today, p1=meta.get('today_src') or _L("дата звіту"), p2=meta['started'], p3=meta['version'])).font = \
        Font(name=FONT, size=9, italic=True, color="595959")
    has_z = meta.get("zayavky") is not None
    # 1.18.0 Ф7: звіт по застарілих залишках — рекомендації з датою заявки раніше сьогодні вже прострочені
    from . import freshness as _fr, notes as _notes_ov
    sysd = (meta.get("dates") or {}).get("system") or _fr.system_today()
    gap_days = (sysd - today).days
    if gap_days > int((meta.get("dates") or {}).get("gap", settings.get("report_date", {}).get("max_gap_days", 7))):
        rws = (meta.get("forecast") or {}).get("rows") or []
        past = sum(1 for r_ in rws if r_["order_date"] < sysd)
        base_txt = (_L("Звіт по залишках на ") if terms.kind_of(meta.get("today_src")) == "stock"
                    else _L("Звіт станом на ")) + _L("{today:%d.%m.%Y} ({gap_days} дн. тому): ", today=today, gap_days=gap_days)
        ban = ws.cell(3, 1, base_txt + (_L("рекомендації з датою заявки раніше {sysd:%d.%m.%Y} вже прострочені ({past} з {p1}) — ", sysd=sysd, past=past, p1=len(rws)) if rws else
                                         _L("усі дати розраховано від {today:%d.%m.%Y} — ", today=today))
                      + _L("вивантажте свіжі залишки."))
        ban.font = Font(name=FONT, size=10, bold=True, color="9C0006")
        ban.alignment = Alignment(wrap_text=True, vertical="center")
        for cc in range(1, 9):
            ws.cell(3, cc).fill = PatternFill("solid", start_color="FFC7CE")
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=8)
        ws.row_dimensions[3].height = 32
        _notes_ov.put(ban, _L("Дата звіту — дата залишків ({today:%d.%m.%Y}); системна дата — {sysd:%d.%m.%Y}. "
            "Різниця понад допуск {p1} дн. («Налаштування» → report_date.max_gap_days). Лист "
            "«План оплат» рахує «сьогодні» від системної дати, прогнози закупівель — від дати "
            "звіту.", today=today, sysd=sysd, p1=int(settings.get('report_date', {}).get('max_gap_days', 7))))

    # --- Головні цифри (плитки) ---
    from .analytics import money_text as _mt
    fc_on = bool(settings.get("purchase_forecast", {}).get("enabled", True))
    multi_cur = any(set(k.get(x) or {}) - {"USD"} for x in ("overdue_by_cur", "soon_by_cur", "overpaid_by_cur")) \
        or bool(zayavky.currency_split(meta))

    def _mv(key, by_key):
        """1.20.0: кілька валют — текст «7 500 $ · 1 200 €», інакше число в $ (як раніше)."""
        if not has_z:
            return None
        return _mt(k.get(by_key) or {}, default=settings["zayavky"].get("currency_default", "USD")) \
            if multi_cur else k.get(key)

    def _mkt(by_key):
        """1.22.0: націнка посередник (компанія - посередник) на ті самі платежі."""
        return _mt(k.get(by_key) or {}, default=settings["zayavky"].get("currency_default", "USD"))

    # 1.32.0: 4 картки — «До оплати N днів», «Прострочено», «У дорозі», «Склад постачальника»
    from . import terms as T_
    mk_on = bool((meta.get("markup") or {}).get("enabled"))
    tr_n = tr_q = st_n = st_q = 0
    for it_ in meta.get("_items") or []:
        for b_ in it_.get("batches") or []:
            q_ = b_.get("qty") or 0
            if b_.get("state") in (T_.S_SEA, T_.S_AWAIT, T_.S_EU):
                tr_n += 1
                tr_q += q_
            elif b_.get("state") == T_.S_SUPPLIER:
                st_n += 1
                st_q += q_
    qtxt = lambda q: _L("{q:,.0f} @@UNIT@@", q=q).replace(*_i18n.thousands_sep())
    tiles = [
        (_L("{T__DUE} {days} днів (@@INT_SUPPLIER@@)", T__DUE=T_.DUE, days=days) if mk_on
         else _L("{T__DUE} {days} днів", T__DUE=T_.DUE, days=days), _mv("soon_sum", "soon_by_cur"),
         _L("платежів: {p1} · + націнка {p2}", p1=k.get('soon_n', 0), p2=_mkt('soon_mk_by_cur')) if mk_on
         else _L("платежів: {p1}", p1=k.get('soon_n', 0)),
         T_.C_WARN if k.get("soon_sum") else T_.C_OK, _ref("payment_plan"),
         _L("Сума оплат із плановою датою від сьогодні до {days} днів уперед.", days=days)),
        (_L("{T__OVERDUE} (@@INT_SUPPLIER@@)", T__OVERDUE=T_.OVERDUE) if mk_on else T_.OVERDUE, _mv("overdue_sum", "overdue_by_cur"),
         _L("платежів: {p1} · + націнка {p2}", p1=k.get('overdue_n', 0), p2=_mkt('overdue_mk_by_cur')) if mk_on
         else _L("платежів: {p1}", p1=k.get('overdue_n', 0)),
         T_.C_ERROR if k.get("overdue_sum") else T_.C_OK, _ref("payment_plan"),
         _L("Сума неоплачених частин, дата яких уже минула. Ці гроші треба платити зараз.")),
        (T_.ST_TRANSIT, qtxt(tr_q) if has_z else None, _L("партій: {tr_n} (пливе + чекає транспорту + їде Європою)", tr_n=tr_n),
         "DDEBF7" if tr_n else T_.C_OK, _ref("summary"),
         _L("Партії, за які сплачено 2-гу частину: контейнер пливе або фура їде Європою.")),
        (T_.ST_SUPPLIER, qtxt(st_q) if has_z else None, _L("партій: {st_n} (готово, 2-га частина не сплачена)", st_n=st_n),
         T_.C_WARN if st_n else T_.C_OK, _ref("summary"),
         _L("Виготовлено (дата виготовлення настала), але 2-гу частину ще не сплатили — партія "
            "чекає на складі постачальника.")),
    ]
    if not has_z:
        # 4.0: режим «лише залишки і списання»: замість порожніх плиток оплат — головні цифри по складу й прогнозу
        n_items = len(meta.get("_items") or [])
        total_kg = sum((it_.get("ost_qty") or 0) for it_ in (meta.get("_items") or [])
                       if isinstance(it_.get("ost_qty"), (int, float)))
        num = lambda v_: isinstance(v_, (int, float)) and not isinstance(v_, bool)         # нечислове значення (текст) не рахуємо
        with_stock = sum(1 for it_ in (meta.get("_items") or []) if num(it_.get("ost_qty")) and it_["ost_qty"] > 0)
        tiles = [
            (_L("Замовити зараз"), k.get("order_now", 0) if fc_on else None,
             (_L("з них запізно: {p1}", p1=k.get('order_late', 0)) if k.get("order_late") else _L("рекомендації — «Прогноз закупівель»")),
             T_.C_ERROR if k.get("order_late") else (T_.C_WARN if k.get("order_now") else T_.C_OK), _ref("purchase_forecast"),
             _L("Скільки заявок постачальнику рекомендує подати прогноз найближчим часом, щоб "
            "матеріал не закінчився.")),
            (_L("Під загрозою дефіциту"), k.get("deficit", 0) if fc_on else None, _L("див. «Прогноз закупівель»"),
             T_.C_WARN if k.get("deficit") else T_.C_OK, _ref("purchase_forecast"),
             _L("Скільки матеріалів, за прогнозом, опустяться нижче страхового запасу в межах горизонту.")),
            (_L("Позицій у звіті"), n_items, _L("із залишком: {with_stock}", with_stock=with_stock), T_.C_OK, _ref("summary"),
             _L("Скільки позицій потрапило у «Зведення».")),
            (_L("Залишок, @@UNIT@@"), _i18n.fmt_number(total_kg, 0), _L("усі склади, сума по позиціях"), T_.C_OK, _ref("summary"),
             _L("Сума залишків за всіма позиціями звіту (@@UNIT@@).")),
        ]
    for i, (cap, val, sub, fill, link, help_text) in enumerate(tiles):
        c0 = 1 + i * 2
        for rr in (4, 5, 6):
            for cc in (c0, c0 + 1):
                ws.cell(rr, cc).fill = PatternFill("solid", start_color=fill)
                ws.cell(rr, cc).border = BORDER
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 1)
        ws.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 1)
        ws.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + 1)
        a = ws.cell(4, c0, cap)
        a.font, a.alignment = bold, Alignment(horizontal="center", wrap_text=True)
        notes.put(a, help_text)
        v = ws.cell(5, c0, val if val is not None else "—")
        v.font = Font(name=FONT, size=20, bold=True)
        v.alignment = Alignment(horizontal="center", vertical="center")
        if has_z and i < 2 and val is not None and not multi_cur:
            v.number_format = money_fmt
        elif has_z and i < 2 and multi_cur:
            v.font = Font(name=FONT, size=14 if len(str(val)) < 22 else 11, bold=True)
            v.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        s_ = ws.cell(6, c0, sub if val is not None else (_L("прогноз вимкнено") if not has_z else _L("файл заявок не вибрано")))
        s_.font, s_.alignment = Font(name=FONT, size=9, color="595959"), Alignment(horizontal="center")
        _link(s_, link)
    ws.row_dimensions[5].height = 34
    if k.get("overpaid"):
        ws.cell(7, 1, _L("Переплата / до повернення: {p1}", p1=_mt(k.get('overpaid_by_cur') or {'USD': k['overpaid']}))).font = \
            Font(name=FONT, size=10, bold=True, color="9C0006")

    ch = meta.get("changes")
    if meta.get("changes_prev") is not None and ch:
        cn = ch["counts"]
        c = ws.cell(8, 1, _L("З попереднього звіту: нових заявок {p1} · оплачено частин {p2} на {p3} · прийшло "
            "{p4} · змінився стан {p5}", p1=cn['new'], p2=cn['paid'], p3=_mt(cn.get('paid_by_cur') or {'USD': cn['paid_sum']}), p4=cn['arrived'], p5=cn['state'])
                          + (_L(" · змінився % націнки: {p1}", p1=cn['markup']) if cn.get("markup") else "")
                          + _L(" — деталі «Що змінилося»"))
        c.font = link_font
        _link(c, _ref("changes"))
        ws.merge_cells(start_row=8, start_column=1, end_row=8, end_column=8)

    # --- 1.32.0: топ-5 дій на тиждень з посиланнями на рядки «Зведення» ---
    r = 9
    ws.cell(r, 1, _L("ТОП-5 ДІЙ НА ТИЖДЕНЬ")).font = h2
    notes.put(ws.cell(r, 1), _L("Найближчі оплати (прострочені й до 7 днів) і заявки, які треба подати. Натисніть "
            "рядок — перехід до позиції на листі «Зведення»."))
    top5 = week_actions(meta, settings, today)
    if not top5:
        r += 1
        ws.cell(r, 1, _L("На цьому тижні оплат і заявок немає") if has_z else _L("На цьому тижні заявок немає")).font = base
    for text, loc, late in top5:
        r += 1
        c = ws.cell(r, 1, text)
        c.font = Font(name=FONT, size=10, color="9C0006" if late else "0563C1", underline="single", bold=late)
        if loc:
            _link(c, loc)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    r += 1
    # --- Що потребує дії ---
    ws.cell(r, 1, _L("ЩО ПОТРЕБУЄ ДІЇ")).font = h2
    sev = pi.counts(problems)
    kinds = {}
    for p in problems:
        kinds[p.kind] = kinds.get(p.kind, 0) + 1
    actions = []
    if has_z and k.get("overdue_n"):
        actions.append((_L("Оплатити протерміновані платежі: {p1} на {p2}", p1=k['overdue_n'], p2=_mt(k.get('overdue_by_cur') or {'USD': k['overdue_sum']})),
                        _ref("payment_plan")))
    if has_z and k.get("soon_n"):
        actions.append((_L("Підготувати оплати на {days} днів: {p1} на {p2}", days=days, p1=k['soon_n'], p2=_mt(k.get('soon_by_cur') or {'USD': k['soon_sum']})),
                        _ref("payment_plan")))
    if k.get("order_now"):
        actions.append((_L("Подати заявки постачальнику: {p1}", p1=k['order_now'])
                        + (_L(" (з них запізно — {p1})", p1=k['order_late']) if k.get("order_late") else ""),
                        _ref("purchase_forecast")))
    wc = meta.get("writeoff_coverage") or {}
    if wc.get("complete") is False:
        actions.append((_L("Перевірити повноту «Списано»: дані до {p1:%d.%m.%Y}, неповно — {p2}; прогноз може "
            "бути заниженим", p1=wc['last'], p2=', '.join(wc['partial'])), _ref("problems")))
    if kinds.get("NegativeWriteoff"):
        actions.append((_L("Перевірити від'ємне списання (сторно) за місяць: {p1}", p1=kinds['NegativeWriteoff']),
                        _ref("problems")))
    if kinds.get("ZMaybeArrived"):
        actions.append((_L("Перевірити, чи прийшли партії «У дорозі» (можливо, забули «Прихід»): {p1}", p1=kinds['ZMaybeArrived']),
                        _ref("problems")))
    if k.get("overpaid"):
        actions.append((_L("Узгодити повернення переплати: {p1}", p1=_mt(k.get('overpaid_by_cur') or {'USD': k['overpaid']})),
                        _ref("payment_plan")))
    if kinds.get("StaleFiles"):
        actions.insert(0, (_L("УВАГА: дати вхідних файлів розходяться — вивантажте свіжі файли на одну дату ({p1} "
            "зауваж.)", p1=kinds['StaleFiles']), _ref("problems")))
    if sev[1]:
        actions.append((_L("Виправити критичні проблеми в даних: {p1}", p1=sev[1]), _ref("problems")))
    if sev[2]:
        actions.append((_L("Переглянути зауваження в даних: {p1}", p1=sev[2]), _ref("problems")))
    if not actions:
        actions.append((_L("Дій не потрібно — усе в порядку"), None))
    for text, link in actions:
        r += 1
        c = ws.cell(r, 1, "•  " + text.replace(*_i18n.thousands_sep()))
        c.font = link_font if link else base
        if link:
            _link(c, link)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)

    # Індекс якості даних і коротка легенда кольорів
    penalty = sev[1] * 5 + sev[2] * 2 + sev[3]
    quality = max(0, 100 - penalty)
    quality_fill = "C6EFCE" if quality >= 90 else ("FFEB9C" if quality >= 70 else "FFC7CE")
    quality_label = _L("Добре") if quality >= 90 else (_L("Є проблеми") if quality >= 70 else _L("Дані ненадійні"))
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    qc = ws.cell(r, 1, _L("Індекс якості даних: {quality}% — {quality_label}", quality=quality, quality_label=quality_label))
    qc.font = Font(name=FONT, size=10, bold=True)
    qc.fill = PatternFill("solid", start_color=quality_fill)
    qc.alignment = Alignment(horizontal="center")
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    lc = ws.cell(r, 1, _L("Легенда: 🔴 критично / впливає на суми — 🟡 перевірити / можлива помилка — 🟢 все в порядку"))
    lc.font = Font(name=FONT, size=9, italic=True, color="595959")
    lc.alignment = Alignment(wrap_text=True)

    r += 2
    ws.cell(r, 1, _L("ТОП-20 ПРОБЛЕМ")).font = h2
    red, yellow = stock_thresholds(settings)
    top_items = []
    for p in sorted(problems, key=lambda x: (pi.level(x.kind), x.kind)):
        top_items.append(("🔴" if pi.level(p.kind) == 1 else ("🟡" if pi.level(p.kind) == 2 else "⚪"),
                          PROBLEM_TITLES.get(p.kind, p.kind),
                          p.text))
    for drop in ((meta.get("changes") or {}).get("stock_drops") or []):
        top_items.append(("🟡", _L("Різке падіння залишку"),
                          _L("{p1} — {p2}: було {p3:g}, стало {p4:g} (−{p5:.1f}%)", p1=drop[0], p2=drop[1], p3=drop[2], p4=drop[3], p5=drop[4])))
    for x in sorted([x for x in stats.get("stock_rows", []) if x["days"] is not None and not x.get("beyond")],
                    key=lambda x: x["days"])[:10]:
        top_items.append(("🔴" if x["days"] < x.get("red", red) else "🟡", _L("Мало запасу"),
                          _L("{p1} — {p2}: {p3} дн.", p1=x['code'], p2=x['name'], p3=days_text(x))))
    seen = set()
    shown = []
    for severity, title, text in top_items:
        key = (title, text)
        if key in seen:
            continue
        seen.add(key)
        shown.append((severity, title, text))
        if len(shown) >= 20:
            break
    if not shown:
        r += 1
        ws.cell(r, 1, _L("Критичних і попереджувальних проблем не знайдено")).font = base
    for severity, title, text in shown:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws.cell(r, 1, f"{severity} {title}: {text}")
        c.font = base
        c.alignment = Alignment(wrap_text=True)

    # --- Перевірка даних і джерела ---
    r += 2
    ws.cell(r, 1, _L("СТАН ПЕРЕВІРОК І ВХІДНІ ФАЙЛИ")).font = h2
    severity = pi.counts(problems)
    if severity[1]:
        state_text, state_fill = (_L("🔴 КРИТИЧНО: {p1} зауважень можуть вплинути на суми або кількості. Перевірте їх на "
            "аркуші «Проблеми» перед діями за звітом.", p1=severity[1])), "FFC7CE"
    elif severity[2]:
        state_text, state_fill = (_L("🟡 ПЕРЕВІРТЕ: {p1} зауважень. Критичних проблем не знайдено; перегляньте аркуш "
            "«Проблеми».", p1=severity[2])), "FFEB9C"
    else:
        state_text, state_fill = (_L("🟢 Критичних помилок не виявлено. Звірте джерела й дату звіту перед діями."),
                                  "C6EFCE")
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    status_cell = ws.cell(r, 1, state_text)
    status_cell.fill = PatternFill("solid", start_color=state_fill)
    status_cell.font = Font(name=FONT, size=10, bold=True)
    status_cell.alignment = Alignment(wrap_text=True, vertical="center")
    r += 1
    audit_head = [_L("Джерело"), _L("Файл (відкрити)"), _L("Аркуш"), _L("Рядків"), _L("Кодів"), _L("Дані станом на"),
                  _L("Контрольні суми у файлі"), _L("Зауважень")]
    for column, value in enumerate(audit_head, 1):
        cell = ws.cell(r, column, value)
        cell.font, cell.fill, cell.border = bold, hdr_fill, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30
    for sid, source in meta.get("sources", {}).items():
        r += 1
        audit = source.get("audit", {})
        source_issues = [problem for problem in problems if problem.source == source["label"]]
        row_issues = {problem.row for problem in source_issues if problem.row is not None}
        data_date = source.get("data_date")
        date_text = data_date.strftime(_i18n.strf_date()) if data_date else _L("не визначена")
        date_source = source.get("date_source", "")
        modified = source.get("file_mtime")
        modified_text = _L("\nЗмінено: {modified:%d.%m.%Y %H:%M}", modified=modified) if modified else ""
        values = [source["label"], os.path.basename(source["path"]) + modified_text, source["sheet"],
                  audit.get("rows", source.get("rows", 0)), audit.get("codes", 0),
                  f"{date_text}\n{date_source}", "", _L("{p1} ({p2} рядків)", p1=len(source_issues), p2=len(row_issues))]
        for column, value in enumerate(values, 1):
            cell = ws.cell(r, column, value)
            cell.font, cell.border = base, BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(r, 2).hyperlink = Path(source["path"]).resolve().as_uri()
        ws.cell(r, 2).style = "Hyperlink"
        metric_text = []
        for metric in audit.get("metrics", []):
            amount = f"{metric['value']:,.3f}".rstrip("0").rstrip(".").replace(*_i18n.thousands_sep())
            label = f"{metric['title']}: {amount} {metric.get('unit', '')}".strip()
            if metric.get("invalid"):
                label += _L(" (нечислових: {p1})", p1=metric['invalid'])
            metric_text.append(label)
        if audit.get("duplicates"):
            metric_text.append(_L("повторних кодів у довіднику: {p1}", p1=audit['duplicates']))
        ws.cell(r, 7, "\n".join(metric_text) if metric_text else "—")
        ws.cell(r, 7).alignment = Alignment(vertical="top", wrap_text=True)
    # --- Найближчі оплати ---
    if has_z:                                        # без заявок (режим «лише залишки і списання») блоку оплат немає
        r += 2
        ws.cell(r, 1, _L("НАЙБЛИЖЧІ ОПЛАТИ: протерміновані та на {days} днів (перші 10)", days=days)).font = h2
        notes.put(ws.cell(r, 1), _L("Лише реальні заявки. Повний список із вибором періоду й видів оплат — лист «План оплат»."))
        head = [_L("Вид оплати"), _L("Планова дата"), _L("Днів до оплати"), _L("Внутренний код ТМЦ"), _L("Наименование"), _L("Кількість, @@UNIT@@"),
                _L("Сума") if multi_cur else _L("Сума, $"), _L("Стан партії")]
        r += 1
        for kk, t in enumerate(head, 1):
            c = ws.cell(r, kk, t)
            c.font, c.fill, c.border = bold, hdr_fill, BORDER
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        hz = today + _dt.timedelta(days=days)
        pays = [p for p in collect([it for it in meta.get("_items", [])]) if p["plan"] and p["plan"] <= hz] if has_z else []
        if not pays:
            r += 1
            ws.cell(r, 1, _L("Оплат немає") if has_z else _L("Файл «Заявки та оплати» не вибрано")).font = base
        for p in pays[:10]:
            r += 1
            vals = [p["type"], p["plan"], (p["plan"] - today).days, p["code"], p["name"], p["qty"], p["sum"],
                    terms.state_label(p["state"], settings)]
            for kk, v in enumerate(vals, 1):
                c = ws.cell(r, kk, v)
                c.font, c.border = base, BORDER
            ws.cell(r, 2).number_format = _i18n.xl_date()
            ws.cell(r, 6).number_format = "#,##0"
            ws.cell(r, 7).number_format = money_fmt if (p.get("currency") or terms.default_currency()) == "USD" else \
                f'#,##0" {_sym(p.get("currency"))}"'
            if p["plan"] < today:
                for kk in range(1, 9):
                    ws.cell(r, kk).fill = PatternFill("solid", start_color="FFC7CE")
        if len(pays) > 10:
            r += 1
            from .analytics import _by_cur as _bc
            rest = _bc((p.get("currency") or terms.default_currency(), p["sum"]) for p in pays[10:])
            c = ws.cell(r, 1, _L("… ще {p1} платежів на {p2} — див. «План оплат»", p1=len(pays) - 10, p2=_mt(rest)))
            c.font = link_font
            _link(c, _ref("payment_plan"))

    # --- Найменший запас ---
    r += 2
    red, yellow = stock_thresholds(settings)
    ws.cell(r, 1, _L("НАЙМЕНШИЙ ЗАПАС (перші 10 за днями)")).font = h2
    notes.put(ws.cell(r, 1), _L("Позиції зі списанням, відсортовані за «Запасу вистачить, днів». Червоне — менше "
            "повного циклу закупівлі постачальника коду (виготовлення + доставка), жовте — менше "
            "циклу + {p1} дн. Без постачальника — типові {red} / {yellow} дн.", p1=yellow - red, red=red, yellow=yellow))
    head = [_L("Внутренний код ТМЦ"), _L("Наименование"), _L("Всього (склад + замовлено)"),
            _L("Прогноз списання / міс") if _basis(settings) == "forecast" else _L("Сер. списання / міс"),
            _L("Запасу вистачить, днів"), _L("Статус")]
    r += 1
    for kk, t in enumerate(head, 1):
        c = ws.cell(r, kk, t)
        c.font, c.fill, c.border = bold, hdr_fill, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    srows = sorted([x for x in stats.get("stock_rows", []) if x["days"] is not None], key=lambda x: x["days"])
    if not srows:
        r += 1
        ws.cell(r, 1, _L("Немає позицій зі списанням за останні місяці")).font = base
    for x in srows[:10]:
        r += 1
        vals = [x["code"], x["name"], x["total"], round(x["avg"], 3), days_text(x),
                x["status"][0] if x["status"] else ""]
        for kk, v in enumerate(vals, 1):
            c = ws.cell(r, kk, v)
            c.font, c.border = base, BORDER
        ws.cell(r, 3).number_format = "#,##0"
        ws.cell(r, 4).number_format = "#,##0"
        d = ws.cell(r, 5)
        d.alignment = Alignment(horizontal="center")
        if x["beyond"]:
            pass
        elif x["days"] < x.get("red", red):
            d.fill, d.font = PatternFill("solid", start_color="FFC7CE"), Font(name=FONT, size=10, bold=True,
                                                                               color="9C0006")
        elif x["days"] < x.get("yellow", yellow):
            d.fill = PatternFill("solid", start_color="FFEB9C")
        if x["status"]:
            sc = ws.cell(r, 6)
            sc.fill = PatternFill("solid", start_color=x["status"][1])
            sc.font = Font(name=FONT, size=10, bold=True, color=x["status"][2])

    # --- Навігація ---
    r += 2
    ws.cell(r, 1, _L("ЛИСТИ ЗВІТУ")).font = h2
    from . import analytics
    pp_sheet = settings["zayavky"].get("payment_plan", {}).get("sheet", terms.sheet("payment_plan"))
    pf_sheet = settings.get("purchase_forecast", {}).get("sheet", terms.sheet("purchase_forecast"))
    nav = [(terms.sheet("summary"), _L("усі позиції: склад, заявки, оплати, списання")),
           (pp_sheet, _L("що й коли платити, графік по тижнях; готовий до друку")),
           (pf_sheet, _L("коли й скільки замовляти; зведено за товщиною/шириною")),
           (analytics.STOCK, _L("запас по місяцях для обраного матеріалу: коли настане дефіцит")),
           (analytics.PRICES, _L("ціна за @@UNIT@@ у динаміці, середньозважена ціна")),
           (analytics.CHANGES, _L("нові заявки, оплати, приходи, зміна запасу з попереднього звіту")),
           (terms.sheet("problems"), _L("зауваження до даних: спершу критичні"))]
    for name, desc in nav:
        if name not in wb.sheetnames:
            continue
        r += 1
        c = ws.cell(r, 1, name)
        c.font = link_font
        _link(c, f"'{name}'!A1")
        ws.cell(r, 3, desc).font = base
    r += 1
    hidden = [n for n in (settings["zayavky"].get("payment_plan", {}).get("data_sheet", terms.sheet("payments_list")),
                          terms.sheet("conditions")) if n in wb.sheetnames]
    if hidden:
        c = ws.cell(r + 1, 1, _L("Службові листи приховано: ") + ", ".join(f"«{n}»" for n in hidden)
                    + _L(". Показати деталі: правою кнопкою миші на назві будь-якого листа внизу → "
            "«Показати…» (Unhide) → оберіть лист."))
        c.font = Font(name=FONT, size=9, italic=True, color="595959")
        ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=8)
        c.alignment = Alignment(wrap_text=True)
        ws.row_dimensions[r + 1].height = 26
    for kk, w in enumerate([26, 34, 20, 12, 12, 28, 48, 18], 1):
        ws.column_dimensions[get_column_letter(kk)].width = w
    ws.sheet_view.showGridLines = False
    _print_setup(ws, _L("Огляд"), meta, fit_height=0)
    return ws


def week_actions(meta, settings, today, n=5, days=7):
    """1.32.0: [(текст, посилання, прострочено)] — до n дій на тиждень: оплати (прострочені й до days днів) за датою,
    далі рекомендовані заявки. Посилання — на рядок позиції в «Зведенні»."""
    import datetime as _dt
    from .payplan import collect
    from .analytics import money_text
    rows = meta.get("_item_rows") or {}
    out = []
    pays = [p for p in collect(meta.get("_items") or []) if p.get("plan") and p["plan"] <= today + _dt.timedelta(days=days)]
    for p in pays:
        late = p["plan"] < today
        when = _L("прострочено з {p1:%d.%m}", p1=p['plan']) if late else _L("до {p1:%d.%m}", p1=p['plan'])
        grp = f" · {p['group']}" if p.get("group") else ""
        txt = (_L("{p1}Оплатити: {p2} — {p3} {p4} — {p5} {when}{grp}", p1='⚠ ' if late else '', p2=p['type'], p3=p['code'], p4=str(p.get('name') or '')[:40], p5=money_text({p.get('currency') or 'USD': p['sum']}, 2), when=when, grp=grp)
               + (f" · {p['pay_to']}" if p.get("pay_to") and not str(p["pay_to"]).startswith("(") else ""))
        r = rows.get(str(p["code"]))
        out.append((txt, _ref("summary", f"A{r}") if r else _ref("payment_plan"), late))
        if len(out) >= n:
            return out
    for f in ((meta.get("forecast") or {}).get("rows") or []):
        if len(out) >= n:
            break
        if f.get("order_date") and f["order_date"] <= today + _dt.timedelta(days=days):
            r = rows.get(str(f.get("code")))
            late = f["order_date"] < today
            out.append((_L("{p1}Подати заявку: {p2} {p3} — {p4:,.0f} @@UNIT@@ до {p5:%d.%m}", p1='⚠ ' if late else '', p2=f.get('code'), p3=str(f.get('name') or '')[:40], p4=f.get('qty') or 0, p5=f['order_date']).replace(*_i18n.thousands_sep()),
                        _ref("summary", f"A{r}") if r else _ref("purchase_forecast"), late))
    return out


def _link(cell, location):
    """Внутрішнє посилання на лист (Excel: перехід усередині книги, без зовнішнього файла)."""
    from openpyxl.worksheet.hyperlink import Hyperlink
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=location)


def _print_setup(ws, title, meta, fit_height=0, title_rows=None, area=None):
    """B6: альбомна A4, 1 сторінка в ширину, верхній колонтитул із назвою й датою, нумерація сторінок."""
    import datetime as _dt
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.print_options.horizontalCentered = True
    d = (meta.get("today") or _dt.date.today()).strftime(_i18n.strf_date())
    ws.oddHeader.left.text = f"&B{title}"
    ws.oddHeader.right.text = _L("Сформовано {d} · надруковано &D", d=d)
    ws.oddFooter.center.text = _L("Сторінка &P з &N")
    ws.oddFooter.right.text = f"FoilCast {meta.get('version', '')}"
    if title_rows:
        ws.print_title_rows = title_rows
    if area:
        ws.print_area = area


def _write_conditions(wb, meta, settings, cols, problems, stats, base_font, bold):
    ws = wb.create_sheet(terms.sheet("conditions"))
    rows = [
        (_L("Програма"), _L("FoilCast {p1} (реліз {p2})", p1=meta['version'], p2=_release_date(meta['version']))),
        (_L("Сформовано"), meta["started"].strftime(_i18n.strf_date() + " %H:%M:%S")),
        (_L("Файл налаштувань"), meta["settings_path"] or _L("типові (settings.json не використано)")),
        ("", ""),
    ]
    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        if sid not in meta["sources"]:
            continue
        s = meta["sources"][sid]
        hdr = (f"{s['header_row']}" if s["header_rows_count"] == 1
               else f"{s['header_row']}–{s['header_row'] + s['header_rows_count'] - 1}")
        foot = _L("; «Всего строк» у файлі: {p1}", p1=s['footer']) if s.get("footer") is not None else ""
        rows.append((s["label"], _L("{p1} | лист «{p2}» | заголовок: рядок {hdr} | рядків з кодом: {p3}{foot}", p1=os.path.basename(s['path']), p2=s['sheet'], hdr=hdr, p3=s['rows'], foot=foot)))
    rows += [("", ""), (_L("ПРАВИЛА (згенеровано з налаштувань)"), "")]
    rows.append((_L("Ключ зведення"), _L("«Внутренний код ТМЦ» (текст/число нормалізується: 79648 = 79648.0 = '79648')")))
    rows.append((_L("Порядок позицій"),
                 _L("усі коди Довідника; далі коди лише із Залишків / лише зі Списання / лише із Заявок "
            "(позначаються NotInDovidnyk)")
                 + (_L("; ФІЛЬТР: лише позиції із залишком або списанням")
                    if settings.get("only_with_activity") else "")))
    lbl = {k: meta["sources"][k]["label"] for k in meta["sources"]}
    rows.append((_L("Группа ТМЦ"), _L("пріоритет джерел: ") + " → ".join(lbl[s] for s in settings["group_sources"]
                                                               if s in lbl)
                 + _L("; рівні — розділювач «{p1}», макс. {p2} рівнів групування", p1=settings['group_separator'], p2=settings['max_outline_depth'])))
    if settings.get("group_root"):
        rows.append((_L("Верхній рівень групування"),
                     _L("починається після «{p1}» (цей префікс не показується як рівень; група поза ним — "
            "повним шляхом, OutsideRoot)", p1=settings['group_root'])))
    rows.append((_L("Кілька рядків одного коду в Залишках"),
                 _L("склади сумуються: Кол-во і Стоимость (Остаток, Зарезервировано, Свободный остаток); "
            "Цена = Σ Стоимость / Σ Кол-во; дати — найпізніші; підсумовано кодів: {p1}", p1=meta.get('zal_aggregated', 0))))
    rows.append((_L("Наименование"), _L("пріоритет джерел: ") + " → ".join(lbl[s] for s in settings["name_sources"]
                                                                   if s in lbl)))
    for col in cols:
        if isinstance(col["id"], tuple):
            continue
        spec = next((c for c in settings["output_columns"] if c["id"] == col["id"]), {})
        if not spec.get("src"):
            continue
        title = col["top"] + (" / " + col["sub"] if col["sub"] else "")
        rows.append((title, _L("з «{p1}»", p1=lbl.get(spec['src'], spec['src'])) + (_L(", підсумовується в групах") if col["subtotal"] else "")))
    rows.append((_L("Списано по місяцях"),
                 _L("сума «Кол-во» за місяцем «Дата операции»; порожня клітинка — списань не було, 0 — "
            "списання з нульовою кількістю")
                 + (_L("; місяці без списань між першим і останнім також показано")
                    if settings.get("months_continuous") else "")))
    rows.append((_L("Місяці"), ", ".join(meta["month_titles"]) or "—"))
    rows += writeoff_rows(meta)
    rows += spike_rows(settings)
    di = meta.get("dates") or {}
    fd = lambda d: d.strftime(_i18n.strf_date()) if d else "—"
    rows.append((_L("Дата звіту"), _L("{p1} — {p2}. Від неї рахуються стани партій, прогнози дат, «Склад постачальника», "
            "плитки й «Огляд». Лист «План оплат» рахує від TODAY() — дати відкриття файла", p1=fd(meta.get('today')), p2=meta.get('today_src', ''))))
    rows.append((_L("Дати файлів"), _L("залишки {p1}; остання операція списання {p2}; заявки {p3} ({p4}); системна {p5}. "
            "Допуск розбіжності {p6} дн. (StaleFiles)", p1=fd(di.get('stock')), p2=fd(di.get('writeoff')), p3=fd(di.get('zayavky')), p4=di.get('zayavky_why') or '—', p5=fd(di.get('system')), p6=di.get('gap', 7))))
    ex = meta.get("excluded") or {}
    if ex.get("rules") or ex.get("file"):
        rows.append((_L("Шаблон виключень"), ex.get("file") or "—"))
        rows.append((_L("Виключені групи"), "; ".join(f"{g}: {n}" for g, n in ex.get("counts", {}).items())
                     + (_L(" (позицій)") if ex.get("counts") else _L("правила є, позицій під них немає"))
                     + (_L(". Правила: ") + ", ".join(ex.get("rules", [])) if ex.get("rules") else "")))
    if meta.get("forecast") is not None:
        p = meta["forecast"]["params"]
        rows.append((_L("Прогноз закупівель"),
                     _L("середнє списання за {p1}; страховий запас {p2:g} міс.; горизонт {p3} міс.; від "
            "заявки до приходу {p4} дн.; ціна/@@UNIT@@ — з останньої заявки коду; рекомендованих "
            "заявок: {p5}", p1=', '.join(meta['forecast']['avg_months']), p2=p['safety_months'], p3=p['horizon_months'], p4=p['production_days'] + p['transit_days'], p5=len(meta['forecast']['rows']))))
        rows.append((_L("Прогноз списання (метод)"), meta["forecast"].get("demand_text") or "—"))
        # 1.17.0 етап 4: ті самі рядки, що й у параметрах листа «Прогноз закупівель» (demand.describe_rows — SSOT)
        from . import demand as _dm
        rows += [(_L("Прогноз: {a}", a=a), b) for a, b in _dm.describe_rows(meta["forecast"]["demand"], settings)]
        rows += _dm.backtest_rows(meta["forecast"].get("backtest"), settings["month_names"])
        rows.append((_L("Запасу вистачить, днів"), stock_days_note(settings, meta)))
    if meta.get("zayavky") is not None:
        z = meta["zayavky"]
        rows += zayavky.describe(settings, lbl, z["today"], z["today_src"])
    else:
        rows.append((_L("Режим"), _L("лише залишки і списання: заявки й оплати не використовуються (блок заявок не формувався)")))
    rows.append((_L("Підсумки груп"),
                 _L("формули SUBTOTAL(9; …) — Excel обчислює при відкритті")
                 if settings.get("subtotals") == "formulas" else _L("числа, обчислені програмою")))
    rows += [("", ""), (_L("РЕЗУЛЬТАТ"), ""), (_L("Позицій"), stats["items"]), (_L("Вузлів груп"), stats["groups"])]
    if meta.get("zayavky") is not None:
        z = meta["zayavky"]
        rows.append((_L("Партій"), _L("{p1} для {p2} кодів; кодів із кількома партіями: {p3} (рядків партій під позиціями: "
            "{p4})", p1=z['batches'], p2=z['codes'], p3=z['multi'], p4=stats.get('batches', 0))))
        if stats.get("payplan"):
            rows.append((_L("Відкритих платежів"), _L("{p1} (без планової дати: {p2})", p1=stats['payplan']['payments'], p2=stats['payplan']['no_date'])))
    for sid, (total, bad) in meta["mismatch"].items():
        if sid not in lbl:
            continue   # 1.21.0: джерела немає в профілі (лаки — без Залишків / Списано)
        rows.append((_L("Збіг назв за кодом: {p1} ↔ Довідник", p1=lbl[sid]),
                     _L("{p1} з {total}", p1=total - bad, total=total) if total else _L("немає спільних кодів з назвою")))
    counts = {}
    for p in problems:
        counts[p.kind] = counts.get(p.kind, 0) + 1
    for k, v in sorted(counts.items()):
        rows.append((_L("Проблеми: {k}", k=k), f"{v} — {PROBLEM_TITLES.get(k, '')}"))
    # 0.8.0 (фаза 7): що може не працювати без Excel (LibreOffice / WPS) і де копії HTML / CSV
    from . import compat as _compat, exports as _exports
    rows.append((_L("Відкриття без Excel"), _compat.conditions_note(_compat.workbook_features(wb), _exports.settings_formats(settings))))
    if meta["warnings"]:
        rows += [("", ""), (_L("ПОПЕРЕДЖЕННЯ"), "")]
        rows += [("", w) for w in meta["warnings"]]
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows():
        for c in row:
            c.font = base_font
            c.alignment = Alignment(wrap_text=True, vertical="top")
        if row[0].value and str(row[0].value).isupper():
            row[0].font = bold
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 130
