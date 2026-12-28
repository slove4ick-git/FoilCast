"""Шаблони вхідних даних (фаза 4): експорт у CSV / XLSX / ODS / JSON мовою uk / en / zh-CN.

Шаблон = порожні таблиці або таблиці з СИНТЕТИЧНИМИ прикладами (коди EX-…), опис полів і короткий «Як заповнювати».
Заголовки — вибраною мовою (програма розпізнає всі три мови одночасно), назви аркушів/ключів — id сутностей (items, stock,
consumption, orders). Експорт ніколи не перезаписує наявні файли й не змінює вхідні дані користувача.

Безпека даних: приклади мають коди з префіксом EX-; якщо вони лишилися у даних, імпорт показує критичне попередження
(`ImportExampleData`), щоб приклад не потрапив у реальний звіт."""
import datetime as dt
import json
import os

from . import export, fieldlabels as FL, records as R, schema
from foilcast.i18n import _L

D = dt.datetime
EXAMPLE_CODES = schema.EXAMPLE_CODES
FORMATS = ("csv", "xlsx", "ods", "json")
CSV_DEFAULTS = {"uk": {"delimiter": ";", "decimal": ","}, "en": {"delimiter": ",", "decimal": "."},
                "zh-CN": {"delimiter": ",", "decimal": "."}}
FILE_STEM = {e.id: e.id for e in schema.ENTITIES.values()}


class TemplateError(ValueError):
    pass


def entity_ids(include_orders=True):
    return [e for e in schema.ENTITIES if include_orders or e != "orders"]


# ------------------------------------------------------------------------------------------------ синтетичний приклад
def sample_dataset(lang="en"):
    """Невеликий СИНТЕТИЧНИЙ набір (фольга, папір) для прикладів: на ньому звіт будується без помилок формату."""
    lang = FL.normalize_lang(lang)
    s = lambda k: FL.sample(k, lang)
    foil, paper, wh = s("group.foil"), s("group.paper"), s("warehouse.main")
    n1, n2, n3 = s("name.1"), s("name.2"), s("name.3")
    items = [R.Item("EX-001", n1, foil, 6.5, "USD", 27, 20), R.Item("EX-002", n2, foil, 5.5, "USD", 34, 6),
             R.Item("EX-003", n3, paper, 1.2, "USD", 60, 10)]
    asof = D(2026, 11, 30)
    stock = [R.StockRow("EX-001", 1200.5, n1, foil, D(2026, 11, 10), D(2026, 11, 3), "kg", 5.2, 6242.6, 0, 0, 1200.5, 6242.6, asof, wh),
             R.StockRow("EX-002", 800.0, n2, foil, D(2026, 11, 24), D(2026, 10, 27), "kg", 4.8, 3840.0, 100.0, 480.0, 700.0, 3360.0, asof, wh),
             R.StockRow("EX-003", 350.0, n3, paper, D(2026, 11, 20), D(2026, 10, 1), "kg", 1.1, 385.0, 0, 0, 350.0, 385.0, asof, wh)]
    cons = []
    for code, name, grp, rows in (
            ("EX-001", n1, foil, ((2026, 8, 14, 380), (2026, 9, 12, 410), (2026, 10, 9, 395), (2026, 11, 28, 405))),
            ("EX-002", n2, foil, ((2026, 8, 20, 250), (2026, 9, 18, 270), (2026, 10, 15, 260), (2026, 11, 27, 265))),
            ("EX-003", n3, paper, ((2026, 9, 5, 90), (2026, 10, 7, 110), (2026, 11, 26, 100)))):
        for y, m, d, q in rows:
            cons.append(R.ConsumptionRow(code, D(y, m, d), float(q), name, grp))
    sup = s("supplier.1")
    orders = [
        R.Order("EX-001", D(2026, 10, 2), n1, 2000.0, None, 10000.0, 8000.0, "USD", "kg", sup, 2000.0, D(2026, 10, 5), 6000.0, None,
                2000.0, None, None, 20.0, 60.0, 20.0, 30, D(2026, 12, 15), D(2027, 2, 10)),
        R.Order("EX-002", D(2026, 8, 1), n2, 1000.0, None, 5000.0, 1000.0, "USD", "kg", sup, 1000.0, D(2026, 8, 5), 3000.0, D(2026, 9, 10),
                1000.0, D(2026, 12, 20), None, 20.0, 60.0, 20.0, 30, D(2026, 9, 5), D(2026, 12, 15), None, D(2026, 12, 5))]
    return R.Dataset(items=items, stock=stock, consumption=cons, orders=orders, as_of=asof)


def blank_dataset():
    return R.Dataset()


# ------------------------------------------------------------------------------------------------ опис полів
def _allowed(typ, lang):
    key = {"currency": "currency", "unit": "unit", "date": "date", "flag": "flag", "number": "number", "qty": "number",
           "price": "number", "money": "number", "int": "number", "percent": "percent", "code": "code"}.get(typ)
    return FL.doc(f"allowed.{key}", lang) if key else ""


def _fmt_example(v):
    if v is None:
        return ""
    if isinstance(v, D):
        return v.strftime("%Y-%m-%d")
    return str(v)


def field_table(lang, entities, ds=None):
    """-> (шапка, рядки) для листа/файла «Опис полів»."""
    lang = FL.normalize_lang(lang)
    head = [FL.doc(k, lang) for k in ("col.entity", "col.column", "col.field", "col.required", "col.type", "col.example",
                                      "col.allowed", "col.description")]
    ds = ds or sample_dataset(lang)
    rows = []
    for eid in entities:
        ent = schema.ENTITIES[eid]
        ex_rows = export.entity_rows(ds, eid)
        for f in ent.fields:
            ex = next((r.get(f.name) for r in ex_rows if r.get(f.name) is not None), None)
            rows.append([FL.entity_title(eid, lang), FL.label(eid, f.name, lang), f.name,
                         FL.doc("yes", lang) if f.required else FL.doc("no", lang), FL.type_text(f.type, lang),
                         _fmt_example(ex), _allowed(f.type, lang), FL.desc(eid, f.name, lang)])
    return head, rows


def readme_lines(lang):
    lang = FL.normalize_lang(lang)
    out = [FL.doc("readme.title", lang)]
    for k in ("readme.1", "readme.2", "readme.3", "readme.4", "readme.5", "readme.6", "readme.note.review"):
        t = FL.doc(k, lang)
        if t:
            out.append(t)
    return out


def table_rows(ds, eid, lang, examples=True):
    """-> (шапка підписів, поля, рядки значень) однієї таблиці; колонки — усі поля схеми (порожні приклади теж залишаються)."""
    ent = schema.ENTITIES[eid]
    fields = [f.name for f in ent.fields]
    head = [FL.label(eid, n, lang) for n in fields]
    rows = [[r.get(n) for n in fields] for r in export.entity_rows(ds, eid)] if examples else []
    return head, fields, rows


def unique_path(path):
    """Шлях, якого ще немає: name.ext -> name_2.ext, name_3.ext … (експорт нічого не перезаписує)."""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(f"{base}_{n}{ext}"):
        n += 1
    return f"{base}_{n}{ext}"


# ------------------------------------------------------------------------------------------------ експорт
def export_template(folder, lang="en", fmt="xlsx", include_orders=True, examples=True, encoding=None, delimiter=None,
                    decimal=None, name=None):
    """Створює шаблон у папці `folder` (створюється, якщо немає). -> список створених файлів (абсолютні шляхи).
    fmt: csv | xlsx | ods | json. csv: за замовчуванням UTF-8 із BOM (Excel відкриває правильно); delimiter/decimal — за мовою
    (uk: «;» і «,»; en/zh-CN: «,» і «.»)."""
    lang = FL.normalize_lang(lang)
    ds = sample_dataset(lang) if examples else blank_dataset()
    stem = name or f"foilcast_template_{lang.replace('-', '_')}"
    return export_dataset(ds, folder, lang, fmt, entity_ids(include_orders), stem, docs=True, encoding=encoding,
                          delimiter=delimiter, decimal=decimal)


def export_dataset(ds, folder, lang="en", fmt="xlsx", entities=None, name="foilcast_data", docs=False, encoding=None,
                   delimiter=None, decimal=None):
    """Дані (Dataset) у файл(и) нейтрального формату з підписами вибраною мовою — для обміну з колегами й постачальниками.
    docs=True додає «Як заповнювати» й «Опис полів» (шаблон); для обміну типово без них. Нічого не перезаписує.
    -> список створених файлів."""
    lang = FL.normalize_lang(lang)
    fmt = str(fmt).lower().lstrip(".")
    if fmt not in FORMATS:
        raise TemplateError(_L("невідомий формат «{fmt}» (є: {p1})", fmt=fmt, p1=', '.join(FORMATS)))
    ents = list(entities or entity_ids(True))
    bad = [e for e in ents if e not in schema.ENTITIES]
    if bad:
        raise TemplateError(_L("невідома сутність: {p1}", p1=', '.join(bad)))
    os.makedirs(folder, exist_ok=True)
    if fmt == "csv":
        return _write_csv(folder, lang, ents, ds, True, encoding, delimiter, decimal, docs)
    if fmt == "json":
        return [_write_json(folder, lang, ents, ds, name, docs)]
    if fmt == "xlsx":
        return [_write_xlsx(folder, lang, ents, ds, True, name, docs)]
    return [_write_ods(folder, lang, ents, ds, True, name, docs)]


def _write_csv(folder, lang, ents, ds, examples, encoding, delimiter, decimal, docs=True):
    import csv
    import io
    dflt = CSV_DEFAULTS[lang]
    delimiter = delimiter or dflt["delimiter"]
    decimal = decimal or dflt["decimal"]
    encoding = encoding or "utf-8-sig"
    if delimiter == decimal:
        raise TemplateError(_L("роздільник полів і десятковий знак не можуть збігатися"))
    paths = []

    def dump(path, head, rows):
        buf = io.StringIO(newline="")
        w = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n")
        w.writerow(head)
        for r in rows:
            w.writerow(r)
        path = unique_path(path)
        try:
            data = buf.getvalue().encode(encoding)
        except (LookupError, UnicodeEncodeError) as exc:
            raise TemplateError(_L("кодування «{encoding}» не підходить для цієї мови: {exc}", encoding=encoding, exc=exc)) from exc
        with open(path, "wb") as fh:
            fh.write(data)
        paths.append(os.path.abspath(path))

    for eid in ents:
        head, fields, rows = table_rows(ds, eid, lang, examples)
        rows = [[export._cell(v, decimal, None) for v in r] for r in rows]
        dump(os.path.join(folder, FILE_STEM[eid] + ".csv"), head, rows)
    if docs:
        head, rows = field_table(lang, ents, ds)
        dump(os.path.join(folder, "fields.csv"), head, rows)
        readme = unique_path(os.path.join(folder, "README.txt"))
        with open(readme, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write("\r\n".join(readme_lines(lang)) + "\r\n")
        paths.append(os.path.abspath(readme))
    return paths


def _write_json(folder, lang, ents, ds, stem, docs=True):
    bundle = {"format": "foilcast-json", "version": 1}
    if examples_present(ds):
        bundle["as_of"] = ds.as_of.strftime("%Y-%m-%d") if ds.as_of else None
    full = export.bundle_dict(ds, include_empty=False) if examples_present(ds) else {}
    for eid in ents:
        bundle[eid] = full.get(eid, [])
    if docs:
        head, rows = field_table(lang, ents, ds)
        bundle["fields"] = [dict(zip(head, r)) for r in rows]
        bundle["readme"] = readme_lines(lang)
    path = unique_path(os.path.join(folder, stem + ".json"))
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(bundle, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return os.path.abspath(path)


def examples_present(ds):
    return bool(ds.items or ds.stock or ds.consumption or ds.orders)


# ---- XLSX
def _write_xlsx(folder, lang, ents, ds, examples, stem, docs=True):
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws0 = wb.active
    if docs:
        ws0.title = FL.doc("readme_sheet", lang)
        lines = readme_lines(lang)
        ws0["A1"] = lines[0]
        ws0["A1"].font = Font(bold=True, size=14)
        for i, t in enumerate(lines[1:], 3):
            c = ws0.cell(i, 1, t)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws0.column_dimensions["A"].width = 110
    thin = Side(style="thin", color="999999")
    req_fill, opt_fill = PatternFill("solid", start_color="FFE699"), PatternFill("solid", start_color="E7E6E6")
    for eid in ents:
        ent = schema.ENTITIES[eid]
        if not docs and wb.worksheets[0] is ws0 and ws0.title == "Sheet":
            ws = ws0
            ws.title = eid
        else:
            ws = wb.create_sheet(eid)
        head, fields, rows = table_rows(ds, eid, lang, examples)
        used = [i for i, f in enumerate(ent.fields) if docs or f.required or any(r[i] is not None for r in rows)]
        if not docs:                                     # обмін: лише заповнені колонки (+ обов'язкові)
            head = [head[i] for i in used]
            rows = [[r[i] for i in used] for r in rows]
            fields = [fields[i] for i in used]
        ws.append(head)
        for r in rows:
            ws.append(r)
        for ci, f in enumerate([ent.fields[i] for i in used], 1):
            c = ws.cell(1, ci)
            c.font = Font(bold=True)
            c.fill = req_fill if f.required else opt_fill
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(wrap_text=True, vertical="center")
            d = FL.desc(eid, f.name, lang)
            if d:
                cm = Comment(d, "FoilCast")
                cm.width, cm.height = 320, 110
                c.comment = cm
            col = get_column_letter(ci)
            ws.column_dimensions[col].width = max(12, min(34, len(str(head[ci - 1])) + 4))
            fmt = "@" if f.type in ("code", "text", "unit", "currency", "flag") else "yyyy-mm-dd" if f.type == "date" else None
            if fmt:
                ws.column_dimensions[col].number_format = fmt
                for r in range(2, len(rows) + 2):
                    ws.cell(r, ci).number_format = fmt
            if f.type == "currency":
                dv = DataValidation(type="list", formula1='"USD,EUR,UAH"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{col}2:{col}2000")
            elif f.type == "unit":
                dv = DataValidation(type="list", formula1='"kg,t,g,lb"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{col}2:{col}2000")
        ws.row_dimensions[1].height = 34
        ws.freeze_panes = "A2"
        if "name" in fields:
            ws.column_dimensions[get_column_letter(fields.index("name") + 1)].width = 34
    if docs:
        wsf = wb.create_sheet(FL.doc("sheet_name", lang))
        head, rows = field_table(lang, ents, ds)
        wsf.append(head)
        for r in rows:
            wsf.append(r)
        for c in wsf[1]:
            c.font = Font(bold=True)
            c.fill = req_fill
        for col, w in zip("ABCDEFGH", (24, 28, 22, 11, 22, 20, 30, 80)):
            wsf.column_dimensions[col].width = w
        for row in wsf.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.number_format = "@"
        wsf.freeze_panes = "A2"
    wb.active = 0
    path = unique_path(os.path.join(folder, stem + ".xlsx"))
    wb.save(path)
    return os.path.abspath(path)


# ---- ODS
def _write_ods(folder, lang, ents, ds, examples, stem, docs=True):
    from foilcast.importers import odswriter
    sheets, widths = [], {}
    if docs:
        lines = readme_lines(lang)
        rd = [[(lines[0], "ce_title")], []] + [[(t, "ce_wrap")] for t in lines[1:]]
        sheets.append((FL.doc("readme_sheet", lang), rd))
        widths[FL.doc("readme_sheet", lang)] = [28]
    for eid in ents:
        ent = schema.ENTITIES[eid]
        head, fields, rows = table_rows(ds, eid, lang, examples)
        used = [i for i, f in enumerate(ent.fields) if docs or f.required or any(r[i] is not None for r in rows)]
        head, rows = [head[i] for i in used], [[r[i] for i in used] for r in rows]
        hrow = [(h, "ce_head_req" if ent.fields[i].required else "ce_head_opt") for h, i in zip(head, used)]
        body = [[v if not isinstance(v, str) else (v, "ce_text") for v in r] for r in rows]
        sheets.append((eid, [hrow] + body))
        widths[eid] = [max(3.0, min(7.0, len(h) * 0.22 + 1.2)) for h in head]
    if docs:
        head, rows = field_table(lang, ents, ds)
        name = FL.doc("sheet_name", lang)
        sheets.append((name, [[(h, "ce_head_req") for h in head]] + [[(v, "ce_wrap") if v else None for v in r] for r in rows]))
        widths[name] = [4.2, 5, 4.2, 2.2, 4, 3.5, 5, 14]
    path = unique_path(os.path.join(folder, stem + ".ods"))
    return os.path.abspath(odswriter.write_ods(path, sheets, widths))


def template_summary(paths):
    """Короткий опис створених файлів для повідомлення користувачу."""
    return [os.path.basename(p) for p in paths]
