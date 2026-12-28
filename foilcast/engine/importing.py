"""Імпорт у engine (фаза 3): типізація текстових форматів, одиниці, перевірки імпорту -> Problem.

`_read_source` викликає:
  * prepare_sheet(...)   — лише для CSV/JSON/буфера: рядок -> число/дата/код за профілем і схемою (+ повідомлення про формат);
  * normalize_units(...) — для всіх форматів: т/г/lb -> кг з явним коефіцієнтом (і звіт UnitConverted);
`run_processing` викликає validate_sources(...) — перевірки канонічного Dataset (дублі, написання, сумнівні значення).
Усе, що програма зробила автоматично (визначила кодування, прочитала двозначне число, перерахувала одиницю), потрапляє
у «Проблеми» — мовчазних змін немає."""
from foilcast.importers import coerce
from foilcast.model import build, schema, validate as mvalidate

from . import readers, terms
from foilcast.i18n import _L

# Поля одиниць за ролями engine: де одиниця, які поля — кількості (множаться), які — ціни за одиницю (діляться)
UNIT_FIELDS = {
    "zalyshky": {"unit": "unit", "qty": ("ost_qty", "res_qty", "free_qty"), "price": ("ost_price",)},
    "zayavky": {"unit": "unit", "qty": ("qty", "qty_fact"), "price": ()},
    "spysano": {"unit": None, "qty": ("qty",), "price": ()},
    "dovidnyk": {"unit": None, "qty": (), "price": ("price",)},
}


def import_settings(settings):
    return (settings or {}).get("import") or {}


def file_options(settings):
    imp = import_settings(settings)
    return {"encoding": imp.get("encoding", "auto"), "delimiter": imp.get("delimiter", "auto")}


def _field_title(cfg, fid):
    spec = (cfg.get("fields") or {}).get(fid, fid)
    if isinstance(spec, (list, tuple)):
        spec = spec[0]
    return str(spec).replace("*", "…")


def _issue_problem(Problem, label, sid, cfg, issue):
    kind, fid, what, rows, count, examples = issue
    title = _field_title(cfg, fid)
    first = rows[0] if rows else None
    if kind == "ImportBadValues":
        text = (_L("поле «{title}»: {count} значень не розпізнано як {what} ({examples}); вони не "
            "враховані — виправте формат у вхідному файлі", title=title, count=count, what=what, examples=examples))
    elif kind == "ImportCode":
        text = _L("поле «{title}»: {count} {what}. Рядки: {p1}{p2}", title=title, count=count, what=what, p1=', '.join(map(str, rows[:5])), p2='…' if count > 5 else '')
    elif kind == "ImportCodeScientific":
        text = (_L("поле «{title}»: {count} кодів у науковому записі (напр. 1.23457E+14) у рядках "
            "{p1}{p2}: зовнішня програма (Excel) уже втратила цифри коду. Експортуйте файл із "
            "кодом як ТЕКСТ", title=title, count=count, p1=', '.join(map(str, rows[:5])), p2='…' if count > 5 else ''))
    else:
        text = _L("поле «{title}»: {what} ({count})", title=title, what=what, count=count)
    return Problem(kind, label, first, "", text, field=fid, sid=sid)


def _report_ambiguous(issues, problems, Problem, label, sid, cfg):
    amb = [it for it in issues if it[0] == "ImportAmbiguous"]
    if amb:                                  # двозначні формати — одним повідомленням на файл (поля списком)
        parts = [_L("«{p1}»: {count} — {what} (рядки {p2}{p3})", p1=_field_title(cfg, fid), count=count, what=what, p2=', '.join(map(str, rows[:3])), p3='…' if count > 3 else '') for _k, fid, what, rows, count, _e in amb]
        problems.append(Problem(
            "ImportAmbiguous", label, amb[0][3][0] if amb[0][3] else None, "",
            _L("значення можна прочитати двома способами (напр. «1,234» = 1,234 або 1234; "
            "«05/06/2026» = 5 червня або 6 травня) і ознак у даних немає — прочитано за типовим "
            "правилом: ") + "; ".join(parts)
            + _L(". Якщо прочитано неправильно, задайте формат: import.decimal / import.date_order "
            "(або профіль)"), sid=sid))


def _format_summary(sheet, styles):
    m = sheet.meta or {}
    parts = [f"{sheet.fmt.upper()}"]
    if m.get("encoding"):
        parts.append(_L("кодування {p1}", p1=m['encoding']) + (_L(" (авто)") if m.get("encoding_method") not in ("explicit",) else ""))
    if m.get("delimiter"):
        d = {"\t": _L("табуляція"), ";": "«;»", ",": "«,»", "|": "«|»"}.get(m["delimiter"], repr(m["delimiter"]))
        parts.append(_L("роздільник {d}", d=d))
    dec = sorted({(v[1], v[2]) for k, v in styles.items() if v[0] == "decimal"})
    if dec:
        parts.append(_L("числа: ") + ", ".join(_L("десятковий «{c}» ({p1})", c=c, p1=_src(s)) for c, s in dec))
    order = sorted({(v[1], v[2]) for k, v in styles.items() if v[0] == "order"})
    if order:
        parts.append(_L("дати: ") + ", ".join(f"{c} ({_src(s)})" for c, s in order))
    return "; ".join(parts)


def _src(s):
    return {"evidence": _L("за ознаками в даних"), "default": _L("типово"), "explicit": _L("задано"), "majority": _L("за більшістю")}.get(s, s)


def report_format(sheet, problems, Problem, label, sid):
    """Розбіжність «розширення ≠ вміст» (напр. HTML або CSV під .xls, xlsx під .csv): файл прочитано за вмістом — кажемо про це."""
    if "format_by_content" in ((sheet.meta or {}).get("flags") or ()):
        problems.append(Problem("ImportFormatMismatch", label, None, "", (sheet.meta or {}).get("format_note")
                                or _L("розширення файла не відповідає його вмісту: прочитано за вмістом"), sid=sid))


def prepare_sheet(sheet, colmap, first_row, role, cfg, settings, problems, Problem, label, sid):
    """Типізує текстові клітинки НА МІСЦІ й додає повідомлення.
    strict (CSV/JSON/HTML/буфер): усі значення — текст, типізуються повністю, нерозпізнане -> ImportBadValues.
    lenient (Excel/ODS/XML 2003, `import.excel_text` = coerce): чіпаються лише текстові клітинки, що однозначно читаються як
    число/дата; про нерозпізнане каже engine; про результат — одне повідомлення ImportFormat (скільки клітинок і яких полів)."""
    mode = sheet.coerce_mode
    imp = import_settings(settings)
    if mode == "off" or (mode == "lenient" and imp.get("excel_text", "coerce") != "coerce"):
        return
    if mode == "lenient":
        stats = {}
        issues, styles = coerce.coerce_rows(
            sheet.rows, colmap, role, first_row, imp.get("decimal", "auto"), imp.get("default_decimal", ","),
            imp.get("date_order", "auto"), imp.get("default_date_order", "DMY"), None, lenient=True, stats=stats)
        for it in issues:
            if it[0] != "ImportAmbiguous":
                problems.append(_issue_problem(Problem, label, sid, cfg, it))
        _report_ambiguous(issues, problems, Problem, label, sid, cfg)
        conv = stats.get("converted") or {}
        if conv:
            parts = ", ".join(f"«{_field_title(cfg, f)}»: {n}" for f, n in sorted(conv.items()))
            problems.append(Problem(
                "ImportFormat", label, None, "",
                _L("{p1}: текстові клітинки прочитано як числа/дати/коди — {parts} ({p2}). Якщо в "
            "клітинках були тексти, перевірте їх", p1=sheet.fmt.upper(), parts=parts, p2=_format_summary(sheet, styles).split('; ', 1)[-1] if styles else _L("формат за даними")), sid=sid))
        return
    stats = {}
    issues, styles = coerce.coerce_rows(
        sheet.rows, colmap, role, first_row, imp.get("decimal", "auto"), imp.get("default_decimal", ","),
        imp.get("date_order", "auto"), imp.get("default_date_order", "DMY"), terms.is_false_flag, stats=stats,
        null_values=terms.null_values())
    nulls = stats.get("nulls") or {}
    if nulls:                                # позначки «значення немає» прочитано як порожні — одне повідомлення
        parts = []
        for f, marks in sorted(nulls.items()):
            shown = ", ".join(f"«{m}»" for m in sorted(marks)[:4])
            parts.append(f"«{_field_title(cfg, f)}»: {sum(marks.values())} ({shown})")
        problems.append(Problem(
            "ImportFormat", label, None, "",
            _L("позначки відсутнього значення прочитано як порожні клітинки — ") + "; ".join(parts)
            + _L(". Порожнє значення не дорівнює нулю: перевірте, чи це правильно"), sid=sid))
    for it in issues:
        if it[0] != "ImportAmbiguous":
            problems.append(_issue_problem(Problem, label, sid, cfg, it))
    _report_ambiguous(issues, problems, Problem, label, sid, cfg)
    m = sheet.meta or {}
    problems.append(Problem("ImportFormat", label, None, "", _format_summary(sheet, styles), sid=sid))
    if m.get("encoding_method") in ("heuristic", "fallback") or [f for f in (m.get("flags") or ()) if f != "format_by_content"]:
        notes = "; ".join(m.get("notes") or [])
        problems.append(Problem("ImportEncoding", label, None, "",
                                notes or _L("кодування визначено евристично: {p1}", p1=m.get('encoding')), sid=sid))


def normalize_units(role, records, cfg, settings, problems, Problem, label, sid, fmt="xlsx"):
    """Одиниці маси -> кг. Невідома одиниця НЕ чіпається (її позначає engine: UnitNotKg / ZUnitNotKg).
    Порожня одиниця = базова (як раніше) або `sources.<роль>.unit_default` (явно оголошена одиниця всього файла)."""
    imp = import_settings(settings)
    spec = UNIT_FIELDS.get(role)
    if not spec or not imp.get("convert_units", True) or not records:
        return
    ut = terms.unit_table()
    if not ut.units:
        return
    default_unit = (cfg.get("unit_default") or "").strip()
    if default_unit and ut.lookup(default_unit)[0] is None:
        problems.append(Problem("UnitUnknown", label, None, "",
                                _L("оголошена одиниця файла unit_default = «{default_unit}» не розпізнана: перерахунок "
            "не виконано. Допустимі: {p1} (та їх назви в профілі, aliases.units)", default_unit=default_unit, p1=', '.join(sorted(ut.units))), sid=sid))
        default_unit = ""
    ufield = spec["unit"]
    conv = {}                                           # текст одиниці -> [множник, кількість рядків, перший рядок]
    unknown = {}                                        # невідома одиниця -> [кількість рядків, перший рядок]
    for rec in records:
        v = rec["v"]
        text = readers.norm_text(v.get(ufield)) if ufield and ufield in v else ""
        declared = False
        if not text and default_unit:
            text, declared = default_unit, True
        if not text:
            continue
        uid, factor = ut.lookup(text)
        if uid is None or factor is None:
            c0 = unknown.setdefault(text, [0, rec["row"]])
            c0[0] += 1
            continue
        if factor == 1.0:
            if ufield and ufield in v and not declared and text != ut.base_label:
                v[ufield] = ut.base_label                # синонім кг («公斤», «KG», «kilogram») -> один підпис (інакше UnitConflict)
            continue
        for f in spec["qty"]:
            x = v.get(f)
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                v[f] = round(x * factor, 6)
        for f in spec["price"]:
            x = v.get(f)
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                v[f] = round(x / factor, 8)
        if ufield and ufield in v:
            v[ufield] = ut.base_label
        c = conv.setdefault(text, [factor, 0, rec["row"], declared])
        c[1] += 1
    if fmt not in ("xlsx", "xls"):                      # у XLSX/XLS поведінка engine (UnitNotKg / ZUnitNotKg) лишається як була
        for text, (n, row) in unknown.items():
            problems.append(Problem(
                "UnitUnknown", label, row, "",
                _L("одиниця «{text}» ({n} рядків) не розпізнана як одиниця маси: кількості лишено як є, "
            "без перерахунку. Якщо це кг — запишіть «кг» / «kg»; якщо тонни — «т»; інші одиниці "
            "додайте в профіль (aliases.units)", text=text, n=n),
                sid=sid))
    for text, (factor, n, row, declared) in conv.items():
        how = _L("оголошена одиниця файла (unit_default)") if declared else _L("з колонки одиниці")
        problems.append(Problem(
            "UnitConverted", label, row, "",
            _L("одиниця «{text}» ({how}): {n} рядків перераховано в {ut_base_label} (множник "
            "{factor:g}; кількості × {factor:g}, ціни за одиницю ÷ {factor:g}, суми без змін). "
            "Перевірте, що одиниця вказана правильно", text=text, how=how, n=n, ut_base_label=ut.base_label, factor=factor),
            sid=sid))


def validate_sources(src, settings, today, problems, Problem):
    """Перевірки канонічного Dataset -> Problem (дублі, різні написання, сумнівні значення)."""
    if not import_settings(settings).get("validate", True):
        return
    as_of = None
    try:
        from . import freshness
        as_of = freshness.stock_date(src.get("zalyshky"))
    except Exception:
        as_of = None
    ds = build.dataset_from_sources(src, as_of)
    labels = {e.id: (src.get(e.role) or {}).get("label", e.label) for e in schema.ENTITIES.values()}
    sids = {e.id: e.role for e in schema.ENTITIES.values()}
    for f in mvalidate.check_dataset(ds, settings.get("group_separator", " - "), today):
        label = labels.get(f.entity, "") if f.entity else ""
        problems.append(Problem(f.kind, label, f.row, f.code or "", f.text, sid=sids.get(f.entity)))
