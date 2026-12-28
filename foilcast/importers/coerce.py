"""Типізація клітинок текстових форматів (CSV / JSON / буфер): рядок -> число / дата / код (фаза 3).

Працює над колонками, які профіль зіставив із полями (colmap), за типами полів зі схеми (`foilcast.model.schema`).
Стиль чисел (десятковий роздільник) і порядок дати (ДД/ММ чи ММ/ДД) визначаються ПО КОЛОНЦІ за однозначними ознаками
(`infer_*`), а якщо ознак немає — за явним типовим значенням (профіль / налаштування). Нічого не виправляється мовчки:
  * нерозпізнане значення ЛИШАЄТЬСЯ текстом і потрапляє у звіт (kind ImportBadValues);
  * двозначне значення читається за типовим правилом і рахується (kind ImportAmbiguous);
  * код: початкові нулі зберігаються; «12345.0» -> «12345» (ImportCode), науковий запис «1.2E+14» — позначається.
Повертає список ознак-проблем; створення Problem — у `foilcast.engine.importing`.
"""
from foilcast.model import schema, values as V
from foilcast.i18n import _L

Issue = tuple  # (kind, field_engine_id, text, rows[list of 1-based], count)


def _first_rows(rows, n=5):
    return sorted(rows)[:n]


def coerce_rows(rows, colmap, role, first_row, decimal="auto", default_decimal=",", date_order="auto",
                default_date_order="DMY", is_false_flag=None, lenient=False, stats=None, null_values=()):
    """Змінює `rows` НА МІСЦІ. rows — сітка клітинок; colmap — {engine_id: індекс колонки}; first_row — індекс першого
    рядка даних (0-based). -> (issues, styles) де styles = {поле: ('decimal'|'order', значення, джерело)}.

    lenient=True — для УЖЕ типізованих форматів (Excel/ODS/XML 2003): чіпаються лише непорожні ТЕКСТОВІ клітинки, що
    однозначно читаються як число/дата/код; нерозпізнане лишається як є й тут НЕ повідомляється (його позначає engine:
    NotNumber, ZBadDate …); порожні рядки не змінюються (результат формули «» ≠ порожня клітинка); прапори не чіпаються.
    stats (dict) отримує stats["converted"] = {поле: кількість перетворених клітинок} і stats["nulls"] = {поле: кількість
    клітинок із позначкою порожнього (null_values: «-», «N/A», «无» …), прочитаних як порожні; лише strict}."""
    types = schema.field_types(role)
    issues, styles = [], {}
    stats = stats if stats is not None else {}
    conv = stats.setdefault("converted", {})
    nulls = stats.setdefault("nulls", {})
    null_set = frozenset() if lenient else frozenset(null_values or ())
    n = len(rows)
    for fid, col in colmap.items():
        typ = types.get(fid)
        if typ is None:
            continue
        if typ in schema.NUMERIC_TYPES:
            _coerce_numbers(rows, fid, col, typ, first_row, n, decimal, default_decimal, issues, styles, lenient, conv,
                            null_set, nulls)
        elif typ == "date":
            _coerce_dates(rows, fid, col, first_row, n, date_order, default_date_order, issues, styles, lenient, conv,
                          null_set, nulls)
        elif typ == "code":
            _coerce_codes(rows, fid, col, first_row, n, issues, lenient, conv)
        elif typ == "flag" and not lenient:
            _coerce_flags(rows, col, first_row, n, is_false_flag)
    return issues, styles


def _cells(rows, col, first_row, n):
    for r in range(first_row, n):
        row = rows[r]
        if col < len(row):
            yield r, row, row[col]


def _is_null(v, null_set):
    return bool(null_set) and V.clean_text(v).casefold() in null_set


def _coerce_numbers(rows, fid, col, typ, first_row, n, decimal, default_decimal, issues, styles, lenient=False, conv=None,
                    null_set=frozenset(), nulls=None):
    strs = [row[col] for row in rows[first_row:n] if col < len(row) and isinstance(row[col], str) and row[col].strip()
            and not _is_null(row[col], null_set)]
    if not strs:
        return
    allow = schema.TEXT_NUMBER_ALLOW.get(typ, ())
    if decimal in (",", "."):
        style = V.ColumnStyle(decimal, "explicit", 0, 0, 0, 0)
    else:
        style = V.infer_number_style(strs, default_decimal)
    styles[fid] = ("decimal", style.decimal, style.source)
    flag_amb = style.source == "default"       # ознак немає: двозначні значення читаються за типовим, але ПОЗНАЧАЮТЬСЯ
    bad, amb, conflict = [], [], []
    cache = {}                                 # однакові рядки (ціни, нулі) розбираються один раз
    parse = V.parse_number
    for r in range(first_row, n):
        row = rows[r]
        if col >= len(row):
            continue
        v = row[col]
        if not isinstance(v, str):
            continue
        res = cache.get(v)
        if res is None:
            if not v.strip():
                if not lenient:
                    row[col] = None
                continue
            if null_set and _is_null(v, null_set):
                row[col] = None
                if nulls is not None:
                    nulls.setdefault(fid, {})[V.clean_text(v)] = nulls.get(fid, {}).get(V.clean_text(v), 0) + 1
                continue
            res = parse(v, "auto", style.decimal, allow) if flag_amb else parse(v, style.decimal, default_decimal, allow)
            cache[v] = res
        if not res.ok:
            if not lenient:
                bad.append((r + 1, v))
            continue
        if res.ambiguous and flag_amb:
            amb.append(r + 1)
        if res.conflict:
            conflict.append(r + 1)
        row[col] = res.value
        if lenient and conv is not None:
            conv[fid] = conv.get(fid, 0) + 1
    if bad:
        issues.append(("ImportBadValues", fid, _L("числа"), [x for x, _ in bad], len(bad),
                       "; ".join(_L("рядок {x}: «{p1}»", x=x, p1=str(v)[:30]) for x, v in bad[:5])))
    if amb:
        issues.append(("ImportAmbiguous", fid, _L("числа (десятковий «{style_decimal}» за замовчуванням)", style_decimal=style.decimal), amb, len(amb), ""))
    if conflict:
        issues.append(("ImportAmbiguous", fid, _L("числа, що суперечать стилю колонки (десятковий «{style_decimal}»)", style_decimal=style.decimal),
                       conflict, len(conflict), ""))


def _coerce_dates(rows, fid, col, first_row, n, date_order, default_order, issues, styles, lenient=False, conv=None,
                  null_set=frozenset(), nulls=None):
    strs = [row[col] for row in rows[first_row:n] if col < len(row) and isinstance(row[col], str) and row[col].strip()
            and not _is_null(row[col], null_set)]
    if date_order in ("DMY", "MDY"):
        style = V.DateStyle(date_order, "explicit", 0, 0, 0, 0)
    else:
        style = V.infer_date_order(strs, default_order)
    if strs:
        styles[fid] = ("order", style.order, style.source)
    bad, amb, swapped = [], [], []
    cache = {}
    for r in range(first_row, n):
        row = rows[r]
        if col >= len(row):
            continue
        v = row[col]
        if isinstance(v, str):
            res = cache.get(v)
            if res is None:
                if not v.strip():
                    if not lenient:
                        row[col] = None
                    continue
                if null_set and _is_null(v, null_set):
                    row[col] = None
                    if nulls is not None:
                        key = V.clean_text(v)
                        nulls.setdefault(fid, {})[key] = nulls.get(fid, {}).get(key, 0) + 1
                    continue
                res = V.parse_date(v, style.order, allow_serial=not lenient)
                cache[v] = res
            if not res.ok:
                if not lenient:
                    bad.append((r + 1, v))
                continue
            if res.ambiguous and style.source == "default":
                amb.append(r + 1)
            if res.order in ("DMY", "MDY") and res.order != style.order and style.source != "default":
                swapped.append(r + 1)
            row[col] = res.value
            if lenient and conv is not None:
                conv[fid] = conv.get(fid, 0) + 1
        elif lenient:
            continue
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            res = V.parse_date(v, style.order, allow_serial=True)      # JSON/ODS число в колонці дати: серійне / РРРРММДД
            if res.ok and res.value is not None:
                row[col] = res.value
            else:
                bad.append((r + 1, v))
        elif isinstance(v, bool):
            bad.append((r + 1, v))
    if bad:
        issues.append(("ImportBadValues", fid, _L("дати"), [x for x, _ in bad], len(bad),
                       "; ".join(_L("рядок {x}: «{p1}»", x=x, p1=str(v)[:30]) for x, v in bad[:5])))
    if amb:
        issues.append(("ImportAmbiguous", fid, _L("дати ДД/ММ чи ММ/ДД ({style_order} за замовчуванням)", style_order=style.order), amb, len(amb), ""))
    if swapped:
        issues.append(("ImportAmbiguous", fid, _L("дати, що суперечать порядку колонки ({style_order})", style_order=style.order), swapped,
                       len(swapped), ""))


def _coerce_codes(rows, fid, col, first_row, n, issues, lenient=False, conv=None):
    art, sci, wrapped = [], [], []
    for r, row, v in _cells(rows, col, first_row, n):
        if v is None or (lenient and not isinstance(v, str)):
            continue
        res = V.parse_code(v)
        is_wrapped = isinstance(v, str) and v.lstrip()[:2] == '="'
        if lenient and not (res.float_artifact or res.scientific or is_wrapped):
            continue                       # звичайний текстовий код у Excel не чіпаємо
        if is_wrapped:
            wrapped.append(r + 1)
            if lenient and conv is not None:
                conv[fid] = conv.get(fid, 0) + 1
        if res.float_artifact:
            art.append(r + 1)
            if lenient and conv is not None:
                conv[fid] = conv.get(fid, 0) + 1
        if res.scientific:
            sci.append(r + 1)
        row[col] = res.value if res.value != "" else None
    if wrapped:
        issues.append(("ImportCode", fid, _L("коди виду =\"00123\" (текст із формули Excel) приведено до «00123»"), wrapped,
                       len(wrapped), ""))
    if art:
        issues.append(("ImportCode", fid, _L("коди виду «12345.0» приведено до «12345»"), art, len(art), ""))
    if sci:
        issues.append(("ImportCodeScientific", fid, _L("код у науковому записі (точність втрачено)"), sci, len(sci), ""))


def _coerce_flags(rows, col, first_row, n, is_false_flag):
    for r, row, v in _cells(rows, col, first_row, n):
        if v is None:
            continue
        if v is False or (isinstance(v, str) and is_false_flag and is_false_flag(v)):
            row[col] = None
        elif v is True:
            row[col] = "✔"
