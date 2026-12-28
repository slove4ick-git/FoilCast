"""JSON -> таблиця. Підтримувані форми:
  [ {...}, {...} ]                                  — список записів (одна таблиця; `sheet` ігнорується);
  { "rows": [ {...} ] }  /  "records" / "data"      — те саме в об'єкті;
  { "stock": [...], "consumption": [...], "items": [...], "orders": [...], "as_of": "2026-11-10" }
                                                    — пакет таблиць; таблицю вибирає `sheet` (id сутності або її синонім);
  [ ["заголовок", ...], [значення, ...], ... ]      — список списків (перший рядок — заголовки).
Ключі записів — заголовки профілю або канонічні імена полів; порядок колонок = порядок першої появи ключів.
Числа й булеві значення лишаються типізованими, рядки (дати, числа текстом) типізує coerce.py. NaN/Infinity -> порожньо.
"""
import json

from foilcast.model import schema
from .textfile import ImportError_, decode_bytes
from foilcast.i18n import _L

_LIST_KEYS = ("rows", "records", "data")


def _scalar(v, notes, counters):
    if isinstance(v, (dict, list)):
        counters["nested"] += 1
        return json.dumps(v, ensure_ascii=False)
    return v


def _records_to_grid(records, notes):
    counters = {"nested": 0}
    keys, seen = [], set()
    for rec in records:
        if not isinstance(rec, dict):
            raise ImportError_(_L("JSON: очікується список об'єктів (записів) або список списків"))
        for k in rec:
            if k not in seen:
                seen.add(k)
                keys.append(k)
    rows = [list(keys)]
    for rec in records:
        rows.append([_scalar(rec.get(k), notes, counters) for k in keys])
    if counters["nested"]:
        notes.append(_L("JSON: {p1} вкладених значень (об'єкт/список) збережено як текст", p1=counters['nested']))
    return rows


def _table_from_list(lst, notes):
    if lst and all(isinstance(x, list) for x in lst):
        return [list(r) for r in lst]
    return _records_to_grid(lst, notes)


def read_json_bytes(raw, sheet_name="", encoding="auto", title="json"):
    text, einfo = decode_bytes(raw, encoding)
    nan_count = [0]

    def _const(name):
        nan_count[0] += 1
        return None
    try:
        data = json.loads(text, parse_constant=_const)
    except ValueError as exc:
        raise ImportError_(_L("JSON не розібрано: {exc}", exc=exc)) from exc
    except RecursionError as exc:
        raise ImportError_(_L("JSON не розібрано: надто глибока вкладеність")) from exc
    notes = []
    if einfo.get("note"):
        notes.append(einfo["note"])
    if nan_count[0]:
        notes.append(_L("JSON: {p1} значень NaN/Infinity замінено порожніми", p1=nan_count[0]))
    as_of = None
    entity = None
    if isinstance(data, list):
        grid = _table_from_list(data, notes)
    elif isinstance(data, dict):
        as_of = data.get("as_of")
        ent_keys = {k: schema.find_entity(k) for k in data if schema.find_entity(k) and isinstance(data[k], list)}
        list_key = next((k for k in _LIST_KEYS if isinstance(data.get(k), list)), None)
        if ent_keys and not (list_key and not sheet_name):
            want = schema.find_entity(sheet_name) if sheet_name else None
            if want is None and sheet_name:
                raise ImportError_(_L("JSON: невідома таблиця «{sheet_name}»; є: {p1}", sheet_name=sheet_name, p1=', '.join(sorted(ent_keys))))
            if want is None:
                if len(ent_keys) != 1:
                    raise ImportError_(_L("JSON-пакет містить кілька таблиць (") + ", ".join(sorted(ent_keys))
                                       + _L("): вкажіть таблицю (аркуш) для цього файла"))
                want = next(iter(ent_keys.values()))
            key = next((k for k, e in ent_keys.items() if e == want), None)
            if key is None:
                raise ImportError_(_L("JSON: у пакеті немає таблиці «{want}»; є: {p1}", want=want, p1=', '.join(sorted(ent_keys))))
            grid = _table_from_list(data[key], notes)
            entity = want
        elif list_key:
            grid = _table_from_list(data[list_key], notes)
            entity = schema.find_entity(data.get("entity")) if data.get("entity") else None
        else:
            raise ImportError_(_L("JSON: не знайдено таблицю — очікується список записів або об'єкт з ключами rows / "
            "stock / consumption / items / orders"))
    else:
        raise ImportError_(_L("JSON: очікується список або об'єкт"))
    if as_of is not None and entity in (None, "stock") and grid:
        head = grid[0]
        if "as_of" not in head:
            head.append("as_of")
            for r in grid[1:]:
                r.append(as_of)
    meta = {"format": "json", "encoding": einfo["encoding"], "notes": notes, "entity": entity}
    return {"rows": grid, "title": title, "merged": [], "meta": meta}


def read_json_file(path, sheet_name="", encoding="auto"):
    import os
    with open(path, "rb") as fh:
        raw = fh.read()
    if not raw.strip():
        raise ImportError_(_L("файл порожній"))
    return read_json_bytes(raw, sheet_name, encoding, os.path.splitext(os.path.basename(path))[0])


def table_names(path):
    """Таблиці JSON-файла: для пакета — id сутностей (stock, consumption …), інакше — [] (одна таблиця)."""
    with open(path, "rb") as fh:
        raw = fh.read()
    text, _ = decode_bytes(raw, "auto")
    try:
        data = json.loads(text, parse_constant=lambda _n: None)
    except (ValueError, RecursionError) as exc:
        raise ImportError_(_L("JSON не розібрано: {exc}", exc=exc)) from exc
    if isinstance(data, dict):
        return sorted(k for k in data if schema.find_entity(k) and isinstance(data[k], list))
    return []
