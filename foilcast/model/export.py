"""Експорт канонічного Dataset у «рідний» формат (CSV / JSON) — основа для шаблонів (фаза 4) і для тестів еквівалентності.

Заголовки = канонічні імена полів (або `headers` — свої підписи), дати — ISO (РРРР-ММ-ДД; з часом лише якщо він є),
числа — без розділювачів розрядів, десятковий роздільник — параметр (`decimal`), кодування/роздільник — параметри.
Дата залишків `as_of` дописується в кожен рядок залишків, якщо її там немає (у рідному форматі немає заголовка «Остаток на …»).
"""
import csv
import datetime as dt
import io
import json
import os

from . import build, schema


def _fmt_date(v, date_format=None):
    if date_format:
        return v.strftime(date_format)
    if v.hour or v.minute or v.second:
        return v.strftime("%Y-%m-%d %H:%M:%S")
    return v.strftime("%Y-%m-%d")


def _cell(v, decimal, date_format):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return _fmt_date(v, date_format)
    if isinstance(v, bool):
        return "1" if v else ""
    if isinstance(v, float):
        s = repr(v) if abs(v) < 1e15 and v == v else str(v)
        if "e" in s.lower():
            s = f"{v:.10f}".rstrip("0").rstrip(".")
        return s.replace(".", decimal) if decimal != "." else s
    return str(v)


def entity_rows(ds, entity_id):
    rows = build.dataset_to_rows(ds, entity_id)
    if entity_id == "stock" and ds.as_of is not None:
        for r in rows:
            if r.get("as_of") is None:
                r["as_of"] = dt.datetime(ds.as_of.year, ds.as_of.month, ds.as_of.day)
    return rows


def _used_fields(rows, entity_id, include_empty):
    names = [f.name for f in schema.ENTITIES[entity_id].fields]
    if include_empty:
        return names
    req = {f.name for f in schema.ENTITIES[entity_id].fields if f.required}
    return [n for n in names if n in req or any(r.get(n) is not None for r in rows)]


def csv_text(ds, entity_id, delimiter=",", decimal=".", date_format=None, headers=None, include_empty=False):
    rows = entity_rows(ds, entity_id)
    fields = _used_fields(rows, entity_id, include_empty)
    buf = io.StringIO(newline="")
    w = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n")
    w.writerow([(headers or {}).get(n, n) for n in fields])
    for r in rows:
        w.writerow([_cell(r.get(n), decimal, date_format) for n in fields])
    return buf.getvalue()


def write_csv(ds, folder, entity_id, encoding="utf-8", delimiter=",", decimal=".", date_format=None, headers=None,
              include_empty=False, bom=False, name=None):
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, (name or entity_id) + ".csv")
    text = csv_text(ds, entity_id, delimiter, decimal, date_format, headers, include_empty)
    with open(path, "wb") as fh:
        if bom and encoding.lower().replace("-", "") in ("utf8", "utf8sig"):
            fh.write(b"\xef\xbb\xbf")
        fh.write(text.encode(encoding.replace("utf-8-sig", "utf-8")))
    return path


def write_all_csv(ds, folder, **kw):
    """-> {роль engine: шлях} для сутностей, у яких є рядки (orders — лише якщо є)."""
    out = {}
    for ent in schema.ENTITIES.values():
        if getattr(ds, ent.id):
            out[ent.role] = write_csv(ds, folder, ent.id, **kw)
    return out


def _json_value(v):
    if isinstance(v, dt.datetime):
        return _fmt_date(v)
    return v


def bundle_dict(ds, include_empty=False):
    out = {"format": "foilcast-json", "version": 1}
    if ds.as_of is not None:
        out["as_of"] = ds.as_of.strftime("%Y-%m-%d")
    for ent in schema.ENTITIES.values():
        rows = entity_rows(ds, ent.id)
        if not rows:
            continue
        fields = _used_fields(rows, ent.id, include_empty)
        out[ent.id] = [{n: _json_value(r.get(n)) for n in fields if r.get(n) is not None or include_empty} for r in rows]
    return out


def write_json_bundle(ds, path, include_empty=False, indent=1):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(bundle_dict(ds, include_empty), fh, ensure_ascii=False, indent=indent)
        fh.write("\n")
    return path
