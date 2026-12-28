"""Побудова канонічного Dataset із прочитаних engine джерел (`_read_source`) — для перевірок імпорту й експорту."""
import datetime as dt

from . import records as R, schema, values as V


def _text(v):
    s = V.clean_text(v)
    return s or None


def _convert(typ, v):
    if v is None:
        return None
    if typ == "code":
        return V.parse_code(v).value or None
    if typ in schema.NUMERIC_TYPES:
        r = V.parse_number(v, "auto", ",", allow=())
        return r.value if r.ok else None
    if typ == "date":
        r = V.parse_date(v, "DMY", False)
        return r.value if (r.ok and r.value is not None) else None
    if typ == "flag":
        s = _text(v)
        return s
    return _text(v)


def dataset_from_sources(src, as_of=None):
    """src: {роль engine: результат _read_source | None} -> Dataset. Значення нормалізуються мовою моделі; нерозпізнане -> None
    (повідомлення про нього вже створено на етапі читання)."""
    if isinstance(as_of, dt.date) and not isinstance(as_of, dt.datetime):
        as_of = dt.datetime(as_of.year, as_of.month, as_of.day)
    ds = R.Dataset(as_of=as_of)
    for ent in schema.ENTITIES.values():
        s = src.get(ent.role)
        if not s:
            continue
        e2c = {f.engine_id: f for f in ent.fields}
        out = getattr(ds, ent.id)
        for rec in s.get("records", []):
            d = {}
            for eid, f in e2c.items():
                if eid in rec["v"]:
                    d[f.name] = _convert(f.type, rec["v"][eid])
            d["item_code"] = rec["code"]
            obj, _extra = R.record_from_dict(ent.id, d, row=rec.get("row"))
            out.append(obj)
    if ds.as_of is None and ds.stock:
        dates = [r.as_of for r in ds.stock if r.as_of]
        if dates:
            ds.as_of = max(dates)
    return ds


def dataset_to_rows(ds, entity_id):
    """Dataset -> список словників {канонічне ім'я: значення} (порядок полів = порядок схеми; None зберігається)."""
    ent = schema.ENTITIES[entity_id]
    out = []
    for rec in getattr(ds, entity_id):
        out.append({f.name: getattr(rec, f.name) for f in ent.fields})
    return out
