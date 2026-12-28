"""Перетворення довільного файла (будь-який формат / профіль) у нейтральний формат FoilCast — для обміну даними та міграції.

Читає тим самим кодом, що й engine (профіль, типізація, одиниці -> кг), будує канонічний Dataset і записує його у CSV / XLSX /
ODS / JSON вибраною мовою заголовків. Вхідні файли не змінюються."""
import os

from foilcast.model import build, schema, templates
from foilcast.i18n import _L


def read_dataset(paths, overrides=None):
    """paths: {роль engine: шлях} -> (Dataset, [Problem]). Читання за активним профілем (overrides['input_profile'])."""
    from foilcast.engine import freshness, processor
    from foilcast.engine.settings import load_effective
    st = load_effective(None, overrides)[0]
    probs, src = [], {}
    for role, p in paths.items():
        if role not in schema.ROLE_TO_ENTITY:
            raise ValueError(_L("невідома роль «{role}»", role=role))
        src[role] = processor._read_source(role, p, st["sources"][role], st, probs, processor._Ctx(None, None))
    as_of = freshness.stock_date(src.get("zalyshky"))
    ds = build.dataset_from_sources(src, as_of)
    from foilcast.engine import terms
    ut = terms.unit_table()
    for rec in list(ds.stock) + list(ds.orders):          # базова одиниця (кг) у будь-якому написанні -> "kg" у нейтральному файлі
        unit = getattr(rec, "unit", None)
        if unit and ut.lookup(unit)[0] == ut.base:
            rec.unit = "kg"
    return ds, probs


def convert(paths, out_folder, lang="en", fmt="xlsx", overrides=None, name=None, docs=False):
    """paths: {роль: шлях}. -> (список створених файлів, [Problem] читання)."""
    ds, probs = read_dataset(paths, overrides)
    ents = [schema.ROLE_TO_ENTITY[r] for r in paths]
    files = templates.export_dataset(ds, out_folder, lang, fmt, ents, name or "foilcast_data", docs=docs)
    return files, probs
