"""Автовизначення ролі файла за заголовками (для перетягування кількох файлів у GUI).

Лише читання перших рядків. Повертає (role|None, причина).
"""
from . import profile, readers, terms
from .settings import load_effective
from foilcast.i18n import _L

SCAN_ROWS = 30


def _header_cells(path, sheet_name=""):
    sheet = readers.load_sheet(path, sheet_name, None, SCAN_ROWS)
    cells = set()
    for row in sheet.rows[:SCAN_ROWS]:
        for v in row:
            t = readers.norm_header(v)
            if t:
                cells.add(t)
    return cells


def _as_list(spec):
    return [spec] if isinstance(spec, str) else list(spec)


def _markers(profile_id=None):
    d = profile.load(profile_id)["detect"]
    return d.get("order") or [k for k in d if not k.startswith("_") and k != "order"], d


def detect_role(path, settings=None):
    """-> (role|None, причина). Ознаки ролей беруться з профілю вхідного формату (detect), а не з коду."""
    settings = settings or load_effective()[0]
    try:
        cells = _header_cells(path)
    except Exception as exc:
        return None, f"{terms.label('detect.unreadable')} ({type(exc).__name__})"
    active = settings.get("input_profile") or profile.DEFAULT_ID
    code_texts = []                                  # колонка коду кожної ролі (рядок або список аліасів)
    for cfg in settings["sources"].values():
        spec = (cfg.get("fields") or {}).get("code")
        if spec:
            code_texts += [x for x in _as_list(spec) if x not in code_texts]
    if not any(readers.norm_header(x) in cells for x in code_texts):
        other = detect_other_profile(cells, active)
        if other:
            return None, _other_hint(other, active)
        return None, _L("немає колонки «{p1}» у перших {SCAN_ROWS} рядках", p1=code_texts[0], SCAN_ROWS=SCAN_ROWS)
    has = lambda text: any(c == readers.norm_header(text) or c.startswith(readers.norm_header(text))
                           for c in cells)
    order, d = _markers(active)
    for role in order:
        hit = next((m for m in d[role] if has(m)), None)
        if hit:
            return role, _L("є «") + hit + _L("» (ознака ролі «") + role + _L("» у профілі ") + active + ")"
    other = detect_other_profile(cells, active)
    if other:
        return None, _other_hint(other, active)
    return None, _L("роль не визначено")


def _other_hint(other, active):
    return (_L("файл схожий на профіль «{p1}» (роль «{p2}»), а вибрано «{active}»: змініть "
            "input_profile у settings.json (або --input-profile)", p1=other[0], p2=other[1], active=active))


def _coverage(cells, cfg):
    """Частка полів ролі (обов'язкові — з подвійною вагою), заголовки яких є серед `cells` (рівність, без `*` і `|`)."""
    got = tot = 0.0
    for fid, spec in (cfg.get("fields") or {}).items():
        w = 1.0 if fid in (cfg.get("optional_fields") or ()) else 2.0
        tot += w
        for x in _as_list(spec):
            top = readers.norm_header(x.split("|", 1)[0].rstrip("*"))
            if top and any(c == top or (x.split("|", 1)[0].endswith("*") and c.startswith(top)) for c in cells):
                got += w
                break
    return got / tot if tot else 0.0


def rank_profiles(cells, active=None):
    """Усі доступні профілі, чиї ознаки збігаються із заголовками `cells`: [(id, роль, покриття 0..1)], найкращі спершу.
    Покриття — частка полів ролі, знайдених у заголовках; рівні покриття — за алфавітом id (відтворюваний вибір)."""
    has_ = lambda text: any(c == readers.norm_header(text) or c.startswith(readers.norm_header(text)) for c in cells)
    out = []
    for pid in profile.format_ids():
        if pid == active:
            continue
        try:
            prof = profile.load(pid)
        except profile.ProfileError:
            continue
        codes = [x for cfg in prof["sources"].values() for x in _as_list((cfg.get("fields") or {}).get("code") or [])]
        if not any(readers.norm_header(x) in cells for x in codes):
            continue
        order, d = _markers(pid)
        for role in order:
            if any(has_(m) for m in d.get(role, [])):
                out.append((pid, role, round(_coverage(cells, prof["sources"][role]), 3)))
                break
    return sorted(out, key=lambda x: (-x[2], x[0]))


def detect_other_profile(cells, active=None):
    """Заголовки `cells` (нормалізовані) збігаються з ознаками іншого доступного профілю? -> (id профілю, роль) найкращого
    збігу (за покриттям полів) або None."""
    ranked = rank_profiles(cells, active)
    return (ranked[0][0], ranked[0][1]) if ranked else None


def roles_in_file(path):
    """Книга / JSON-пакет, де аркуші (ключі) названо за сутностями нейтрального формату (stock, consumption, items, orders):
    -> {роль engine: назва аркуша}. Звичайний файл (CSV, книга зі «стороннім» аркушем) -> {}. Лише імена аркушів — вміст не читається."""
    from foilcast import importers
    from foilcast.model import schema
    try:
        names = importers.list_sheets(path)
    except (ValueError, OSError):
        return {}
    found = {}
    for n in names:
        eid = schema.find_entity(n)
        if eid and schema.ENTITIES[eid].role not in found:
            found[schema.ENTITIES[eid].role] = n
    return found


def assign_roles(paths, settings=None):
    """paths -> ({role: path}, [(path, причина)] нерозпізнані/конфлікти). Книга з аркушами stock/consumption/items/orders
    (шаблон, експорт) займає одразу всі свої ролі."""
    out, rest = {}, []
    for p in paths:
        multi = roles_in_file(p)
        if multi:
            taken = [r for r in multi if r in out]
            for r in multi:
                out.setdefault(r, p)
            if taken:
                rest.append((p, _L("частину ролей уже зайнято іншим файлом: ") + ", ".join(taken)))
            continue
        role, why = detect_role(p, settings)
        if role is None:
            rest.append((p, why))
            continue
        if role in out:
            rest.append((p, _L("роль уже зайнята іншим файлом ({why})", why=why)))
            continue
        out[role] = p
    return out, rest


def validate_role(path, expected, settings=None):
    """Перевірка, чи файл підходить для вибраної картки.

    Повертає dict: status = ok | mismatch | unknown | unreadable; detected (роль або None); why.
    """
    multi = roles_in_file(path)
    if expected in multi:
        return {"status": "ok", "detected": expected, "why": _L("аркуш «{p1}» (нейтральний формат)", p1=multi[expected])}
    detected, why = detect_role(path, settings)
    if detected == expected:
        return {"status": "ok", "detected": detected, "why": why}
    if detected is not None:
        return {"status": "mismatch", "detected": detected, "why": why}
    status = "unreadable" if why.startswith(terms.label("detect.unreadable")) else "unknown"
    return {"status": status, "detected": None, "why": why}
