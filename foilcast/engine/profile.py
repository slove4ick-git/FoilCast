"""Профілі вхідного формату (фаза 2): заголовки й ознаки файлів конкретної системи обліку — в JSON, а не в коді.

Профіль = foilcast/profiles/<id>.json. Типовий — «example_ua_two_row» (формат початкової установки). Новий профіль = новий
файл; engine працює лише з ідентифікаторами полів (code, qty, date_req …).

Пріоритет (SSOT): профіль → settings.json користувача → параметри запуску (профіль дає типові `sources`).

Де шукаються профілі (перший збіг id виграє; вбудований профіль не можна підмінити — копіюйте під новим id):
  1. вбудовані: foilcast/profiles/ (працює і з вихідного коду, і зі збірки PyInstaller: datas -> foilcast/profiles);
  2. користувацькі: <корінь програми>/profiles/*.json — поруч із settings.json (portable-папка);
  3. додатковий каталог із змінної оточення FOILCAST_PROFILES_DIR (для тестів і CI; програма її не задає).
Ідентифікатор профілю — лише [a-z0-9_] (захист від шляхів у settings.json).
"""
import copy
import json
import os
import re
import sys
from foilcast.i18n import _L

DEFAULT_ID = "example_ua_two_row"
# 0.1.1: перейменовані вбудовані профілі (старий id у settings.json / ui_settings.json -> новий), якщо приватного профілю зі
# старим id у <програма>/profiles немає
RENAMED = {"legacy_ua_1c": "example_ua_two_row"}
ENV_DIR = "FOILCAST_PROFILES_DIR"
_PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROFILES_DIR = os.path.join(_PKG, "profiles")
_ID_RE = re.compile(r"^[a-z0-9_]{1,40}$")
_CACHE = {}


class ProfileError(Exception):
    """Профіль не знайдено або він пошкоджений."""


def _app_root():
    """Те саме, що settings.app_root (дублюється, щоб не створювати циклічний імпорт settings <-> profile)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(_PKG)


def user_dir():
    return os.path.join(_app_root(), "profiles")


def search_dirs():
    """Каталоги профілів у порядку пріоритету: [(мітка походження, шлях)] — лише наявні."""
    out = [("builtin", PROFILES_DIR), ("user", user_dir())]
    env = os.environ.get(ENV_DIR)
    if env:
        out.append(("env", env))
    return [(o, d) for o, d in out if os.path.isdir(d)]


def valid_id(profile_id):
    return isinstance(profile_id, str) and bool(_ID_RE.match(profile_id))


def path_of(profile_id, follow_renamed=True):
    """Шлях до файла профілю (перший знайдений у search_dirs) або None. Старий id (RENAMED) без власного файла -> новий."""
    if not valid_id(profile_id):
        return None
    for _origin, d in search_dirs():
        p = os.path.join(d, f"{profile_id}.json")
        if os.path.isfile(p):
            return p
    if follow_renamed and profile_id in RENAMED:
        return path_of(RENAMED[profile_id])
    return None


def canonical_id(profile_id):
    """Старий id без власного файла -> новий id (RENAMED); інакше без змін."""
    if profile_id in RENAMED and path_of(profile_id, follow_renamed=False) is None:
        return RENAMED[profile_id]
    return profile_id


def uses_legacy_orders_workbook(profile_id):
    """0.1.1: профіль працює з розширеним Excel-файлом заявок (контейнери, автооновлення файла) — ознака
    `orders_workbook: legacy` у профілі (успадковується через extends), а не конкретний id."""
    try:
        return load(profile_id).get("orders_workbook") == "legacy"
    except ProfileError:
        return False


def origin_of(profile_id):
    """'builtin' | 'user' | 'env' | None."""
    if not valid_id(profile_id):
        return None
    for origin, d in search_dirs():
        if os.path.isfile(os.path.join(d, f"{profile_id}.json")):
            return origin
    return None


def _read_raw(profile_id):
    p = path_of(profile_id)
    if p is None:
        raise ProfileError(profile_id)
    with open(p, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def format_ids():
    """Профілі, що ОПИСУЮТЬ формат вхідних файлів (власні `sources` або `detect`). Бізнес-профіль, що лише успадковує формат (`extends`) і змінює
    `business`, форматом не є: він не бере участі в автовизначенні формату за заголовками."""
    out = []
    for pid in available():
        try:
            raw = _read_raw(pid)
        except Exception:                                   # noqa: BLE001 — зламаний файл профілю пропускаємо (його покаже load())
            out.append(pid)
            continue
        if raw.get("extends") and "sources" not in raw and "detect" not in raw:
            continue
        out.append(pid)
    return out


def available():
    """Ідентифікатори профілів з усіх каталогів (без повторів, відсортовано)."""
    ids = set()
    for _origin, d in search_dirs():
        try:
            ids.update(f[:-5] for f in os.listdir(d) if f.endswith(".json") and valid_id(f[:-5]))
        except OSError:
            pass
    return sorted(ids)


_ROLES = ("zalyshky", "spysano", "dovidnyk", "zayavky")
# Мінімальні поля джерел (без них engine не зможе працювати): ідентифікатор поля, який має бути в sources.<роль>.fields
_REQUIRED_FIELDS = {"zalyshky": ("code", "ost_qty"), "spysano": ("code", "date", "qty"), "dovidnyk": ("code",),
                    "zayavky": ("code",)}
_ALIAS_LISTS = ("unit_kg", "flag_false", "currency_report_usd")


def _is_text_or_list(v):
    return isinstance(v, str) or (isinstance(v, (list, tuple)) and v and all(isinstance(x, str) for x in v))


def resolve_extends(data, _depth=0):
    """Профіль з ключем `extends` («успадковує» базовий): ролі (sources), яких він не описує, беруться з базового профілю;
    описані — замінюють базові. Розділи aliases об'єднуються, hierarchy / formats — поверх базових; detect — для описаних ролей
    власні ознаки, для решти — базові. Так профіль майстра імпорту може описати лише ті файли, які є в користувача."""
    base_id = data.get("extends") if isinstance(data, dict) else None
    if not base_id:
        return data
    if not valid_id(base_id):
        raise ProfileError(_L("extends: некоректний ідентифікатор «{base_id}»", base_id=base_id))
    if base_id == data.get("id") or _depth > 3:
        raise ProfileError(_L("extends: профіль не може успадковувати сам себе (або ланцюг завдовгий)"))
    out = copy.deepcopy(load(base_id))
    for k in ("id", "title", "format_version", "extends", "_comment"):
        if k in data:
            out[k] = data[k]
    for role, cfg in (data.get("sources") or {}).items():
        out["sources"][role] = copy.deepcopy(cfg)
    det = data.get("detect") or {}
    out.setdefault("detect", {})
    for k, v in det.items():
        out["detect"][k] = copy.deepcopy(v)
    if "order" not in det:
        out["detect"]["order"] = list((load(base_id).get("detect") or {}).get("order") or [])
    if data.get("aliases"):
        out["aliases"] = _merge_lists(copy.deepcopy(data["aliases"]), out.get("aliases") or {})
    for k in ("hierarchy", "formats"):
        if isinstance(data.get(k), dict):
            out[k] = {**(out.get(k) or {}), **data[k]}
    if isinstance(data.get("business"), dict):                  # 6.0: бізнес-правила: розділи накладаються поверх базових
        out["business"] = _merge_business(out.get("business") or {}, data["business"])
    return out


def _deep_merge(a, b):
    out = copy.deepcopy(a)
    for k, v in (b or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def _merge_business(base, extra):
    """Розділи business: names / settings / intermediary / currencies / lead_times / route — по ключах; payment.shares — замінюється цілком."""
    out = copy.deepcopy(base)
    for k, v in extra.items():
        if k == "payment" and isinstance(v, dict):
            out["payment"] = copy.deepcopy(v)
        elif isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


_STAGES = ("production", "sea", "hub", "road")
_EVENTS = ("order", "advance1_paid", "production", "shipment", "hub_arrival", "dispatch", "delivery")


def _days_ok(v, neg=False):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and (neg or v >= 0)


_NAME_KEY = re.compile(r"^[A-Z][A-Z0-9_]*$")
_ROUTE_IDS = ("sea_europe", "europe", "ukraine")


def validate_business(biz):
    """Перевірка секції `business` профілю (docs/BUSINESS.md). -> список помилок."""
    errs = []
    if not isinstance(biz, dict):
        return [_L("business: потрібен об'єкт")]
    names = biz.get("names")
    if names is not None:
        if not isinstance(names, dict):
            errs.append(_L("business.names: потрібен об'єкт"))
        else:
            for k, v in names.items():
                ok_val = isinstance(v, str) or (isinstance(v, dict) and v and all(isinstance(x, str) for x in v.values()))
                if not _NAME_KEY.match(str(k)) or not ok_val:
                    errs.append(_L("business.names.{k}: ключ — ВЕЛИКІ літери / цифри / «_», значення — текст", k=k))
    inter = biz.get("intermediary")
    if inter is not None:
        if not isinstance(inter, dict) or not isinstance(inter.get("enabled", False), bool):
            errs.append(_L("business.intermediary.enabled: має бути true або false"))
        elif "default_pct" in inter and not (isinstance(inter["default_pct"], (int, float)) and not isinstance(inter["default_pct"], bool)
                                             and 0 <= inter["default_pct"] <= 100):
            errs.append(_L("business.intermediary.default_pct: число 0–100"))
    pay = biz.get("payment")
    if pay is not None:
        sh = pay.get("shares") if isinstance(pay, dict) else None
        if not isinstance(sh, list) or not 1 <= len(sh) <= 3 or not all(isinstance(x, (int, float)) and not isinstance(x, bool) and x >= 0
                                                                        for x in sh):
            errs.append(_L("business.payment.shares: список із 1–3 невід'ємних чисел (частки частин оплати, %)"))
        elif abs(sum(sh) - 100.0) > 0.01:
            errs.append(_L("business.payment.shares: сума часток {p1:g} ≠ 100", p1=sum(sh)))
    cur = biz.get("currencies")
    if cur is not None:
        if not isinstance(cur, dict):
            errs.append(_L("business.currencies: потрібен об'єкт"))
        else:
            sup = cur.get("supported")
            if sup is not None and (not isinstance(sup, list) or not sup or not all(isinstance(c, str) and re.fullmatch(r"[A-Z]{3}", c)
                                                                                    for c in sup)):
                errs.append(_L("business.currencies.supported: непорожній список кодів ISO 4217 (3 великі літери)"))
            elif cur.get("default") is not None and sup and cur["default"] not in sup:
                errs.append(_L("business.currencies.default: «{p1}» немає серед supported", p1=cur["default"]))
            fx = cur.get("fx_rates")
            if fx is not None and (not isinstance(fx, dict) or any(v is not None and not (isinstance(v, (int, float)) and v > 0)
                                                                    for v in fx.values())):
                errs.append(_L("business.currencies.fx_rates: об'єкт «код: курс > 0 або null»"))
            if cur.get("symbols") is not None and (not isinstance(cur["symbols"], dict) or not all(isinstance(v, str) for v in cur["symbols"].values())):
                errs.append(_L("business.currencies.symbols: об'єкт «код: знак»"))
    lt = biz.get("lead_times")
    if lt is not None:
        if not isinstance(lt, dict):
            errs.append(_L("business.lead_times: об'єкт «параметр: кількість днів ≥ 0»"))
        else:
            if not all(_days_ok(v) for k, v in lt.items() if k not in ("by_group", "by_supplier")):
                errs.append(_L("business.lead_times: об'єкт «параметр: кількість днів ≥ 0»"))
            for k in ("by_group", "by_supplier"):
                sub = lt.get(k)
                if sub is not None and (not isinstance(sub, dict) or not all(
                        isinstance(v, dict) and all(_days_ok(x) for x in v.values()) for v in sub.values())):
                    errs.append(_L("business.lead_times.{k}: об'єкт «назва: {{параметр: днів ≥ 0}}»", k=k))
    routes = biz.get("routes")
    if routes is not None:
        if not isinstance(routes, dict):
            errs.append(_L("business.routes: потрібен об'єкт"))
        else:
            for rid, r in routes.items():
                st = r.get("stages") if isinstance(r, dict) else None
                if not valid_id(str(rid)) or not isinstance(st, list) or not st or any(s not in _STAGES for s in st) \
                        or ("hub" in st and "sea" not in st and "road" not in st):
                    errs.append(_L("business.routes.{rid}: потрібні stages — список із {p1}", rid=rid, p1=", ".join(_STAGES)))
                elif r.get("lead_times") is not None and not (isinstance(r["lead_times"], dict)
                                                              and all(_days_ok(v) for v in r["lead_times"].values())):
                    errs.append(_L("business.routes.{rid}.lead_times: об'єкт «параметр: днів ≥ 0»", rid=rid))
    if isinstance(pay, dict) and pay.get("parts") is not None:
        parts = pay["parts"]
        if not isinstance(parts, list) or not 1 <= len(parts) <= 3:
            errs.append(_L("business.payment.parts: список із 1–3 частин"))
        else:
            for i, part in enumerate(parts, 1):
                trg = part.get("trigger") if isinstance(part, dict) else None
                if not isinstance(part, dict) or (part.get("type") not in (None, "advance", "final", "lc")) or (
                        trg is not None and (not isinstance(trg, dict) or trg.get("event") not in _EVENTS or not _days_ok(trg.get("days", 0),
                                                                                                                       neg=True))):
                    errs.append(_L("business.payment.parts[{i}]: type — advance / final / lc; trigger.event — {p1}; trigger.days — ціле",
                                   i=i, p1=", ".join(_EVENTS)))
    mats = biz.get("materials")
    if mats is not None:
        if not isinstance(mats, dict):
            errs.append(_L("business.materials: потрібен об'єкт"))
        else:
            for mid, m in mats.items():
                if not valid_id(str(mid)) or str(mid) in ("foil", "both") or not isinstance(m, dict):
                    errs.append(_L("business.materials.{mid}: ідентифікатор [a-z0-9_] (не foil / both) і об'єкт", mid=mid))
                    continue
                for rk in ("thickness_regex", "width_regex"):
                    rx = (m.get("consolidation") or {}).get(rk)
                    if rx is not None:
                        try:
                            re.compile(rx)
                        except (re.error, TypeError) as exc:
                            errs.append(_L("business.materials.{mid}.consolidation.{rk}: помилка regex ({exc})", mid=mid, rk=rk, exc=exc))
                u = m.get("unit")
                if u is not None and (not isinstance(u, dict) or not isinstance(u.get("aliases", []), list)):
                    errs.append(_L("business.materials.{mid}.unit: об'єкт {{label, aliases: [...]}}", mid=mid))
    rt = biz.get("route")
    if rt is not None and (not isinstance(rt, dict) or (rt.get("default") is not None and not isinstance(rt["default"], str))):
        errs.append(_L("business.route.default: sea_europe | europe | ukraine"))
    if biz.get("settings") is not None and not isinstance(biz["settings"], dict):
        errs.append(_L("business.settings: потрібен об'єкт"))
    return errs


def validate(data, profile_id=None):
    """Перевірка структури профілю. -> список помилок (порожній — профіль придатний)."""
    errs = []
    if not isinstance(data, dict):
        return [_L("профіль «{profile_id}»: корінь має бути об'єктом", profile_id=profile_id)]
    pid = profile_id or data.get("id")
    if data.get("extends"):
        try:
            data = resolve_extends(data)
        except ProfileError as exc:
            return [_L("профіль «{pid}»: {exc}", pid=pid, exc=exc)]
    for key in ("id", "sources", "detect", "aliases"):
        if key not in data:
            errs.append(_L("немає розділу «{key}»", key=key))
    if errs:
        return [_L("профіль «{pid}»: {e}", pid=pid, e=e) for e in errs]
    if profile_id and data["id"] != profile_id:
        errs.append(_L("id у файлі = «{p1}», а файл називається «{profile_id}»", p1=data['id'], profile_id=profile_id))
    src = data["sources"]
    for role in _ROLES:
        cfg = src.get(role)
        if not isinstance(cfg, dict) or not isinstance(cfg.get("fields"), dict):
            errs.append(_L("sources.{role}.fields відсутній", role=role))
            continue
        fields = cfg["fields"]
        for need in _REQUIRED_FIELDS[role]:
            if need not in fields:
                errs.append(_L("sources.{role}.fields.{need} відсутній", role=role, need=need))
        for fid, spec in fields.items():
            if not _is_text_or_list(spec):
                errs.append(_L("sources.{role}.fields.{fid}: потрібен текст або непорожній список текстів", role=role, fid=fid))
        for fid in cfg.get("optional_fields", []):
            if fid not in fields:
                errs.append(_L("sources.{role}.optional_fields: «{fid}» немає серед fields", role=role, fid=fid))
        for k in ("header_row", "header_rows_count"):
            if k in cfg and (not isinstance(cfg[k], int) or isinstance(cfg[k], bool) or cfg[k] < 1):
                errs.append(_L("sources.{role}.{k}: потрібне ціле число ≥ 1", role=role, k=k))
    det = data["detect"]
    order = det.get("order")
    if not isinstance(order, list) or not order:
        errs.append(_L("detect.order: потрібен непорожній список ролей"))
    else:
        for role in order:
            if role not in _ROLES:
                errs.append(_L("detect.order: невідома роль «{role}»", role=role))
            elif not _is_text_or_list(det.get(role)):
                errs.append(_L("detect.{role}: потрібен непорожній список заголовків", role=role))
    h = data.get("hierarchy")
    if h is not None:
        if not isinstance(h, dict) or (h.get("separator") is not None and not str(h.get("separator")).strip()):
            errs.append(_L("hierarchy: separator має бути непорожнім текстом"))
        elif h.get("max_depth") is not None and not (isinstance(h["max_depth"], int) and 1 <= h["max_depth"] <= 7):
            errs.append(_L("hierarchy.max_depth: ціле 1–7 (обмеження Excel)"))
    if data.get("business") is not None:
        errs.extend(validate_business(data["business"]))
    fm = data.get("formats")
    if fm is not None:
        if not isinstance(fm, dict):
            errs.append(_L("formats: потрібен об'єкт"))
        else:
            for k, ok in (("decimal", ("auto", ",", ".")), ("default_decimal", (",", ".")),
                          ("date_order", ("auto", "DMY", "MDY")), ("default_date_order", ("DMY", "MDY"))):
                if k in fm and fm[k] not in ok:
                    errs.append(_L("formats.{k}: допустимо {p1}", k=k, p1=', '.join(ok)))
    al = data["aliases"]
    un = al.get("units")
    if un is not None:
        if not isinstance(un, dict) or not isinstance(un.get("units"), dict) or not un["units"]:
            errs.append(_L("aliases.units.units: потрібен непорожній об'єкт одиниць"))
        else:
            for uid, d in un["units"].items():
                f = d.get("factor") if isinstance(d, dict) else None
                if not isinstance(f, (int, float)) or isinstance(f, bool) or f <= 0:
                    errs.append(_L("aliases.units.units.{uid}.factor: потрібне число > 0", uid=uid))
                if not isinstance(d, dict) or not isinstance(d.get("names"), list):
                    errs.append(_L("aliases.units.units.{uid}.names: потрібен список", uid=uid))
            if un.get("base") not in un["units"]:
                errs.append(_L("aliases.units.base: має бути id одиниці з units"))
            elif un["units"][un["base"]].get("factor") != 1:
                errs.append(_L("aliases.units: коефіцієнт базової одиниці має дорівнювати 1"))
    for k in _ALIAS_LISTS:
        if k in al and not isinstance(al[k], list):
            errs.append(_L("aliases.{k}: потрібен список", k=k))
    for cur, words in (al.get("currency") or {}).items():
        if not isinstance(words, list):
            errs.append(_L("aliases.currency.{cur}: потрібен список", cur=cur))
    return [_L("профіль «{pid}»: {e}", pid=pid, e=e) for e in errs]


def _validate(data, profile_id):
    errs = validate(data, profile_id)
    if errs:
        raise ProfileError("; ".join(errs[:6]) + (_L(" (і ще {p1})", p1=len(errs) - 6) if len(errs) > 6 else ""))


def load(profile_id=None):
    """-> dict профілю (копія кешу не робиться: НЕ змінюйте повернене; для змін використовуйте copy.deepcopy)."""
    profile_id = canonical_id(profile_id or DEFAULT_ID)
    if not valid_id(profile_id):
        raise ProfileError(_L("некоректний ідентифікатор профілю «{profile_id}» (дозволено [a-z0-9_], до 40 символів)", profile_id=profile_id))
    if profile_id not in _CACHE:
        p = path_of(profile_id)
        if p is None:
            raise ProfileError(_L("профіль «{profile_id}» не знайдено (шукали: ", profile_id=profile_id)
                               + ", ".join(d for _o, d in search_dirs()) + _L("); доступні: ") + (", ".join(available()) or "—"))
        try:
            with open(p, "r", encoding="utf-8-sig") as fh:
                data = json.load(fh)
        except OSError as exc:
            raise ProfileError(_L("профіль «{profile_id}» не прочитано ({p1}): {exc}", profile_id=profile_id, p1=p, exc=exc)) from exc
        except ValueError as exc:
            raise ProfileError(_L("профіль «{profile_id}» пошкоджений ({exc})", profile_id=profile_id, exc=exc)) from exc
        try:
            resolved = resolve_extends(data)
        except ProfileError as exc:
            raise ProfileError(_L("профіль «{profile_id}»: {exc}", profile_id=profile_id, exc=exc)) from exc
        _validate(resolved, profile_id)
        _CACHE[profile_id] = resolved
    return _CACHE[profile_id]


MEMORY_IDS = set()


def register_memory(data):
    """Тимчасовий профіль лише в пам'яті (попередній перегляд майстра імпорту, тести): перевіряється, потрапляє в кеш і НЕ
    записується на диск. Ідентифікатор має бути вільним (не збігатися з файловим профілем). -> id."""
    pid = data.get("id")
    if not valid_id(pid):
        raise ProfileError(_L("некоректний ідентифікатор профілю «{pid}»", pid=pid))
    if path_of(pid) is not None:
        raise ProfileError(_L("ідентифікатор «{pid}» зайнятий файловим профілем", pid=pid))
    resolved = resolve_extends(data)
    _validate(resolved, pid)
    _CACHE[pid] = resolved
    MEMORY_IDS.add(pid)
    return pid


def forget_memory(pid):
    MEMORY_IDS.discard(pid)
    _CACHE.pop(pid, None)


def sources(profile_id=None):
    """Типові `sources` профілю (глибока копія — settings змінюють її)."""
    return copy.deepcopy(load(profile_id)["sources"])


def aliases(profile_id=None):
    """Аліаси профілю; без `profile_id` — об'єднані аліаси всіх профілів (розпізнавання)."""
    return load(profile_id)["aliases"] if profile_id else merged_aliases()


def describe(profile_id=None):
    """Короткий опис профілю для журналу / «Умови обробки»."""
    d = load(profile_id)
    return f"{d['id']} — {d.get('title', '')}".strip(" —")


def _merge_lists(a, b):
    """Об'єднання аліасів: списки — без повторів (порядок: спершу a), словники — рекурсивно."""
    if isinstance(a, dict) and isinstance(b, dict):
        out = dict(a)
        for k, v in b.items():
            out[k] = _merge_lists(out[k], v) if k in out else copy.deepcopy(v)
        return out
    if isinstance(a, list) and isinstance(b, list):
        return a + [x for x in b if x not in a]
    return a


def merged_aliases():
    """Аліаси ВСІХ доступних профілів (типовий — першим): так розпізнаються чужі клітинки (одиниці, валюти, маршрути, «ні»),
    навіть якщо файл підготовлено за іншим профілем. Для формул і шаблонів беруться аліаси конкретного профілю."""
    if "_merged" not in _CACHE:
        ids = [DEFAULT_ID] + [i for i in available() if i != DEFAULT_ID]
        out = {}
        for pid in ids:
            try:
                al = copy.deepcopy(load(pid)["aliases"])
            except ProfileError:
                continue            # пошкоджений профіль не ламає розпізнавання за іншими
            out = _merge_lists(out, al) if out else al
        _CACHE["_merged"] = out
    return _CACHE["_merged"]


def reset_cache():
    keep = {k: v for k, v in _CACHE.items() if k in MEMORY_IDS}      # тимчасові профілі в пам'яті не скидаємо
    _CACHE.clear()
    _CACHE.update(keep)
