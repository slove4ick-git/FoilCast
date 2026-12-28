"""Ідентифікатори й терміни (SSOT, фаза 2).

Правило: engine ухвалює рішення за ІДЕНТИФІКАТОРАМИ (sheet.summary, state.in_transit_sea, material.lak …), а не за
текстом. Текст — лише відображення: його дає каталог мови `foilcast/locales/<мова>.json`; а розпізнавання чужого
тексту (клітинки вхідних файлів, власні файли попередніх звітів) іде через аліаси: усі мови каталогів + профіль
вхідного формату (`foilcast/profiles/*.json`).

Каталог містить лише терміни з ідентифікаторами. Решта текстів (інтерфейс, пояснення, повідомлення) — фаза 5 (tr()).
Зараз є мова uk; додати мову = додати файл `locales/<мова>.json` (ключі ті самі) — розпізнавання підхопить її саме.

Старі константи (ST_REQUEST, PART1 …) збережено як текст поточної мови — для сумісності й тестів.
"""
import json
import os
import re

from foilcast import i18n as _i18n
from foilcast.i18n import _L

from . import profile as _profile

_PKG = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LOCALES_DIR = os.path.join(_PKG, "locales")
DEFAULT_LANG = "uk"
_CAT = {}


# ------------------------------------------------------------------------------------------------ каталоги мов
def _load_all():
    if _CAT:
        return
    try:
        names = sorted(f for f in os.listdir(LOCALES_DIR) if f.endswith(".json") and not f.startswith("_"))
    except OSError:
        names = []
    for f in names:
        with open(os.path.join(LOCALES_DIR, f), "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
        _CAT[f[:-5]] = {k: v for k, v in data.items() if not k.startswith("_")}
    if DEFAULT_LANG not in _CAT:
        raise RuntimeError(f"каталог мови «{DEFAULT_LANG}» не знайдено в {LOCALES_DIR}")


def languages():
    _load_all()
    return sorted(_CAT)


def set_language(code):
    """Мова відображення термінів (звіти, назви аркушів) = мова ЗВІТУ в i18n. Розпізнавання завжди йде за всіма мовами."""
    _load_all()
    lang = _i18n.normalize_lang(code, allow_pseudo=True)
    if lang != _i18n.PSEUDO and lang.replace("-", "_") not in {c for c in _CAT}:
        raise ValueError(f"мову «{code}» не знайдено (є: {', '.join(sorted(_CAT))})")
    _i18n.set_language(lang, "report", allow_pseudo=True)


def language():
    return _i18n.report_lang()


def label(key, **fmt):
    """Текст терміна за ключем у поточній мові (запасний варіант — uk; нема й там — сам ключ)."""
    _load_all()
    lang = _i18n.report_lang()
    cat = _CAT.get("en" if lang == _i18n.PSEUDO else lang.replace("-", "_"), {})
    txt = cat.get(key)
    if txt is None:
        txt = _CAT[DEFAULT_LANG].get(key, key)
    if lang == _i18n.PSEUDO:
        txt = _i18n._pseudo(txt)
    return _i18n.apply_names(txt.format(**fmt) if fmt else txt)


def label_in(key, lang):
    """Текст терміна МОВОЮ `lang` незалежно від мови звіту (для артефактів із фіксованою мовою: застарілі книги, шаблон виключень)."""
    _load_all()
    cat = _CAT.get(_i18n.normalize_lang(lang).replace("-", "_"), {})
    return _i18n.apply_names(cat.get(key) or _CAT[DEFAULT_LANG].get(key, key))


def labels(key):
    """Усі тексти терміна в усіх мовах (для розпізнавання), без повторів, у стабільному порядку."""
    _load_all()
    out = []
    for code in sorted(_CAT):
        t = _CAT[code].get(key)
        for v in (_i18n.name_variants(t) if t is not None else []):       # назви профілю — у кожній мові
            if v not in out:
                out.append(v)
    return out


def norm(v):
    """Нормалізація для порівняння: пробіли, nbsp, регістр."""
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\xa0", " ").replace("\u202f", " ")).strip().casefold()


def is_label(key, text):
    """Текст збігається (без регістру й зайвих пробілів) з терміном `key` у будь-якій мові?"""
    t = norm(text)
    return bool(t) and any(norm(x) == t for x in labels(key))


def starts_with_label(key, text):
    t = norm(text)
    return bool(t) and any(t.startswith(norm(x)) for x in labels(key))


def contains_label(key, text):
    t = norm(text)
    return bool(t) and any(norm(x) in t for x in labels(key))


def ends_with_label(key, text):
    t = norm(text)
    return bool(t) and any(t.endswith(norm(x)) for x in labels(key))


# ------------------------------------------------------------------------------------------------ аркуші
def sheet(sid):
    """Назва аркуша за ідентифікатором (мова звіту), гарантовано допустима для Excel (≤ 31 символ, без заборонених знаків)."""
    return safe_sheet_name(label("sheet." + sid))


def sheet_aliases(sid):
    return labels("sheet." + sid)


def find_sheet_name(sheetnames, sid, extra=()):
    """Фактична назва аркуша в книзі для ідентифікатора `sid` (будь-яка мова каталогів + `extra`) або None."""
    wanted = {norm(x) for x in list(sheet_aliases(sid)) + [e for e in extra if e]}
    for name in sheetnames:
        if norm(name) in wanted:
            return name
    return None


def has_sheet(wb_or_names, sid, extra=()):
    names = getattr(wb_or_names, "sheetnames", wb_or_names)
    return find_sheet_name(names, sid, extra) is not None


def get_sheet(wb, sid, extra=()):
    n = find_sheet_name(wb.sheetnames, sid, extra)
    return wb[n] if n is not None else None


# ------------------------------------------------------------------------------------------------ стани партії
S_REQUEST, S_PRODUCTION, S_SUPPLIER = "request", "in_production", "supplier_stock"
S_SEA, S_EU, S_ARRIVED = "in_transit_sea", "in_transit_eu", "arrived"
S_AWAIT = "awaiting_eu"                  # 0.7.0: у хабі, чекає транспорту Європою
S_TRANSIT = "in_transit"                 # пливе + їде Європою разом (картка «Огляду»; старий макет колонок)
S_FORECAST = "forecast"                  # псевдо-стан платежів із прогнозу закупівель
STATES = (S_REQUEST, S_PRODUCTION, S_SUPPLIER, S_SEA, S_AWAIT, S_EU, S_ARRIVED)
TRANSIT_STATES = (S_SEA, S_AWAIT, S_EU, S_TRANSIT)


def _state_titles(settings):
    """{id колонки зведення: її назва} — стан партії = id колонки, у яку потрапила кількість (назву можна перейменувати)."""
    cols = ((settings or {}).get("zayavky") or {}).get("columns") or []
    return {c["id"]: c["title"] for c in cols if c.get("id") and c.get("title")}


def has_label(key):
    _load_all()
    _load_all()
    return key in _CAT[DEFAULT_LANG]


def state_label(sid, settings=None):
    """Відображувана назва стану: назва колонки зі settings (її можна перейменувати), інакше — каталог, інакше — id."""
    t = _state_titles(settings).get(sid)
    if t:
        return t
    return label("state." + sid) if has_label("state." + sid) else str(sid)


def state_id(text, settings=None):
    """Назва стану (будь-яка мова, або назва колонки з settings) -> ідентифікатор або None."""
    t = norm(text)
    if not t:
        return None
    for sid in STATES + (S_TRANSIT, S_FORECAST):
        if is_label("state." + sid, text):
            return sid
    for sid, title in _state_titles(settings).items():
        if norm(title) == t:
            return sid
    return None


def is_transit(state):
    return state in TRANSIT_STATES


# ------------------------------------------------------------------------------------------------ види оплат
PART_IDS = ("adv1", "adv2", "rest")


def part_label(pid, settings=None):
    """Назва виду оплати: з settings.zayavky.payment_types (її можна перейменувати), інакше — каталог, інакше — id."""
    for pt in (((settings or {}).get("zayavky") or {}).get("payment_types") or []):
        if pt.get("id") == pid and pt.get("title"):
            return pt["title"]
    return label("part." + pid) if has_label("part." + pid) else str(pid)


def part_id(text, settings=None):
    """Вид оплати (id, або назва в будь-якій мові, або назва з settings) -> id або None."""
    t = norm(text)
    if not t:
        return None
    if t in PART_IDS:
        return t
    for pid in PART_IDS:
        if is_label("part." + pid, text):
            return pid
    for pt in (((settings or {}).get("zayavky") or {}).get("payment_types") or []):
        if norm(pt.get("title")) == t and pt.get("id"):
            return pt["id"]
    return None


# ------------------------------------------------------------------------------------------------ джерела даних
SOURCE_IDS = ("zalyshky", "spysano", "dovidnyk", "zayavky", "system_date")


def source_id(text, settings=None):
    """Назва джерела (поле Problem.source: підпис картки зі settings або термін каталогу) -> id або None."""
    t = norm(text)
    if not t:
        return None
    for sid, cfg in (((settings or {}).get("sources")) or {}).items():
        if norm(cfg.get("label")) == t:
            return sid
    for sid in SOURCE_IDS:
        if is_label("source." + sid, text):
            return sid
    return None


# ------------------------------------------------------------------------------------------------ джерело рядка платежу
SRC_REQUEST, SRC_FORECAST = "request", "forecast"


def row_source_label(src):
    return label("rowsrc." + str(src))


def row_source_id(text):
    """Підпис джерела (будь-яка мова) -> request | forecast; порожньо -> request; невідоме -> None."""
    if not norm(text):
        return SRC_REQUEST
    for sid in (SRC_REQUEST, SRC_FORECAST):
        if is_label("rowsrc." + sid, text):
            return sid
    return None


# ------------------------------------------------------------------------------------------------ матеріали й файли
MATERIALS = ("foil", "lak")


def material_label(mid):
    return label("material." + mid)


def material_id(text):
    for mid in MATERIALS + ("total",):
        if is_label("material." + mid, text):
            return mid
    return None


def material_of_filename(basename):
    """Ім'я файла результату -> 'lak' (є суфікс лаків у будь-якій мові) або 'foil'."""
    b = norm(basename)
    return "lak" if any(norm(x) in b for x in labels("file.lak_suffix")) else "foil"


def is_summary_filename(basename):
    return any(norm(basename).endswith(norm(x) + ".xlsx") for x in labels("file.summary_suffix"))


# ------------------------------------------------------------------------------------------------ важливі попередження
class SeriousWarning(str):
    """Попередження високої важливості (GUI показує його банером). Це str: у списках і JSON поводиться як текст."""


def serious_warning(msg):
    return SeriousWarning(f"{label('warn.serious_prefix')}: {msg}")


def is_serious(w):
    if isinstance(w, SeriousWarning):
        return True
    t = str(w)
    return any(t.startswith(p) for p in labels("warn.serious_prefix"))


# ------------------------------------------------------------------------------------------------ тип-обгортки з ID
class Tagged(str):
    """Текст для показу + `.kind` (ідентифікатор для рішень). Це str: у списках, JSON і f-рядках — просто текст."""
    kind = None

    def __new__(cls, text, kind=None):
        o = super().__new__(cls, text)
        o.kind = kind
        return o


class TodaySrc(Tagged):
    """Пояснення «звідки дата звіту»: `.kind` = settings | stock | system."""
    kind = "system"


class MarkupSrc(Tagged):
    """Звідки % націнки: `.kind` = default | code | folder."""
    kind = "default"


def kind_of(obj, default=None):
    return getattr(obj, "kind", default)


# ------------------------------------------------------------------------------------------------ розпізнавання чужого тексту
def _al(profile_id=None):
    return _profile.aliases(profile_id)


def is_false_flag(text, profile_id=None):
    """Значення «неактивно»: ні / нет / no / 0 / false (за профілем)."""
    return norm(text) in {norm(x) for x in _al(profile_id).get("flag_false", [])}


def match_mode(text, profile_id=None):
    """«назва папки» / «повний шлях» -> 'name' / 'path' (порожнє й невідоме -> 'name')."""
    t = norm(text)
    for mid, words in (_al(profile_id).get("match_mode") or {}).items():
        if t in {norm(x) for x in words}:
            return mid
    return "name"


_NULL_CACHE = {}


def null_values():
    """Нормалізовані (casefold) позначки «значення немає» у числових і датових колонках текстових файлів: «-», «N/A», «无» …
    (об'єднані за всіма профілями). Читаються як ПОРОЖНЄ і звітуються."""
    merged = _profile.merged_aliases()
    cached = _NULL_CACHE.get("n")
    if cached is None or cached[0] is not merged:
        cached = _NULL_CACHE["n"] = (merged, frozenset(norm(x) for x in merged.get("null_values", []) if norm(x)))
    return cached[1]


_UT_CACHE = {}


def unit_table():
    """Таблиця одиниць маси (об'єднана за всіма профілями): множники до кг, розпізнавання «公斤», «т», «lb» …"""
    from ..model.values import UnitTable
    spec = _profile.merged_aliases().get("units")
    cached = _UT_CACHE.get("t")
    if cached is None or cached[0] is not spec:          # перевірка за ідентичністю об'єкта (id() після GC може повторитися)
        cached = _UT_CACHE["t"] = (spec, UnitTable(spec))
    return cached[1]


def unit_kg_values(profile_id=None):
    return list(_al(profile_id).get("unit_kg", []))


def parse_currency(text, profile_id=None):
    """'USD'/'$'/'долар' -> 'USD'; 'EUR'/'€'/'євро' -> 'EUR'; 'грн' -> 'UAH'; порожньо -> None; інше -> рядок як є."""
    t = re.sub(r"\s+", "", str(text or "")).strip().casefold()
    if not t:
        return None
    for cur, words in (_al(profile_id).get("currency") or {}).items():
        if t in {re.sub(r"\s+", "", x).casefold() for x in words}:
            return cur
    return str(text).strip()


def title_mentions_currency(title, cur, profile_id=None):
    """У заголовку колонки згадано валюту `cur` (€ / євро / евро для EUR)?"""
    t = norm(title)
    return any(norm(x) in t for x in (_al(profile_id).get("currency_title_contains") or {}).get(cur, []))


def is_report_currency_usd(sign, profile_id=None):
    """Знак валюти звіту з налаштувань — це долар?"""
    return norm(sign) in {norm(x) for x in _al(profile_id).get("currency_report_usd", [])}


ROUTE_SEA, ROUTE_EU, ROUTE_UA = "sea_europe", "europe", "ukraine"
ROUTES = (ROUTE_SEA, ROUTE_EU, ROUTE_UA)


# 0.7.0: маршрути — конфігурація. Етапи: production (виготовлення), sea (морем), hub (хаб / перевалка, напр. Польща), road
# (автотранспортом). Стани партії після оплати 2-ї частини: sea → «пливе»; hub → «Очікує транспорту…»; road → «їде Європою».
# Профіль додає / змінює маршрути: business.routes = {id: {label, stages, aliases, lead_times}} (docs/BUSINESS.md).
STAGES = ("production", "sea", "hub", "road")
_ROUTES_DEFAULT = {ROUTE_SEA: {"stages": ["production", "sea", "hub", "road"]},
                   ROUTE_EU: {"stages": ["production", "road"]},
                   ROUTE_UA: {"stages": ["production", "road"]}}
_ROUTES = {k: dict(v) for k, v in _ROUTES_DEFAULT.items()}


def set_routes(spec=None):
    """Маршрути поточного запуску: типові + з профілю / налаштувань (`routes`). -> {id: опис}."""
    _ROUTES.clear()
    _ROUTES.update({k: dict(v) for k, v in _ROUTES_DEFAULT.items()})
    for rid, d in (spec or {}).items():
        if not isinstance(d, dict) or str(rid).startswith("_"):
            continue
        cur = dict(_ROUTES.get(rid, {}))
        cur.update(d)
        cur["stages"] = [s for s in (cur.get("stages") or ["production", "road"]) if s in STAGES]
        _ROUTES[str(rid)] = cur
    return dict(_ROUTES)


def routes():
    return dict(_ROUTES)


def route_stages(rid):
    return list((_ROUTES.get(rid) or _ROUTES_DEFAULT[ROUTE_SEA])["stages"])


def route_has_hub(rid):
    """Маршрут із хабом (перевалкою): після моря — «Очікує транспорту…», доки немає фактичної дати відправлення далі."""
    return "hub" in route_stages(rid)


def route_first_leg(rid):
    """Перша ділянка після виготовлення: 'sea' або 'road' (для станів «пливе» / «їде»)."""
    st = route_stages(rid)
    return "sea" if "sea" in st else "road"


def route_lead_times(rid):
    """Строки маршруту (production_days, transit_days …), якщо профіль їх задає."""
    return dict((_ROUTES.get(rid) or {}).get("lead_times") or {})


def route_label(rid):
    d = (_ROUTES.get(rid) or {}).get("label")
    if isinstance(d, dict):
        lg = _i18n.report_lang()
        return d.get(lg) or d.get("en") or next(iter(d.values()))
    if isinstance(d, str) and d:
        return d
    return label("route." + rid) if has_label("route." + rid) else str(rid)


def route_markers(profile_id=None):
    """Перші ознаки маршрутів для формул Excel (SEARCH не залежить від регістру): {'sea': 'мор', 'ua': …, 'eu': …}."""
    r = _al(profile_id).get("route") or {}
    first = lambda xs: (xs or [""])[0]
    return {"sea": first(r.get("sea_if_contains")), "ua": first((r.get("ua") or {}).get("contains")),
            "eu": first((r.get("eu") or {}).get("contains"))}


def parse_route(text, profile_id=None):
    """Маршрут із клітинки -> sea_europe / europe / ukraine. Порожньо або нерозпізнано -> sea_europe (основний випадок)."""
    r = _al(profile_id).get("route") or {}
    t = re.sub(r"\s+", " ", str(text or "")).strip().casefold()
    if t in _ROUTES:                                  # 6.0: профіль задає маршрут ідентифікатором (business.route.default)
        return t
    for rid, d in _ROUTES.items():                    # 0.7.0: маршрути профілю — за назвою або синонімами
        names = [x for x in ([d.get("label")] if isinstance(d.get("label"), str) else list((d.get("label") or {}).values()))
                 + list(d.get("aliases") or []) if x]
        if t and any(t == str(x).strip().casefold() for x in names):
            return rid
    if t and not any(m in t for m in r.get("sea_if_contains", [])):
        for rid, key in ((ROUTE_UA, "ua"), (ROUTE_EU, "eu")):
            spec = r.get(key) or {}
            if any(m in t for m in spec.get("contains", [])) or t in spec.get("equals", []):
                return rid
    return ROUTE_SEA


# ------------------------------------------------------------------------------------------------ динамічні константи (текст мови ЗВІТУ)
# Значення обчислюються ПРИ ДОСТУПІ (`terms.ST_REQUEST`, `from .terms import FORECAST_LEGEND`), а не при імпорті: мова звіту
# визначається налаштуваннями вже після імпорту модуля.
def _states():
    return tuple(label("state." + k) for k in ("request", "in_production", "supplier_stock", "in_transit_sea", "awaiting_eu", "in_transit_eu",
                                               "arrived"))


_DYNAMIC = {
    "ST_REQUEST": lambda: label("state.request"), "ST_PRODUCTION": lambda: label("state.in_production"),
    "ST_SUPPLIER": lambda: label("state.supplier_stock"), "ST_SEA": lambda: label("state.in_transit_sea"),
    "ST_EU": lambda: label("state.in_transit_eu"), "ST_AWAIT": lambda: label("state.awaiting_eu"), "ST_ARRIVED": lambda: label("state.arrived"),
    "STATE_TITLES": _states, "ST_TRANSIT": lambda: label("state.in_transit"),
    "PART1": lambda: label("part.adv1"), "PART2": lambda: label("part.adv2"), "PART_FINAL": lambda: label("part.rest"),
    "PART3": lambda: label("part.rest_sum"),
    "PARTS": lambda: (label("part.adv1"), label("part.adv2"), label("part.rest")),
    "DUE": lambda: _L("До оплати"), "OVERDUE": lambda: _L("Прострочено"), "PAY_TO": lambda: _L("Кому платити"),
    "ACCOUNT": lambda: _L("Рахунок / реквізити для оплати"), "NEXT_STEP": lambda: _L("Що далі"), "STATUS": lambda: _L("Статус"),
    "FORECAST_LEGEND": lambda: _L("Сірий курсив — прогноз (дата або сума ще не фактичні)"),
    "ACCOUNTING_SHEET": lambda: label("sheet.accounting"),
}


def __getattr__(name):
    f = _DYNAMIC.get(name)
    if f is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    return f()


# Контейнер: заголовки колонок застарілого файла заявок (частина його формату) — не перекладаються
CONTAINER_NO = "№ контейнера"
CONTAINER_SUM = "Сума контейнера"

# Кольори — однакові у файлі заявок і у звіті
C_INPUT, C_FORMULA, C_EDITABLE = "FFF2CC", "EDEDED", "FCE4D6"
C_ERROR, C_ERROR_FONT = "FFC7CE", "9C0006"
C_OK, C_OK_FONT = "E2EFDA", "375623"
C_WARN = "FFEB9C"
C_FORECAST_FONT = "808080"


# ------------------------------------------------------------------------------------------------ назви аркушів Excel
_SHEET_FORBIDDEN = re.compile(r"[\[\]:*?/\\]")


def safe_sheet_name(name):
    """Допустима назва аркуша Excel: без [ ] : * ? / \\, не починається/не закінчується апострофом, ≤ 31 символу (без дублювання за
    регістром не перевіряється — це робить книга). Кожна мова має ПЕРЕВІРЕНИЙ набір назв (тест); це страховка для довільних значень."""
    s = _SHEET_FORBIDDEN.sub("_", str(name or "")).strip().strip("'")
    return (s or "_")[:31]


# ------------------------------------------------------------------------------------------------ валюти (з профілю / налаштувань)
_CUR = {"supported": ("USD", "EUR", "UAH"), "symbols": {"USD": "$", "EUR": "€", "UAH": "грн"}, "default": "USD"}


def set_currencies(spec=None, default=None):
    """Підтримувані валюти, їх знаки й валюта за замовчуванням (`settings.currencies`, `zayavky.currency_default`). Порядок списку —
    порядок колонок і планів оплат. Курси задає користувач (`zayavky.fx_rates`), мережевих запитів немає."""
    spec = spec or {}
    sup = tuple(str(c).strip().upper() for c in (spec.get("supported") or _CUR["supported"]) if str(c).strip())
    sym = dict(_CUR["symbols"])
    sym.update({str(k).upper(): str(v) for k, v in (spec.get("symbols") or {}).items()})
    dflt = str(default or spec.get("default") or (sup[0] if sup else "USD")).upper()
    _CUR["supported"], _CUR["symbols"], _CUR["default"] = sup, sym, dflt
    return dict(_CUR)


def currencies():
    """Підтримувані валюти (кортеж кодів ISO 4217) у порядку профілю."""
    return tuple(_CUR["supported"])


def cur_symbol(cur):
    """Знак валюти (профіль), інакше сам код."""
    return _CUR["symbols"].get(str(cur or "").upper(), cur)


def default_currency():
    """Валюта за замовчуванням для партій без валюти (`zayavky.currency_default`)."""
    return _CUR["default"]


# ------------------------------------------------------------------------------------------------ прапорці бізнес-правил профілю
_FLAGS = {"markup": False}


def set_flags(**flags):
    """Прапорці бізнес-правил поточного запуску (з профілю): markup — посередник увімкнено."""
    _FLAGS.update(flags)
    return dict(_FLAGS)


def markup_enabled():
    return bool(_FLAGS.get("markup"))


def sup_suffix():
    """Суфікс «(посередник - виробник)» у назвах колонок сум; без посередника — порожньо."""
    return "(@@INT_SUPPLIER@@)" if _FLAGS.get("markup") else ""
