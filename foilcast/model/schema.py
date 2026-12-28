"""Канонічна схема даних (SSOT, фаза 3): сутності, поля, типи, відповідність ідентифікаторам engine.

Канонічне ім'я поля — англійське, стабільне (`item_code`, `qty`, `request_date` …): воно використовується в JSON, у
рідних CSV/XLSX-шаблонах і в dataclass-записах `foilcast.model.records`. `engine_id` — ідентифікатор поля в профілі
вхідного формату (`sources.<роль>.fields`) і в engine (`code`, `ost_qty`, `date_req` …): engine не змінювався.

Типи полів: code | text | number | qty | price | money | percent | int | date | currency | unit | flag.
  qty — кількість у базовій одиниці (кг): множиться на коефіцієнт одиниці; price — ціна за одиницю: ділиться на нього.
Сутності й ролі engine: items -> dovidnyk, stock -> zalyshky, consumption -> spysano, orders -> zayavky.
"""
from collections import namedtuple

Field = namedtuple("Field", "name engine_id type required doc")
Entity = namedtuple("Entity", "id role fields label")

NUMERIC_TYPES = ("number", "qty", "price", "money", "percent", "int")
TEXT_NUMBER_ALLOW = {"money": ("currency",), "price": ("currency",), "percent": ("percent",),
                     "number": (), "qty": (), "int": ()}


def _f(name, engine_id, typ, required=False, doc=""):
    return Field(name, engine_id, typ, required, doc)


ENTITIES = {
    "items": Entity("items", "dovidnyk", (
        _f("item_code", "code", "code", True, "Item code: always text, leading zeros are kept"),
        _f("group_path", "group", "text", False, "Group/folder as a full path; the level separator is set in the profile (hierarchy.separator)"),
        _f("name", "name", "text", False, "Item name"),
        _f("price", "price", "price", False, "Price per unit of measure"),
        _f("currency", "currency", "currency", False, "Price currency (ISO 4217)"),
        _f("days_since_receipt", "days_in", "int", False, "Days since last receipt (cross-checked with the date in stock)"),
        _f("days_since_move", "days_move", "int", False, "Days since last movement (cross-checked with the date in stock)"),
    ), "Довідник номенклатури"),
    "stock": Entity("stock", "zalyshky", (
        _f("item_code", "code", "code", True),
        _f("name", "name", "text"),
        _f("group_path", "group", "text"),
        _f("last_move_date", "date_move", "date"),
        _f("last_receipt_date", "date_in", "date"),
        _f("unit", "unit", "unit", False, "Unit of the quantities; kg/t/g/lb … are converted to kg with an explicit factor (reported)"),
        _f("qty", "ost_qty", "qty", True, "Balance"),
        _f("unit_price", "ost_price", "price"),
        _f("amount", "ost_sum", "money"),
        _f("reserved_qty", "res_qty", "qty"),
        _f("reserved_amount", "res_sum", "money"),
        _f("free_qty", "free_qty", "qty"),
        _f("free_amount", "free_sum", "money"),
        _f("as_of", "as_of", "date", False, "Balance date (use it when the date is not in a column header as in the legacy profile)"),
        _f("warehouse", "warehouse", "text", False, "Warehouse; several rows of one code are summed"),
    ), "Залишки"),
    "consumption": Entity("consumption", "spysano", (
        _f("item_code", "code", "code", True),
        _f("date", "date", "date", True, "Write-off date"),
        _f("qty", "qty", "qty", True, "Written-off quantity"),
        _f("name", "name", "text"),
        _f("group_path", "group", "text"),
    ), "Списання (споживання)"),
    "orders": Entity("orders", "zayavky", (
        _f("item_code", "code", "code", True),
        _f("request_date", "date_req", "date", True),
        _f("name", "name", "text"),
        _f("qty_planned", "qty", "qty", True),
        _f("qty_actual", "qty_fact", "qty"),
        _f("total_amount", "total", "money", True),
        _f("balance", "balance", "money"),
        _f("currency", "currency", "currency"),
        _f("unit", "unit", "unit"),
        _f("supplier", "supplier", "text"),
        _f("adv1_amount", "adv1", "money"),
        _f("adv1_paid_date", "adv1_date", "date"),
        _f("adv2_amount", "adv2", "money"),
        _f("adv2_paid_date", "adv2_date", "date"),
        _f("rest_amount", "rest_sum", "money"),
        _f("rest_planned_date", "rest_date", "date"),
        _f("rest_paid_date", "rest_paid_date", "date"),
        _f("share1_pct", "share1", "percent"),
        _f("share2_pct", "share2", "percent"),
        _f("share3_pct", "share3", "percent"),
        _f("rest_days_after_port", "port_days", "int"),
        _f("production_date", "prod_date", "date"),
        _f("delivery_date", "delivery_date", "date"),
        _f("port_ship_date", "port_date", "date"),
        _f("hub_arrival_plan", "poland_plan", "date"),
        _f("hub_arrival_fact", "poland_fact", "date"),
        _f("eu_dispatch_date", "eu_dispatch", "date"),
        _f("arrived", "arrived", "flag", False, "Arrived flag: any non-empty value (✔, 1, yes, true, 是); false/0/no = not arrived"),
        _f("hs_code", "uktzed", "text"),
        _f("order_ref", "order_id1", "text"),
        _f("supplier_order_ref", "order_id2", "text"),
        _f("delivery_terms_1", "terms_sp", "text"),
        _f("delivery_terms_2", "terms_uk", "text"),
    ), "Заявки та оплати"),
}

ROLE_TO_ENTITY = {e.role: e.id for e in ENTITIES.values()}
ENTITY_ALIASES = {  # назви сутностей у JSON-пакеті / аркушах (будь-яка з них)
    "items": ("items", "item", "catalog", "dovidnyk", "master"),
    "stock": ("stock", "balances", "zalyshky", "inventory"),
    "consumption": ("consumption", "writeoffs", "write_offs", "spysano", "usage"),
    "orders": ("orders", "order", "zayavky", "purchases"),
}
NATIVE_PROFILE_ID = "foilcast_native"
EXAMPLE_CODES = ("EX-001", "EX-002", "EX-003")      # коди СИНТЕТИЧНИХ прикладів із шаблонів (templates.sample_dataset)


def entity_of_role(role):
    return ENTITIES[ROLE_TO_ENTITY[role]]


def field_types(role):
    """{engine_id: тип} для ролі engine (джерело для типізації клітинок текстових форматів)."""
    return {f.engine_id: f.type for f in entity_of_role(role).fields}


def canonical_to_engine(role):
    return {f.name: f.engine_id for f in entity_of_role(role).fields}


def engine_to_canonical(role):
    return {f.engine_id: f.name for f in entity_of_role(role).fields}


def required_engine_fields(role):
    return [f.engine_id for f in entity_of_role(role).fields if f.required]


def find_entity(key):
    """Ключ JSON/аркуша (будь-яка мова назви з ENTITY_ALIASES, регістр і пробіли не важливі) -> id сутності або None."""
    k = str(key or "").strip().casefold().replace(" ", "_").replace("-", "_")
    for eid, names in ENTITY_ALIASES.items():
        if k in names:
            return eid
    return None


# Нейтральні аліаси «рідного» формату (розпізнавання чужого тексту); об'єднуються з аліасами інших профілів
NATIVE_ALIASES = {
    "unit_kg": ["kg", "кг", "公斤", "千克", ""],
    "flag_false": ["no", "ні", "нет", "0", "false", "否", "不"],
    "match_mode": {"name": ["name"], "path": ["path"]},
    "null_values": ["-", "--", "n/a", "na", "null", "none", "无", "空"],
    "currency": {"USD": ["usd", "$", "us$", "us dollar"], "EUR": ["eur", "€", "euro"],
                 "CNY": ["cny", "rmb", "元", "人民币", "yuan", "renminbi"], "UAH": ["uah", "грн", "₴"]},
}


def native_profile():
    """Профіль «foilcast_native»: заголовок = канонічне ім'я поля, один рядок заголовків, аркуші = id сутностей.
    Генерується зі схеми — файл `foilcast/profiles/foilcast_native.json` має збігатися з цим результатом (перевіряє тест)."""
    from . import fieldlabels as FL
    sources = {}
    for e in ENTITIES.values():
        sources[e.role] = {
            "label": e.label, "sheet": e.id, "header_row": 1, "header_rows_count": 1,
            # канонічне ім'я + підписи uk / en / zh-CN: заголовок можна писати будь-якою з цих мов
            "fields": {f.engine_id: (FL.all_labels(e.id, f.name) if len(FL.all_labels(e.id, f.name)) > 1 else f.name)
                       for f in e.fields},
            "optional_fields": [f.engine_id for f in e.fields if not f.required],
        }
    sources["zayavky"]["required"] = False
    sources["zayavky"]["empty_code_check_fields"] = ["date_req", "name", "qty", "total", "adv1_date", "adv2_date",
                                                     "qty_fact", "port_date", "rest_paid_date"]
    def marks(entity, *names):
        out = []
        for n in names:
            out += FL.all_labels(entity, n)
        return out
    detect = {"order": ["zayavky", "spysano", "zalyshky", "dovidnyk"],
              "zayavky": marks("orders", "request_date"),
              "spysano": marks("consumption", "date"),
              "zalyshky": marks("stock", "qty", "unit_price", "reserved_qty", "free_qty", "last_receipt_date", "as_of"),
              "dovidnyk": marks("items", "price", "currency", "days_since_receipt", "group_path", "name")}
    return {
        "_comment": "Нейтральний («рідний») формат FoilCast: заголовок колонки = канонічне ім'я поля, один рядок заголовків, "
                    "аркуші/ключі JSON = id сутностей (items, stock, consumption, orders). ЗГЕНЕРОВАНО зі схеми "
                    "(foilcast/model/schema.py): tools/gen_native_profile.py — не редагуйте вручну; для своєї системи "
                    "скопіюйте example_ua_two_row.json.",
        "id": NATIVE_PROFILE_ID,
        "title": "FoilCast native (neutral field names)",
        "format_version": 1,
        "sources": sources,
        "detect": detect,
        "hierarchy": {"separator": "/", "root": "", "max_depth": 7},
        "formats": {"decimal": "auto", "default_decimal": ".", "date_order": "auto", "default_date_order": "DMY"},
        "aliases": NATIVE_ALIASES,
    }
