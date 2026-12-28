"""Типізовані записи канонічної моделі (фаза 3): Item, StockRow, ConsumptionRow, Order, PaymentPart, Dataset.

Це «паспорт» даних: після імпорту будь-якого формату (XLSX/CSV/JSON/ODS/буфер) дані зводяться до цих записів. Використання:
перевірки імпорту (`foilcast.model.validate`), експорт у рідний формат (`foilcast.model.export`), тести еквівалентності
форматів. Engine розрахунків працює з тими самими даними через профіль вхідного формату (його контракт не змінено).
Значення вже нормалізовані: коди — текст, кількості — у базовій одиниці (кг), дати — datetime, відсутнє — None.
"""
import dataclasses
import datetime as dt
from dataclasses import dataclass, field
from typing import List, Optional

from . import schema

PART_KINDS = ("adv1", "adv2", "rest")


@dataclass
class Item:
    item_code: str
    name: Optional[str] = None
    group_path: Optional[str] = None
    price: Optional[float] = None
    currency: Optional[str] = None
    days_since_receipt: Optional[int] = None
    days_since_move: Optional[int] = None
    row: Optional[int] = None             # рядок у джерелі (для повідомлень)


@dataclass
class StockRow:
    item_code: str
    qty: Optional[float] = None
    name: Optional[str] = None
    group_path: Optional[str] = None
    last_move_date: Optional[dt.datetime] = None
    last_receipt_date: Optional[dt.datetime] = None
    unit: Optional[str] = None
    unit_price: Optional[float] = None
    amount: Optional[float] = None
    reserved_qty: Optional[float] = None
    reserved_amount: Optional[float] = None
    free_qty: Optional[float] = None
    free_amount: Optional[float] = None
    as_of: Optional[dt.datetime] = None
    warehouse: Optional[str] = None
    row: Optional[int] = None


@dataclass
class ConsumptionRow:
    item_code: str
    date: Optional[dt.datetime] = None
    qty: Optional[float] = None
    name: Optional[str] = None
    group_path: Optional[str] = None
    row: Optional[int] = None


@dataclass
class PaymentPart:
    """Частина оплати замовлення: adv1 (1-ша), adv2 (2-га), rest (завершальна)."""
    kind: str
    share_pct: Optional[float] = None
    amount: Optional[float] = None
    planned_date: Optional[dt.datetime] = None
    paid_date: Optional[dt.datetime] = None

    @property
    def paid(self):
        return self.paid_date is not None


@dataclass
class Order:
    item_code: str
    request_date: Optional[dt.datetime] = None
    name: Optional[str] = None
    qty_planned: Optional[float] = None
    qty_actual: Optional[float] = None
    total_amount: Optional[float] = None
    balance: Optional[float] = None
    currency: Optional[str] = None
    unit: Optional[str] = None
    supplier: Optional[str] = None
    adv1_amount: Optional[float] = None
    adv1_paid_date: Optional[dt.datetime] = None
    adv2_amount: Optional[float] = None
    adv2_paid_date: Optional[dt.datetime] = None
    rest_amount: Optional[float] = None
    rest_planned_date: Optional[dt.datetime] = None
    rest_paid_date: Optional[dt.datetime] = None
    share1_pct: Optional[float] = None
    share2_pct: Optional[float] = None
    share3_pct: Optional[float] = None
    rest_days_after_port: Optional[int] = None
    production_date: Optional[dt.datetime] = None
    delivery_date: Optional[dt.datetime] = None
    port_ship_date: Optional[dt.datetime] = None
    hub_arrival_plan: Optional[dt.datetime] = None
    hub_arrival_fact: Optional[dt.datetime] = None
    eu_dispatch_date: Optional[dt.datetime] = None
    arrived: Optional[str] = None
    hs_code: Optional[str] = None
    order_ref: Optional[str] = None
    supplier_order_ref: Optional[str] = None
    delivery_terms_1: Optional[str] = None
    delivery_terms_2: Optional[str] = None
    row: Optional[int] = None

    @property
    def parts(self) -> List[PaymentPart]:
        """Три частини оплати (1-ша, 2-га, завершальна) зі значень рядка."""
        return [
            PaymentPart("adv1", self.share1_pct, self.adv1_amount, None, self.adv1_paid_date),
            PaymentPart("adv2", self.share2_pct, self.adv2_amount, None, self.adv2_paid_date),
            PaymentPart("rest", self.share3_pct, self.rest_amount, self.rest_planned_date, self.rest_paid_date),
        ]


RECORD_CLASSES = {"items": Item, "stock": StockRow, "consumption": ConsumptionRow, "orders": Order}


@dataclass
class Dataset:
    """Усі чотири сутності разом + метадані імпорту. `as_of` — дата залишків (з колонки або заголовка)."""
    items: List[Item] = field(default_factory=list)
    stock: List[StockRow] = field(default_factory=list)
    consumption: List[ConsumptionRow] = field(default_factory=list)
    orders: List[Order] = field(default_factory=list)
    as_of: Optional[dt.datetime] = None
    meta: dict = field(default_factory=dict)

    def rows(self, entity_id):
        return getattr(self, entity_id)

    def counts(self):
        return {e: len(getattr(self, e)) for e in RECORD_CLASSES}


def record_fields(entity_id):
    """Імена полів запису (без службового `row`)."""
    return [f.name for f in dataclasses.fields(RECORD_CLASSES[entity_id]) if f.name != "row"]


def record_from_dict(entity_id, d, row=None):
    """dict з канонічними іменами -> запис; невідомі ключі ігноруються (повертаються другим значенням)."""
    cls = RECORD_CLASSES[entity_id]
    names = {f.name for f in dataclasses.fields(cls)}
    kw = {k: v for k, v in d.items() if k in names}
    extra = sorted(k for k in d if k not in names)
    if row is not None:
        kw["row"] = row
    return cls(**kw), extra


def check_schema_matches_records():
    """Самоперевірка SSOT: поля dataclass-ів = поля схеми (викликається тестом)."""
    errs = []
    for eid, ent in schema.ENTITIES.items():
        schema_names = [f.name for f in ent.fields]
        rec = record_fields(eid)
        if eid == "orders":
            rec = [n for n in rec]
        if sorted(schema_names) != sorted(rec):
            errs.append((eid, sorted(set(schema_names) ^ set(rec))))
    return errs
