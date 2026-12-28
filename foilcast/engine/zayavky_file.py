"""Оновлення вхідного файла «Заявки та оплати» до формату 1.20.0 (СИНХРОННО з правилами engine).

1.20.0: + «Фактична дата прибуття в Польщу», «Фактична дата відправлення Європою»; валюта USD / EUR / UAH;
маршрут «Україна»; маршрут без постачальника — порожньо (програма визначає за папкою «Группа ТМЦ»).

1.19.0: нові колонки — УКТЗЕД код, Країна і Контракт (з довідника «Постачальники»), Маршрут доставки (з довідника:
«Море + Європа» / «Європа»), Умови доставки Постачальник - посередник, Ідентифікатори замовлення 1/2, Од. виміру,
Ціна за од. виміру (= сума / планова кількість), Валюта (USD/EUR), Планова дата доставки в Польщу, Умови доставки
посередник - компанія; лист «Параметри» — курс EUR → USD. Колонки впорядковано за блоками (див. COLS / BLOCKS).

Викликається з GUI (кнопка «Оновити файл заявок…») і з tools/build_zayavky_file.py.

Що робить (вхідний файл НЕ змінюється, результат — новий файл):
- переносить введені дані (A,B,C,D,F,H,J,M,N,Q,R, частки S,T,U і постачальника V, якщо вже є);
- додає колонки «1-ша / 2-га / 3-тя частина авансу, %» (типово 20 / 60 / 20) і посилається на них у формулах;
- 1.15.0: колонка N «Дата відправлення з порту (фактична)» (вводиться вручну) після «Кількість фактична, кг»;
  «Дата оплати залишкових 20% (планова)» = дата відправлення з порту + Дні_оплати_від_порту (типово 20);
- 1.16.0: строк «днів від порту» — як частки авансу: ручний у рядку (колонка W) → постачальник (лист
  «Постачальники», колонка H) → типовий (лист «Параметри»);
- оформлює блоки кольорами: Заявки · Оплачений 1-ий аванс · 2-га частина авансу · Залишкова оплата · Прихід ·
  Частки авансу; формульні колонки — червоні та захищені від редагування (захист аркуша без пароля);
- таблиця «Таблиця2» на rows_total рядків (захищений аркуш не розширює таблицю сам);
- записує розраховані значення формул (кеш), щоб файл одразу коректно читався програмою без збереження в Excel.

Запуск: python tools/build_zayavky_file.py ВХІД.xlsx ВИХІД.xlsx [--rows 300]
"""
import argparse
import datetime as dt
import html
import os
import re
import shutil
import sys
import zipfile

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter, FilterColumn, Filters
from openpyxl.worksheet.table import Table, TableFormula

from . import terms

SHEET = "Зведена таблиця по заявкам"
TABLE = "Таблиця2"
DEFAULT_SHARES = (20, 60, 20)
# Підписи маршрутів у клітинках файла заявок (текст поточної мови); логіка engine — ідентифікатори terms.ROUTE_*
ROUTE_SEA = terms.label_in("route." + terms.ROUTE_SEA, "uk")     # контейнер морем до Польщі, далі фура Європою
AWAITING_EU = terms.label_in("state.awaiting_eu", "uk")    # 0.7.0: файл заявок — українською (формат оригінальної установки)
ROUTE_EU = terms.label_in("route." + terms.ROUTE_EU, "uk")       # постачальник у Європі: лише «їде Європою»
ROUTE_UA = terms.label_in("route." + terms.ROUTE_UA, "uk")       # український трейдер — без морської ділянки
_RM = terms.route_markers()                        # ознаки маршрутів для формул Excel (з профілю вхідного формату)
ROUTES = (ROUTE_SEA, ROUTE_EU, ROUTE_UA)
CURRENCIES = ("USD", "EUR", "UAH")
CUR_SYMBOL = {"USD": "$", "EUR": "€", "UAH": "грн"}

# Формат 1.19.0. Ключ колонки — стабільний ідентифікатор (для колонок до 1.19.0 — їхня колишня літера A…W,
# щоб не ламати міграцію старих файлів і reference); фізична літера — за позицією в COLS (див. L).
# (ключ, заголовок, тип: in/f, формат)
COLS = [
    ("next", "Що далі", "f", "text"),                    # 1.30.0: наступна дія / помилка рядка
    ("status", "Статус", "f", "text"),                   # 1.30.0: ті самі слова, що й у звіті
    ("A", "Дата заявки", "in", "date"),
    ("B", "Внутренний код ТМЦ", "in", "code"),
    ("C", "Наименование", "in", "text"),
    ("uktzed", "УКТЗЕД код", "in", "text"),
    ("V", "Постачальник", "in", "text"),
    ("country", "Країна", "f", "text"),
    ("contract", "Контракт", "f", "text"),
    ("route", "Маршрут доставки", "f", "text"),
    ("terms_sp", "Умови доставки Постачальник - посередник (Польща)", "in", "text"),
    ("ord1", "Ідентифікатор замовлення 1 (внутрішній)", "in", "text"),
    ("ord2", "Ідентифікатор замовлення 2 (від постачальника)", "in", "text"),
    ("D", "Кількість планова", "in", "int"),
    ("unit", "Од. виміру", "in", "mark"),
    ("F", "Сума по замовленню", "in", "money"),
    ("price", "Ціна за од. виміру", "f", "price"),
    ("cur", "Валюта", "in", "mark"),
    ("terms", "Умови оплати, %", "f", "text"),          # 1.30.0: частки рядка 20 / 60 / 20
    ("ship_cost", "Доставка (частка рядка)", "f", "money"),             # 1.27.0: вартість контейнера за вагою
    ("E", "Баланс", "f", "money"),
    ("G", "1-ша частина", "f", "money"),
    ("H", "Дата оплати 1-ї частини (фактична)", "in", "date"),
    ("I", "Орієнтовна дата виготовлення", "f", "date"),
    ("J", "Дата оплати 2-ї частини (фактична)", "in", "date"),
    ("K", "2-га частина", "f", "money"),
    ("cont_no", "№ контейнера", "in", "int"),           # 1.29.0: наскрізна нумерація 1, 2, 3…; однаковий № — один контейнер
    ("cont_sum", "Сума контейнера", "in", "money"),     # 1.28.0: вартість доставки контейнера — в одному рядку контейнера
    ("L", "Орієнтовна дата поставки", "f", "date"),
    ("M", "Кількість фактична", "in", "qty2"),
    ("N", "Дата відправлення з порту (фактична)", "in", "date"),
    ("pl_plan", "Планова дата доставки в Польщу", "in", "date"),
    ("pl_fact", "Фактична дата прибуття в Польщу", "in", "date"),
    ("eu_disp", "Фактична дата відправлення Європою", "in", "date"),
    ("terms_uk", "Умови доставки посередник - компанія", "in", "text"),
    ("O", "Дата завершальної оплати (планова)", "f", "date"),
    ("P", "Залишок (3-тя частина)", "f", "money"),
    ("Q", "Дата залишкової оплати (фактична)", "in", "date"),
    ("R", "Прихід", "in", "mark"),
    ("S", "1-ша частина авансу, %", "in", "pct"),
    ("T", "2-га частина авансу, %", "in", "pct"),
    ("U", "3-тя частина авансу, %", "in", "pct"),
    ("W", "Оплата залишку від порту, днів", "in", "days"),
]
KEYS = [c[0] for c in COLS]
L = {k: get_column_letter(i) for i, k in enumerate(KEYS, 1)}       # ключ -> фізична літера
LAST_COL = L[KEYS[-1]]
NOTE_COL = get_column_letter(len(COLS) + 2)                          # примітка праворуч від таблиці
FORMULA_KEYS = [c[0] for c in COLS if c[2] == "f"]
# Формат 1.16.0–1.18.1 (порядок A…W) — для тестів міграції і документації
LEGACY_COLS = [
    ("A", "Дата заявки"), ("B", "Внутренний код ТМЦ"), ("C", "Наименование"), ("D", "Кількість, кг"),
    ("E", "Баланс, $"), ("F", "Загальна вартість, $"), ("G", "Аванс (20%), $"),
    ("H", "Дата оплати авансу 20% (фактична)"), ("I", "Орієнтовна дата виготовлення"),
    ("J", "Дата оплати авансу 60% (фактична)"), ("K", "2-га частина авансу 60%, $"), ("L", "Орієнтовна дата поставки"),
    ("M", "Кількість фактична, кг"), ("N", "Дата відправлення з порту (фактична)"),
    ("O", "Дата оплати залишкових 20% (планова)"), ("P", "Залишкова сума, $"),
    ("Q", "Дата залишкової оплати (фактична)"), ("R", "Прихід"), ("S", "1-ша частина авансу, %"),
    ("T", "2-га частина авансу, %"), ("U", "3-тя частина авансу, %"), ("V", "Постачальник"),
    ("W", "Оплата залишку від порту, днів"),
]
# Альтернативні назви колонок (старі файли; так само в settings.json програми)
ALIASES = {
    "C": ["Наименование", "Продукт, опис"],
    "D": ["Кількість планова", "Кількість, кг", "Кіл-ть по замовленню, ПЛАНОВА"],
    "E": ["Баланс", "Баланс, $", "Баланс, євро"],
    "F": ["Сума по замовленню", "Загальна вартість, $", "Загальна вартість, євро", "Загальна вартість"],
    "G": ["1-ша частина", "Аванс (20%)", "Аванс (20%), $", "Аванс (20%), євро"],
    "H": ["Дата оплати 1-ї частини (фактична)", "Дата оплати авансу 20% (фактична)", "Дата оплати авансу 20%"],
    "J": ["Дата оплати 2-ї частини (фактична)", "Дата оплати авансу 60% (фактична)", "Дата оплати авансу 60%"],
    "K": ["2-га частина", "2-га частина авансу 60%", "2-га частина авансу 60%, $", "2-га частина авансу 60%, євро"],
    "M": ["Кількість фактична", "Кількість фактична, кг", "Кіл-ть по замовленню, ФАКТИЧНА"],
    "N": ["Дата відправлення з порту (фактична)", "Дата відправлення з порту"],
    "O": ["Дата завершальної оплати (планова)", "Дата оплати залишкових 20% (планова)", "Дата оплати залишкових 20%"],
    "P": ["Залишок (3-тя частина)", "Залишкова сума", "Залишкова сума, $", "Залишкова сума, євро"],
    "Q": ["Дата залишкової оплати (фактична)", "Дата залишкової оплати (фактчина)", "Дата оплати залишкового"],
    "S": ["1-ша частина авансу, %", "1-ша частина авансу"], "T": ["2-га частина авансу, %", "2-га частина авансу"],
    "U": ["3-тя частина авансу, %", "3-тя частина авансу"],
    "V": ["Постачальник", "Постачальник/ Виробник", "Постачальник/Виробник"],
    "W": ["Оплата залишку від порту, днів"],
    "uktzed": ["УКТЗЕД код", "УКТЗЕД"],
    "ord1": ["Ідентифікатор замовлення 1 (внутрішній)"],
    "ord2": ["Ідентифікатор замовлення 2 (від постачальника)"],
    "unit": ["Од. виміру", "Кіл-ть по замовленню, од.виміру", "Од.виміру"],
    "cur": ["Валюта"],
    "terms_sp": ["Умови доставки Постачальник - посередник (Польща)", "Умови доставки Постачальник -  посередник (Польща)"],
    "pl_plan": ["Планова дата доставки в Польщу"],
    "I": ["Орієнтовна дата виготовлення", "Планова дата виготовлення", "Планова дата виготовлення лаку"],
    "pl_fact": ["Фактична дата прибуття в Польщу"],
    "eu_disp": ["Фактична дата відправлення Європою"],
    "terms_uk": ["Умови доставки посередник - компанія", "Умови доставки  посередник  - компанія"],
    "cont_sum": ["Сума контейнера"],
    "cont_no": ["№ контейнера", "№ контейнера (1, 2, 3…)"],
}
_BASE_ALIASES = {k: list(v) for k, v in ALIASES.items()}


def set_extra_aliases(extra=None):
    """0.10.0: додаткові назви колонок файла заявок із налаштувань (`zayavky.header_aliases` {ключ: [назви]}) — напр.
    старі заголовки з назвами компаній, яких немає в публічному коді. Змінює ALIASES на місці (його читають усі
    формати й reference.py); повторний виклик замінює попередні додаткові назви."""
    ALIASES.clear()
    ALIASES.update({k: list(v) for k, v in _BASE_ALIASES.items()})
    for key, names in (extra or {}).items():
        if not isinstance(names, (list, tuple)):
            names = [names]
        cur = ALIASES.setdefault(str(key), [next((c[1] for c in COLS if c[0] == key), str(key))])
        for n in names:
            if isinstance(n, str) and n.strip() and n not in cur:
                cur.append(n)
    return ALIASES


LEGACY_GRP_TITLE = "група контейнера (службова)"     # 1.28.0 — переноситься в «№ контейнера»
LEGACY_SHIP_TITLE = "контейнер / відвантаження (id)"     # 1.27.0 — переноситься в групу + «Сума контейнера»
INPUT_KEYS_ANY = ("A", "B", "C", "D", "F", "H", "J", "M", "N", "Q", "R", "W", "V", "uktzed", "ord1", "ord2",
                  "pl_plan", "pl_fact", "eu_disp", "cont_sum", "cont_no")

# Блоки (рядок 1): назва, перший і останній ключ, кольори (заголовок блоку, заголовок колонки, дані)
BLOCKS = [
    ("Заявка", "next", "uktzed", ("BF8F00", "FFE699", "FFF8E1")),
    ("Постачальник і контракт", "V", "ord2", ("843C0C", "F8CBAD", "FDF0E8")),
    ("Кількість і вартість (у валюті рядка)", "D", "G", ("806000", "FFE699", "FFF8E1")),
    ("1-ша частина: оплата і виготовлення", "H", "I", ("2F5597", "BDD7EE", "EEF4FB")),
    ("2-га частина авансу (в дорозі: пливе / їде Європою)", "J", "terms_uk", ("548235", "C6E0B4", "F0F7EC")),
    ("Залишкова оплата (в дорозі)", "O", "Q", ("1F7A76", "A8DCD8", "EAF6F5")),
    ("Прихід", "R", "R", ("7030A0", "D9C3EC", "F6F0FB")),
    ("Частки авансу, % (порожньо — з постачальника)", "S", "U", ("595959", "D9D9D9", "F7F7F7")),
    ("Строк оплати залишку (порожньо — з постачальника)", "W", "W", ("595959", "D9D9D9", "F7F7F7")),
]
F_HEAD, F_DATA, F_FONT = "D9D9D9", "EDEDED", "404040"   # 1.30.0: формульні колонки — сірі (рахується)
IN_HEAD, IN_DATA = "FFE699", "FFF2CC"                  # 1.30.0: введення — жовте
ERR_FILL, ERR_FONT = "FFC7CE", "9C0006"                # 1.30.0: помилка — червоне
ARR_FILL, ARR_FONT = "E2EFDA", "375623"                # 1.30.0: прийшло — зелене (не плутати з помилкою)
# 1.30.0: «Простий» вигляд ховає довідкові колонки (повний — показує); лист «Параметри», ключ view_mode
FILE_FORMAT = "1.33.1"      # 1.33.0: «Внести «Кількість фактична» → …», без реквізитів; 1.31.0: версія структури файла (лист «Параметри», ключ file_format)
SIMPLE_HIDE = ("uktzed", "country", "contract", "terms_sp", "ord1", "ord2", "terms_uk", "S", "T", "U", "W")
VIEW_SIMPLE, VIEW_FULL = "Простий", "Повний"
FMT = {"date": "DD.MM.YYYY", "int": "#,##0", "qty2": "#,##0.00", "days": "0", "money": "#,##0.00", "price": "#,##0.0000", "pct": "0",
       "code": "0", "text": "@", "mark": "@"}
WIDTH = {"next": 30, "status": 17, "terms": 11, "A": 12, "B": 12, "C": 32, "uktzed": 13, "V": 26, "country": 11, "contract": 13, "route": 15,
         "terms_sp": 16, "ord1": 15, "ord2": 15, "pl_fact": 14, "eu_disp": 14, "D": 11, "unit": 8, "F": 13, "price": 11, "cur": 8, "E": 12,
         "G": 12, "H": 14, "I": 14, "J": 14, "K": 13, "L": 13, "M": 12, "N": 15, "pl_plan": 14, "terms_uk": 16,
         "cont_no": 10, "cont_sum": 13, "ship_cost": 12, "O": 15, "P": 13, "Q": 15, "R": 10, "S": 11, "T": 11, "U": 11, "W": 16}


SUPPLIERS = "Постачальники"
SUP_RANGE = "Постачальники_умови"
# Лист «Постачальники»: довідник (країна, контракт, маршрут) і умови за замовчуванням.
# Ручні частки в рядку заявки мають пріоритет. Колонки читаються за назвою (старі листи теж).
SUP_COLS = [("name", "Постачальник", 32), ("country", "Країна", 12), ("contract", "Контракт", 14),
            ("route", "Маршрут доставки", 16),
            ("s1", "1-ша частина, %", 12), ("s2", "2-га частина, %", 12),
            ("s3", "3-тя частина, %", 12), ("prod", "Виготовлення, днів", 13), ("transit", "Доставка, днів", 12),
            ("rest", "Прогноз оплати залишку: днів після оплати 2-ї частини", 18),
            ("port", "Оплата залишку після відправлення з порту, днів", 18),
            ("min_batch", "Мінімальна партія, кг", 14),
            ("ship2", "Доставка контейнера у 2-й частині, % (решта — у залишку)", 16),
            ("comment", "Коментар", 40)]
# Лист «Постачальники» до 1.19.0 (без країни, контракту, маршруту) — для тестів міграції
LEGACY_SUP_TITLES = ["Постачальник", "1-ша частина, %", "2-га частина, %", "3-тя частина, %", "Виготовлення, днів",
                     "Доставка, днів", "Прогноз оплати залишку: днів після оплати 2-ї частини",
                     "Оплата залишку після відправлення з порту, днів", "Мінімальна партія, кг", "Коментар"]
SUP_ALIASES = {"name": ["постачальник", "постачальник/ виробник"], "country": ["країна"],
               "contract": ["контракт"], "route": ["маршрут доставки", "маршрут"],
               "s1": ["1-ша частина, %", "1"], "s2": ["2-га частина, %", "2"],
               "s3": ["3-тя частина, %", "3"], "prod": ["виготовлення, днів"], "transit": ["доставка, днів"],
               "rest": ["прогноз оплати залишку: днів після оплати 2-ї частини",
                        "оплата залишку після приходу, днів", "оплата залишку, днів"],
               "port": ["оплата залишку після відправлення з порту, днів"],
               "min_batch": ["мінімальна партія, кг"], "comment": ["коментар"],
               "ship2": ["доставка контейнера у 2-й частині, % (решта — у залишку)",
                         "доставка у 2-й частині, %"]}
SUP_IDX = {k: i for i, (k, _t, _w) in enumerate(SUP_COLS, 1)}        # номер колонки для VLOOKUP
SUP_L = {k: get_column_letter(i) for k, i in SUP_IDX.items()}
PORT_DAYS_NAME = "Дні_оплати_від_порту"   # 1.15.0: оплата залишку = відправлення з порту + ці дні
LEAD_IDX = {"prod": (SUP_IDX["prod"], "Дні_виготовлення"), "transit": (SUP_IDX["transit"], "Дні_доставки"),
            "rest": (SUP_IDX["rest"], "Дні_оплати_залишку"), "port": (SUP_IDX["port"], PORT_DAYS_NAME)}
SHARE_IDX = (SUP_IDX["s1"], SUP_IDX["s2"], SUP_IDX["s3"])
FX_KEY = "fx_EUR_USD"
FX_NAME = "Курс_EUR_USD"
# 1.28.0: сума контейнера — у рядку заявки («Сума контейнера»); група — групування рядків Excel (Дані → Групувати)
SHIP2_NAME = "Доставка2_типова"
SHIP2_DEFAULT = 70      # типове значення, взяте з зразка інвойсу у Balance Payment 1, 738 — у Balance Payment 2
BIG = 5000              # межа діапазонів у формулах


def norm_route(v):
    """Маршрут -> ROUTE_SEA / ROUTE_EU / ROUTE_UA (підпис клітинки). Порожньо або нерозпізнано -> ROUTE_SEA.
    Розпізнавання — terms.parse_route (аліаси профілю вхідного формату)."""
    return terms.route_label(terms.parse_route(v))


def norm_currency(v):
    """'USD'/'$'/'долар' -> USD; 'EUR'/'€'/'євро' -> EUR; порожньо -> None; інше -> рядок як є (невідома)."""
    return terms.parse_currency(v)


def X(key, r):
    """A1-посилання на клітинку колонки key у рядку r."""
    return f"{L[key]}{r}"


def share_expr(r, i):
    """Частка i (1..3) партії: ручна → умови постачальника → типова з «Параметри»."""
    c, v = X("STU"[i - 1], r), f"${L['V']}{r}"
    return f'IF({c}<>"",{c},IFERROR(VLOOKUP({v},{SUP_RANGE},{SHARE_IDX[i - 1]},FALSE),Частка{i}_типова))'


def lead_expr(r, key):
    """Строк (днів) партії: з умов постачальника, якщо там > 0, інакше типовий з «Параметри»."""
    idx, default = LEAD_IDX[key]
    v = f"VLOOKUP(${L['V']}{r},{SUP_RANGE},{idx},FALSE)"
    return f"IFERROR(IF(N({v})>0,{v},{default}),{default})"


def sup_text_expr(r, key):
    """Текст із довідника постачальників (країна, контракт) для постачальника рядка; порожньо, якщо немає."""
    v = f"${L['V']}{r}"
    return f'IF({v}="","",IFERROR(""&VLOOKUP({v},{SUP_RANGE},{SUP_IDX[key]},FALSE),""))'


def ship2_expr(r):
    """Частка доставки контейнера у 2-й частині, %: постачальник → типова (Параметри)."""
    sv = f"VLOOKUP(${L['V']}{r},{SUP_RANGE},{SUP_IDX['ship2']},FALSE)"
    return f'IF(""&IFERROR({sv},"")<>"",N({sv}),{SHIP2_NAME})'


def ddmm(x):
    """Дата як «ДД.ММ» без TEXT() (формат TEXT залежить від мови Excel)."""
    return f'RIGHT("0"&DAY({x}),2)&"."&RIGHT("0"&MONTH({x}),2)'


def _ux_formulas(r, s1, s2, s3):
    """1.30.0: «Що далі», «Статус», «Умови оплати, %» (фольга). Логіка — як у compute_ux() і стани звіту."""
    A, B, F, G, H, I, J, K, M, N, O, P, Q, R = (X(k, r) for k in "ABFGHIJKMNOPQR")
    GR, RT, PF, EU = X("cont_no", r), X("route", r), X("pl_fact", r), X("eu_disp", r)
    PP = X("pl_plan", r)
    AW = AWAITING_EU
    rng = lambda k: f"${L[k]}$3:${L[k]}${BIG}"
    man = (f'OR(AND({H}="",{G}<>"",NOT(_xlfn.ISFORMULA({G}))),AND({J}="",{K}<>"",NOT(_xlfn.ISFORMULA({K}))),'
           f'AND({Q}="",{P}<>"",NOT(_xlfn.ISFORMULA({P}))))')
    D_, V_ = X("D", r), X("V", r)
    cs_, cn_ = rng("cont_sum"), rng("cont_no")
    sup_list = f"'{SUPPLIERS}'!$A$2:$A$200"
    # 1.33.1 (тест на новачку): помилки введення — зрозумілі підказки замість #VALUE! і мовчазних типових значень
    checks = [
        (f'AND({A}<>"",NOT(ISNUMBER({A})))', "⚠ «Дата заявки» — не дата (потрібно ДД.ММ.РРРР, а не текст)"),
        (f'AND({H}<>"",NOT(ISNUMBER({H})))', "⚠ «Дата оплати 1-ї частини» — не дата (потрібно ДД.ММ.РРРР)"),
        (f'AND({J}<>"",NOT(ISNUMBER({J})))', "⚠ «Дата оплати 2-ї частини» — не дата (потрібно ДД.ММ.РРРР)"),
        (f'AND({N}<>"",NOT(ISNUMBER({N})))', "⚠ «Дата відправлення з порту» — не дата (потрібно ДД.ММ.РРРР)"),
        (f'AND({Q}<>"",NOT(ISNUMBER({Q})))', "⚠ «Дата залишкової оплати» — не дата (потрібно ДД.ММ.РРРР)"),
        (f'AND({D_}<>"",NOT(ISNUMBER({D_})))', "⚠ «Кількість планова» — не число (без літер і «кг»)"),
        (f'AND({F}<>"",NOT(ISNUMBER({F})))', "⚠ «Сума по замовленню» — не число (без літер і валюти)"),
        (f'AND({M}<>"",NOT(ISNUMBER({M})))', "⚠ «Кількість фактична» — не число (без літер і «кг»)"),
        (f'{F}=""', "⚠ Немає суми замовлення — внесіть «Сума по замовленню»"),
        (f'AND({V_}<>"",ISNA(MATCH({V_},{sup_list},0)))',
         "⚠ Постачальника немає на листі «Постачальники» — додайте його там або оберіть зі списку"),
        (f'ROUND(N({s1})+N({s2})+N({s3}),2)<>100', "⚠ Частки оплати не дають 100 %"),
        (man, "⚠ Сума вписана вручну, а дати оплати немає"),
        (f'AND({J}<>"",{H}="",N({s1})<>0)', "⚠ Є дата оплати 2-ї частини, а 1-ї немає — внесіть «Дата оплати 1-ї частини»"),
        (f'AND({H}<>"",{A}<>"",{H}<{A})', "⚠ «Дата оплати 1-ї частини» раніша за «Дата заявки» — перевірте дати"),
        (f'AND({J}<>"",{H}<>"",{J}<{H})', "⚠ «Дата оплати 2-ї частини» раніша за 1-шу — перевірте дати"),
        (f'AND({GR}<>"",SUMIFS({cs_},{cn_},{GR})=0)', f'"⚠ Внести суму контейнера №"&{GR}'),
        (f'AND({GR}<>"",COUNTIFS({cn_},{GR},{cs_},"<>")>1)',
         f'"⚠ Сума контейнера №"&{GR}&" вписана в кількох рядках — лишіть в одному"'),
    ]
    tail = (f'IF(AND({H}="",N({s1})<>0),"Оплатити 1-шу частину",'
            f'IF({J}="",IF({I}="","Чекаємо виготовлення",IF({I}>TODAY(),"Чекаємо виготовлення до "&{ddmm(I)},'
            f'IF({M}="","Внести «Кількість фактична» → оплатити 2-гу частину до ","Оплатити 2-гу частину до ")&{ddmm(I)})),'
            f'IF(AND(N({s3})<>0,{Q}=""),IF({O}="","В дорозі — внести дату відправлення з порту",'
            f'"Оплатити залишок до "&{ddmm(O)}),"Прийшло? Поставте ✔ у «Прихід»")))')
    body = tail
    for cond, msg in reversed(checks):
        m = msg if msg.startswith('"') else f'"{msg}"'
        body = f'IF({cond},{m},{body})'
    no_code = (f'IF(OR({A}<>"",{D_}<>"",{F}<>""),"⚠ Немає «Внутренний код ТМЦ» — внесіть код","")')
    nxt = (f'IFERROR(IF({B}="",{no_code},IF({R}<>"","Прийшло",{body})),'
           f'"⚠ У рядку помилка — перевірте дати й суми (жовті клітинки)")')
    # 0.7.0: море + Європа: пливе → у Польщі чекає транспорту (настала планова дата доставки в Польщу або є фактична дата
    # прибуття) → їде Європою (є фактична дата відправлення Європою); інші маршрути — одразу «їде Європою»
    st = (f'IFERROR(IF({B}="","",IF({R}<>"","Прийшло",IF({J}<>"",IF(OR(AND({RT}<>"",{RT}<>"{ROUTE_SEA}"),AND({EU}<>"",{EU}<=TODAY())),'
          f'"У дорозі (їде Європою)",IF(OR(AND({PF}<>"",{PF}<=TODAY()),AND({PP}<>"",{PP}<=TODAY())),"{AW}","У дорозі (пливе)")),'
          f'IF(AND({I}<>"",{I}<=TODAY()),"Склад постачальника",'
          f'IF(OR({H}<>"",N({s1})=0),"У виробництві","Заявка"))))),"⚠ див. «Що далі»")')
    terms = f'IF({B}="","",N({s1})&" / "&N({s2})&" / "&N({s3}))'
    return {"next": nxt, "status": st, "terms": terms}


def formulas(r):
    """Формули рядка r за ключами колонок (A1-посилання; Excel трактує їх як обчислювані колонки таблиці)."""
    if PROFILE == "lak":
        return _lak_formulas(r)
    s1, s2, s3 = share_expr(r, 1), share_expr(r, 2), share_expr(r, 3)
    A, B, D, F, G, H, I, J, K, M, N, P, Q, W, V = (X(k, r) for k in "ABDFGHIJKMNPQWV")
    GR, SC, CS = X("cont_no", r), X("ship_cost", r), X("cont_sum", r)
    rng = lambda k: f"${L[k]}$3:${L[k]}${BIG}"
    wsum = (f'SUMIFS({rng("M")},{rng("cont_no")},{GR})+SUMIFS({rng("D")},{rng("cont_no")},{GR},{rng("M")},"")')
    q = f'IF({M}="",{D},{M})'
    sh2 = ship2_expr(r)
    rv = f"VLOOKUP(${L['V']}{r},{SUP_RANGE},{SUP_IDX['route']},FALSE)"
    return {
        **_ux_formulas(r, s1, s2, s3),
        "country": sup_text_expr(r, "country"),
        "contract": sup_text_expr(r, "contract"),
        # маршрут: з довідника; порожньо / немає постачальника — «Море + Європа» (так само рахує програма)
        # 1.20.0: маршрут — лише з довідника постачальників; порожньо — програма бере маршрут за папкою «Группа ТМЦ»
        # (шаблон виключень, лист «Строки за папками»), інакше «Море + Європа»
        "route": (f'IF(OR({V}="",""&IFERROR({rv},"")=""),"",IF(ISNUMBER(SEARCH("{_RM['sea']}",""&{rv})),"{ROUTE_SEA}",'
                  f'IF(ISNUMBER(SEARCH("{_RM['ua']}",""&{rv})),"{ROUTE_UA}",IF(ISNUMBER(SEARCH("{_RM['eu']}",""&{rv})),'
                  f'"{ROUTE_EU}","{ROUTE_SEA}"))))'),
        "price": f'IF(OR({F}="",N({D})=0),"",{F}/{D})',
        # 1.26.0: баланс — від фактичної вартості (ціна × фактична кількість; без факту — сума по замовленню)
        # 1.27.0: доставка контейнера — частка рядка за вагою (факт, без факту — план) серед рядків того самого ID
        # 1.28.0: «Сума контейнера» групи (сума колонки в рядках групи) × вага рядка / вага групи (факт, без факту — план)
        # 1.29.0: № контейнера — сума контейнера (усі його рядки) × вага рядка / вага контейнера; без № — власна сума рядка
        "ship_cost": (f'IF({F}="","",IF({GR}="",IF({CS}="","",N({CS})),'
                      f'IFERROR(SUMIFS({rng("cont_sum")},{rng("cont_no")},{GR})*N({q})/({wsum}),"")))'),
        # 1.26.0: баланс — від фактичної вартості; 1.27.0: + доставка; частина без дати — мінус часткові оплати журналу
        "E": (f'IF({F}="","",IF(N({D})=0,{F},{F}/{D}*{q})+N({SC})'
              f'-IF({H}<>"",N({G}),0)-IF({J}<>"",N({K}),0)-IF({Q}<>"",N({P}),0))'),
        "G": f'IF({F}="","",{F}*N({s1})/100)',
        # 1.21.0: 1-ша частина = 0 % (післяоплата) — виготовлення від дати заявки
        "I": f'IF(AND({H}="",OR({A}="",N({s1})<>0)),"",IF({H}<>"",{H},{A})+{lead_expr(r, "prod")})',
        # 1.25.0: 2-га частина — від фактичної кількості (порожня — від планової)
        # 1.27.0: + доставка контейнера × частка доставки у 2-й частині (без 3-ї частини — уся доставка)
        "K": (f'IF(OR({F}="",N({D})=0),"",IF(N({s3})=0,{F}/{D}*{q}+N({SC})-N({G}),'
              f'{F}/{D}*{q}*N({s2})/100+N({SC})*N({sh2})/100))'),
        "L": f'IF({J}="","",{J}+{lead_expr(r, "transit")})',
        # 1.15.0/1.16.0: планова дата оплати залишку = дата відправлення з порту + днів (ручні → постачальник → типові)
        # 1.21.0: без 3-ї частини (50/50) завершальна — 2-га частина: планова дата = планова дата виготовлення
        "O": (f'IF(N({s3})=0,IF({I}="","",{I}),IF({N}="","",{N}+IF({W}<>"",{W},{lead_expr(r, "port")})))'),
        "P": f'IF(OR({F}="",N({D})=0),"",IF({M}="",{F},{F}/{D}*{M})+N({SC})-N({K})-N({G}))',
    }


BASE = dt.date(1899, 12, 30)
PARAMS = "Параметри"
LEAD_NAMES = [("production_days", "Дні_виготовлення", "Виготовлення: днів від оплати 1-ї частини авансу"),
              ("transit_days", "Дні_доставки", "Доставка: днів від оплати 2-ї частини авансу до приходу"),
              ("rest_days", "Дні_оплати_залишку", "Прогноз оплати залишку: днів після оплати 2-ї частини авансу "
                                                   "(лише програма, поки немає дати відправлення з порту)"),
              ("rest_after_port_days", PORT_DAYS_NAME, "Оплата залишку: днів після відправлення з порту")]


LEAD_DEFAULTS = (("production_days", 50), ("transit_days", 60), ("rest_days", 60), ("rest_after_port_days", 20))


def _load_lead():
    """Строки — з settings.json програми (єдине місце, settings.lead_times)."""
    try:
        from .settings import load_effective
        lt = load_effective()[0].get("lead_times", {})
    except Exception:
        lt = {}
    return {k: int(lt.get(k, d)) for k, d in LEAD_DEFAULTS}


LEAD = _load_lead()


def _serial(d):
    return (d - BASE).days


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _d(v):
    if isinstance(v, dt.datetime):
        v = v.date()
    return v if isinstance(v, dt.date) and v.year >= 1901 else None


def effective_shares(row, suppliers, defaults):
    """Частки партії: ручні S/T/U (кожна окремо) → постачальник → типові. suppliers: {назва_casefold: dict}."""
    sup = _sup_of(row, suppliers)
    out = []
    for i, col in enumerate("STU"):
        v = row.get(col)
        if v not in (None, ""):
            out.append(_num(v) or 0)
        elif sup is not None:
            out.append(_num(sup.get(f"s{i + 1}")) or 0)
        else:
            out.append(defaults[i])
    return out


def _sup_of(row, suppliers):
    if row.get("V") in (None, ""):
        return None
    return (suppliers or {}).get(str(row.get("V")).strip().casefold())


def row_lead(row, suppliers, lt):
    """Строки партії: постачальник (> 0) → типові."""
    sup = _sup_of(row, suppliers) or {}
    out = dict(lt)
    for k, key in (("prod", "production_days"), ("transit", "transit_days"), ("rest", "rest_days"),
                   ("port", "rest_after_port_days")):
        v = _num(sup.get(k))
        if v and v > 0:
            out[key] = int(v)
    return out


def compute(row, lt=None, suppliers=None, defaults=DEFAULT_SHARES):
    """Кеш формул — та сама логіка, що й у formulas(). row: {col: value}. Повертає {col: value|None}."""
    lt = dict(dict(LEAD_DEFAULTS), **(lt or LEAD))
    if PROFILE == "lak":
        return _lak_compute(row, lt, suppliers)
    F, D, M = _num(row.get("F")), _num(row.get("D")), row.get("M")
    R, S, T = effective_shares(row, suppliers or {}, defaults)
    lt = row_lead(row, suppliers, lt)
    H, J, Q = _d(row.get("H")), _d(row.get("J")), _d(row.get("Q"))
    port = _d(row.get("N"))
    out = {}
    ship = _num(row.get("_ship_cost"))                    # 1.27.0: частка доставки контейнера (pre-pass у build)
    out["ship_cost"] = None if ship is None or F is None else ship
    sc = ship if F is not None and ship is not None else 0
    sh2 = _num(row.get("_ship2"))
    sh2 = SHIP2_DEFAULT if sh2 is None else sh2
    out["G"] = None if F is None else F * R / 100
    man_ = row.get("_man") or {}
    if _num(man_.get("G")) is not None:
        out["G"] = _num(man_["G"])          # 1.26.0: сума введена вручну (фактично сплачена)
    A_ = _d(row.get("A"))
    base_i = H if H is not None else (A_ if not R else None)
    out["I"] = None if base_i is None else base_i + dt.timedelta(days=lt["production_days"])
    if (row.get("_man") or {}).get("I"):
        out["I"] = row["_man"]["I"]
    fact = F is not None and D and M not in (None, "")
    if F is None or not D:
        out["K"] = None
    elif T == 0:
        out["K"] = F / D * (_num(M) if fact else D) + sc - (out["G"] or 0)
    else:
        out["K"] = F / D * (_num(M) if fact else D) * S / 100 + sc * sh2 / 100   # 1.25.0 / 1.27.0
    if _num(man_.get("K")) is not None:
        out["K"] = _num(man_["K"])          # 1.25.0/1.26.0: сплачена / введена вручну 2-га частина
    out["L"] = None if J is None else J + dt.timedelta(days=lt["transit_days"])
    w = _num(row.get("W"))
    port_days = int(w) if w is not None else lt["rest_after_port_days"]
    out["O"] = (out["I"] if not T else (None if port is None else port + dt.timedelta(days=port_days)))
    out["P"] = F / D * (_num(M) if fact else D) + sc - (out["K"] or 0) - (out["G"] or 0) \
        if F is not None and D else None
    if _num(man_.get("P")) is not None:
        out["P"] = _num(man_["P"])          # 1.26.0: залишкова сума введена вручну
    # 1.26.0: баланс від фактичної вартості
    # 1.27.0: + доставка; неоплачена частина (без дати) — мінус часткові оплати журналу «Платежі»
    base_e = None if F is None else (F / D * (_num(M) if fact else D) if D else F) + sc
    out["E"] = None if F is None else (base_e - ((out["G"] or 0) if H else 0)
                                       - ((out["K"] or 0) if J else 0) - ((out["P"] or 0) if Q else 0))
    out["price"] = F / D if F is not None and D else None
    sup = _sup_of(row, suppliers)
    has_sup = row.get("V") not in (None, "")
    for k in ("country", "contract"):
        v = (sup or {}).get(k)
        out[k] = "" if not has_sup or v in (None, "") else str(v)
    rr = str((sup or {}).get("route") or "").strip() if has_sup else ""
    out["route"] = norm_route(rr) if rr else ""
    out.update(compute_ux(row, out, (R, S, T), man_))
    return out


def _fmt_pct(x):
    x = float(x or 0)
    return str(int(x)) if x.is_integer() else str(x)


def _dd(d):
    return f"{d.day:02d}.{d.month:02d}"


def _txt(v):
    """Непорожній текст у клітинці, де має бути число / дата (Excel: ISNUMBER = FALSE)."""
    return isinstance(v, str) and v.strip() != ""


def _input_problem(row, checks):
    """Перше з checks = [(ключі, назва, «дата»/«число»)], що містить текст замість числа / дати."""
    for k, title, kind in checks:
        if _txt(row.get(k)):
            return (f"⚠ «{title}» — не дата (потрібно ДД.ММ.РРРР" + (", а не текст)" if k == "A" else ")")
                    if kind == "date" else f"⚠ «{title}» — не число (без літер і " + ("«кг»)" if k in ("D", "M") else
                                                                                        "валюти)"))
    return None


def compute_ux(row, out, shares, man, today=None):
    """1.30.0: кеш «Що далі» / «Статус» / «Умови оплати, %» — та сама логіка, що й у _ux_formulas()."""
    today = today or dt.date.today()
    s1, s2, s3 = shares
    blank = lambda k: row.get(k) in (None, "")
    if blank("B"):
        has = any(not blank(k) for k in ("A", "D", "F"))
        return {"next": "⚠ Немає «Внутренний код ТМЦ» — внесіть код" if has else "", "status": "", "terms": ""}
    terms = f"{_fmt_pct(s1)} / {_fmt_pct(s2)} / {_fmt_pct(s3)}"
    if not blank("R"):
        return {"next": "Прийшло", "status": "Прийшло", "terms": terms}
    num = lambda k: row.get(k) if isinstance(row.get(k), (int, float)) and not isinstance(row.get(k), bool) else None
    dat = lambda k: _d(row.get(k)) if isinstance(row.get(k), (dt.date, dt.datetime)) else None
    I, O = _d(out.get("I")), _d(out.get("O"))
    nxt = _input_problem(row, (("A", "Дата заявки", "date"), ("H", "Дата оплати 1-ї частини", "date"),
                               ("J", "Дата оплати 2-ї частини", "date"), ("N", "Дата відправлення з порту", "date"),
                               ("Q", "Дата залишкової оплати", "date"), ("D", "Кількість планова", "number"),
                               ("F", "Сума по замовленню", "number"), ("M", "Кількість фактична", "number")))
    sup = str(row.get("V")).strip() if row.get("V") not in (None, "") else ""
    man_nodate = any(_num(man.get(k)) is not None and blank(d) for k, d in (("G", "H"), ("K", "J"), ("P", "Q")))
    if nxt is None:
        if blank("F"):
            nxt = "⚠ Немає суми замовлення — внесіть «Сума по замовленню»"
        elif sup and row.get("_sup_unknown"):
            nxt = "⚠ Постачальника немає на листі «Постачальники» — додайте його там або оберіть зі списку"
        elif round((s1 or 0) + (s2 or 0) + (s3 or 0), 2) != 100:
            nxt = "⚠ Частки оплати не дають 100 %"
        elif man_nodate:
            nxt = "⚠ Сума вписана вручну, а дати оплати немає"
        elif not blank("J") and blank("H") and s1:
            nxt = "⚠ Є дата оплати 2-ї частини, а 1-ї немає — внесіть «Дата оплати 1-ї частини»"
        elif dat("H") and dat("A") and dat("H") < dat("A"):
            nxt = "⚠ «Дата оплати 1-ї частини» раніша за «Дата заявки» — перевірте дати"
        elif dat("J") and dat("H") and dat("J") < dat("H"):
            nxt = "⚠ «Дата оплати 2-ї частини» раніша за 1-шу — перевірте дати"
        elif row.get("_cont_nosum"):
            nxt = f"⚠ Внести суму контейнера №{cont_number(row.get('cont_no'))}"
        elif row.get("_cont_dup"):
            nxt = f"⚠ Сума контейнера №{cont_number(row.get('cont_no'))} вписана в кількох рядках — лишіть в одному"
        elif blank("H") and s1:
            nxt = "Оплатити 1-шу частину"
        elif blank("J"):
            nxt = ("Чекаємо виготовлення" if I is None else
                   f"Чекаємо виготовлення до {_dd(I)}" if I > today else
                   (f"Внести «Кількість фактична» → оплатити 2-гу частину до {_dd(I)}" if blank("M")
                    else f"Оплатити 2-гу частину до {_dd(I)}"))
        elif s3 and blank("Q"):
            nxt = "В дорозі — внести дату відправлення з порту" if O is None else f"Оплатити залишок до {_dd(O)}"
        else:
            nxt = "Прийшло? Поставте ✔ у «Прихід»"
    rt = out.get("route") or ""
    if any(_txt(row.get(k)) for k in ("A", "H", "J", "I")) or _txt(out.get("I")):
        st = "⚠ див. «Що далі»"
    elif not blank("J"):
        reached = lambda k: isinstance(row.get(k), (dt.date, dt.datetime)) and _as_date(row.get(k)) <= today
        st = ("У дорозі (їде Європою)" if (rt and rt != ROUTE_SEA) or reached("eu_disp")
              else "Очікує транспорту для перевезення Європою" if reached("pl_fact") or reached("pl_plan")
              else "У дорозі (пливе)")
    elif I is not None and I <= today:
        st = "Склад постачальника"
    elif not blank("H") or not s1:
        st = "У виробництві"
    else:
        st = "Заявка"
    return {"next": nxt, "status": st, "terms": terms}


def _as_date(v):
    return v.date() if isinstance(v, dt.datetime) else v


def compute_ux_lak(row, out, today=None):
    today = today or dt.date.today()
    blank = lambda k: row.get(k) in (None, "")
    if blank("B"):
        has = any(not blank(k) for k in ("A", "D", "F"))
        return {"next": "⚠ Немає «Внутренний код ТМЦ» — внесіть код" if has else "", "status": ""}
    if not blank("R"):
        return {"next": "Прийшло", "status": "Прийшло"}
    dat = lambda k: _d(row.get(k)) if isinstance(row.get(k), (dt.date, dt.datetime)) else None
    I = _d(out.get("I"))
    nxt = _input_problem(row, (("A", "Дата заявки", "date"), ("J", "Фактична дата оплати", "date"),
                               ("D", "Кількість планова", "number"), ("F", "Сума по замовленню", "number"),
                               ("M", "Кількість фактична", "number")))
    sup = str(row.get("V")).strip() if row.get("V") not in (None, "") else ""
    if nxt is not None:
        pass
    elif blank("F"):
        nxt = "⚠ Немає суми замовлення — внесіть «Сума по замовленню»"
    elif sup and row.get("_sup_unknown"):
        nxt = "⚠ Постачальника немає на листі «Постачальники» — додайте його там або оберіть зі списку"
    elif dat("J") and dat("A") and dat("J") < dat("A"):
        nxt = "⚠ «Фактична дата оплати» раніша за «Дата заявки» — перевірте дати"
    elif blank("J"):
        nxt = ("Чекаємо виготовлення" if I is None else
               f"Чекаємо виготовлення до {_dd(I)}" if I > today else f"Оплатити до {_dd(I)}")
    else:
        nxt = "Прийшло? Поставте ✔ у «Прихід»"
    st = ("⚠ див. «Що далі»" if any(_txt(row.get(k)) for k in ("A", "J")) or _txt(out.get("I")) else
          "У дорозі (їде Європою)" if not blank("J") else
          "Склад постачальника" if I is not None and I <= today else "У виробництві")
    return {"next": nxt, "status": st}


def read_source(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
    head = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(2, c).value
        if v:
            head[re.sub(r"\s+", " ", str(v)).strip().casefold()] = c
    colmap = {}
    for col, title, kind, _ in COLS:
        for name in ALIASES.get(col, [title]):
            c = head.get(re.sub(r"\s+", " ", name).strip().casefold())
            if c:
                colmap[col] = c
                break
    if "B" not in colmap:
        raise ValueError("У файлі не знайдено колонку «Внутренний код ТМЦ» у рядку 2")
    manual = _source_manual(path, colmap, PLAN_KEYS, money_keys=edit_money_keys())
    legacy_ship = head.get(LEGACY_SHIP_TITLE)
    legacy_grp = head.get(LEGACY_GRP_TITLE)
    rows = []
    for r in range(3, ws.max_row + 1):
        vals = {col: ws.cell(r, c).value for col, c in colmap.items()}
        lsh = ws.cell(r, legacy_ship).value if legacy_ship else None
        if not any(vals.get(k) not in (None, "") for k in INPUT_KEYS_ANY) and lsh in (None, ""):
            continue
        vals["_row"] = r
        vals["_ol"] = ws.row_dimensions[r].outline_level or 0 if r in ws.row_dimensions else 0
        vals["_legacy_ship"] = str(lsh).strip() if lsh not in (None, "") else None
        vals["_legacy_grp"] = ws.cell(r, legacy_grp).value if legacy_grp else None
        vals["_manual"] = manual.get(r, {})
        rows.append(vals)
    if rows:
        rows[0]["_format"] = {"cont_no": "cont_no" in colmap, "legacy": bool(legacy_ship or legacy_grp)}
    return rows


def read_suppliers(path):
    """Лист «Постачальники» -> [dict(name, s1, s2, s3, prod, transit, rest, min_batch, comment)].

    Колонки шукаються за назвою (старий лист 1.9.0: Постачальник | 1 | 2 | 3 | Коментар — теж читається).
    Порожньо, якщо листа немає."""
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return []
    try:
        if SUPPLIERS not in wb.sheetnames:
            return []
        rows = list(wb[SUPPLIERS].iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return []
    head = [re.sub(r"\s+", " ", str(v or "")).strip().casefold() for v in rows[0]]
    idx = {}
    for key, names in SUP_ALIASES.items():
        for n in names:
            if n in head:
                idx[key] = head.index(n)
                break
    if "name" not in idx:
        idx["name"] = 0
    for k, pos in (("s1", 1), ("s2", 2), ("s3", 3)):
        idx.setdefault(k, pos)
    out = []
    for row in rows[1:]:
        row = list(row or [])
        get = lambda k: row[idx[k]] if k in idx and idx[k] < len(row) else None
        if get("name") in (None, ""):
            continue
        out.append({k: get(k) for k, _t, _w in SUP_COLS})
    return out


def _read_sheet_rows(path, sheet):
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    try:
        if sheet not in wb.sheetnames:
            return None
        return [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()


def read_legacy_containers(path):
    """1.27.0 → 1.28.0: лист «Контейнери» старого файла -> {ID: вартість}."""
    rows = _read_sheet_rows(path, "Контейнери") or []
    out = {}
    for r in rows[1:]:
        if r and r[0] not in (None, ""):
            out[str(r[0]).strip()] = _num(r[1] if len(r) > 1 else None)
    return out


def cont_number(v):
    """«№ контейнера» -> ціле число > 0 або None (порожньо / текст / 0)."""
    n = _num(v)
    if n is None and isinstance(v, str) and v.strip().isdigit():
        n = int(v.strip())
    return int(n) if n is not None and n > 0 and float(n).is_integer() else None


def groups_from_rows(rows):
    """1.29.0: контейнери. Однаковий «№ контейнера» — один контейнер (рядки можуть стояти будь-де); рядок без № з
    «Сума контейнера» — окремий контейнер з одного рядка. -> {індекс у rows: ключ ("№", n) або ("рядок", індекс)}"""
    out = {}
    for i, r in enumerate(rows):
        n = cont_number(r.get("cont_no"))
        if n is not None:
            out[i] = ("№", n)
        elif _num(r.get("cont_sum")):
            out[i] = ("рядок", i)
    return out


def migrate_containers(rows, legacy_costs=None):
    """1.27.0 / 1.28.0 → 1.29.0: ID контейнера, службова група та групування рядків Excel -> «№ контейнера» 1, 2, …
    (у порядку рядків); вартість контейнера 1.27.0 -> «Сума контейнера» першого рядка. Змінює rows, повертає кількість
    присвоєних номерів."""
    if any(cont_number(r.get("cont_no")) for r in rows):
        return 0
    keys = []
    prev_row, cur = None, None
    for i, r in enumerate(rows):
        k = None
        if r.get("_legacy_ship"):
            k = ("id", r["_legacy_ship"])
        elif _num(r.get("_legacy_grp")) is not None:
            k = ("grp", int(_num(r["_legacy_grp"])))
        elif (r.get("_ol") or 0) > 0:
            if cur is None or prev_row is None or r.get("_row") != prev_row + 1:
                cur = ("ol", i)
            k = cur
        if not (r.get("_ol") or 0) > 0:
            cur = None
        prev_row = r.get("_row")
        keys.append(k)
    cnt = {}
    for k in keys:
        if k is not None:
            cnt[k] = cnt.get(k, 0) + 1
    num, nxt = {}, 1
    for i, k in enumerate(keys):
        if k is None:
            continue
        if cnt[k] == 1 and k[0] != "id":
            continue          # група з одного рядка — власна сума, № не потрібен
        if k not in num:
            num[k] = nxt
            nxt += 1
            if k[0] == "id" and rows[i].get("cont_sum") in (None, "") and (legacy_costs or {}).get(k[1]):
                rows[i]["cont_sum"] = legacy_costs[k[1]]
        rows[i]["cont_no"] = num[k]
    return len(num)


def ship_shares(rows, groups):
    """{індекс: частка доставки} — «Сума контейнера» групи ділиться за вагою (факт, без факту — план) між рядками групи
    із заповненою сумою замовлення (так само, як формула «Доставка (частка рядка)»)."""
    by = {}
    for i, g in groups.items():
        by.setdefault(g, []).append(i)
    out = {}
    for g, idx in by.items():
        cost = sum(_num(rows[i].get("cont_sum")) or 0 for i in idx)
        w = []
        for i in idx:
            m = rows[i].get("M")
            q = _num(m) if m not in (None, "") else _num(rows[i].get("D"))
            w.append((i, q or 0))
        tot = sum(q for _i, q in w)
        for i, q in w:
            if _num(rows[i].get("F")) is not None and tot:
                out[i] = cost * q / tot
    return out


def supplier_map(path):
    """{назва_casefold: dict} для engine (ті самі дані, що й у формулах файла)."""
    return {str(d["name"]).strip().casefold(): d for d in read_suppliers(path)}


def read_fx(path):
    """Курс EUR→USD із листа «Параметри» (ключ fx_EUR_USD у колонці C). None, якщо немає/не число."""
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    try:
        if PARAMS not in wb.sheetnames:
            return None
        for row in wb[PARAMS].iter_rows(min_row=1, max_col=3, values_only=True):
            if len(row) > 2 and str(row[2] or "").strip() == FX_KEY:
                v = row[1]
                return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0 else None
        return None
    finally:
        wb.close()


def _settings_fx():
    try:
        from .settings import load_effective
        v = (load_effective()[0].get("zayavky", {}).get("fx_rates") or {}).get("EUR")
        return float(v) if isinstance(v, (int, float)) and v > 0 else None
    except Exception:
        return None



# ------------------------------------------------------------------ 1.21.0: профілі файла (фольга / лаки)
PROFILE = "foil"
PLAN_KEYS = ("I", "L", "O")      # планові дати: формула, але можна перезаписати вручну (програма візьме ручну)
# 1.26.0: суми частин оплати — формула, але клітинка не заблокована: при оплаті іншої суми (напр. більшої по факту)
# вводять фактично сплачену суму поверх формули; програма бере її (ZMoneyManual), «Оновити файл заявок» зберігає
MONEY_EDIT_KEYS = ("G", "K", "P")
F_PLAN_HEAD, F_PLAN_DATA = "F8CBAD", "FCE4D6"   # планові дати — помаранчеві (формула, яку можна змінити)
LAK_SHARES = (0, 100, 0)          # лаки: післяоплата — уся сума одним платежем перед відвантаженням
LAK_PROD_DAYS = 20                # лаки: планова дата виготовлення = дата заявки + 20 днів
LAK_COLS = [
    ("next", "Що далі", "f", "text"),
    ("status", "Статус", "f", "text"),
    ("A", "Дата заявки", "in", "date"),
    ("B", "Внутренний код ТМЦ", "in", "code"),
    ("C", "Наименование", "in", "text"),
    ("V", "Постачальник", "in", "text"),
    ("country", "Країна", "f", "text"),
    ("contract", "Контракт", "f", "text"),
    ("route", "Маршрут доставки", "f", "text"),
    ("D", "Кількість планова", "in", "int"),
    ("unit", "Од. виміру", "in", "mark"),
    ("M", "Кількість фактична", "in", "qty2"),      # 1.27.0: баланс лаків — від фактичної кількості
    ("F", "Сума по замовленню", "in", "money"),
    ("price", "Ціна за од. виміру", "f", "price"),
    ("cur", "Валюта", "f", "mark"),
    ("E", "Баланс (неоплачено)", "f", "money"),
    ("I", "Планова дата виготовлення лаку", "f", "date"),
    ("J", "Фактична дата оплати (після неї — «У дорозі»)", "in", "date"),
    ("eu_disp", "Фактична дата відправлення Європою", "in", "date"),
    ("terms_uk", "Умови доставки посередник - компанія", "in", "text"),
    ("R", "Прихід", "in", "mark"),
]
LAK_BLOCKS = [
    ("Заявка", "next", "C", ("BF8F00", "FFE699", "FFF8E1")),
    ("Постачальник (маршрут — завжди Європа)", "V", "route", ("843C0C", "F8CBAD", "FDF0E8")),
    ("Кількість і вартість, EUR", "D", "E", ("806000", "FFE699", "FFF8E1")),
    ("Виготовлення й оплата (післяоплата)", "I", "J", ("2F5597", "BDD7EE", "EEF4FB")),
    ("Доставка Європою", "eu_disp", "terms_uk", ("548235", "C6E0B4", "F0F7EC")),
    ("Прихід", "R", "R", ("7030A0", "D9C3EC", "F6F0FB")),
]
LAK_PLAN_KEYS = ("I",)
LAK_ALIASES = {
    "J": ["Фактична дата оплати (після неї — «У дорозі»)", "Фактична дата оплати, щоб виїхало від виробника",
          "Фактична дата оплати", "Дата оплати авансу 60% (фактична)", "Дата оплати авансу 60%"],
    "I": ["Планова дата виготовлення лаку", "Планова дата виготовлення", "Орієнтовна дата виготовлення"],
    "E": ["Баланс (неоплачено)", "Баланс", "Баланс, $", "Баланс, євро"],
}
LAK_INPUT_ANY = ("A", "B", "C", "D", "F", "J", "R", "V", "eu_disp", "M")


def _spec(cols, blocks, plan_keys, inputs_any, aliases, profile):
    keys = [c[0] for c in cols]
    return {"COLS": cols, "KEYS": keys, "L": {k: get_column_letter(i) for i, k in enumerate(keys, 1)},
            "LAST_COL": get_column_letter(len(keys)), "NOTE_COL": get_column_letter(len(cols) + 2),
            "FORMULA_KEYS": [c[0] for c in cols if c[2] == "f"], "BLOCKS": blocks, "PLAN_KEYS": plan_keys,
            "INPUT_KEYS_ANY": inputs_any, "ALIASES": aliases, "PROFILE": profile}


FOIL_SPEC = {"COLS": COLS, "KEYS": KEYS, "L": L, "LAST_COL": LAST_COL, "NOTE_COL": NOTE_COL,
             "FORMULA_KEYS": FORMULA_KEYS, "BLOCKS": BLOCKS, "PLAN_KEYS": PLAN_KEYS,
             "INPUT_KEYS_ANY": INPUT_KEYS_ANY, "ALIASES": ALIASES, "PROFILE": "foil"}


def _activate(profile):
    """Перемикає глобальні описи колонок модуля на профіль ('foil' / 'lak'). Повертає попередній профіль."""
    g = globals()
    prev = g["PROFILE"]
    spec = FOIL_SPEC if profile != "lak" else _spec(LAK_COLS, LAK_BLOCKS, LAK_PLAN_KEYS, LAK_INPUT_ANY,
                                                    {**FOIL_SPEC["ALIASES"], **LAK_ALIASES}, "lak")
    g.update(spec)
    return prev


def _col_title(key, cols=None):
    """Заголовок колонки за ключем у описі колонок (типово — поточного профілю модуля)."""
    return next(c[1] for c in (cols if cols is not None else COLS) if c[0] == key)


def detect_profile(path):
    """'lak', якщо файл заявок — лаковий (заголовок «Планова дата виготовлення лаку» або лист «Підказки» лаків),
    інакше 'foil'."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        try:
            ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
            row2 = next(ws.iter_rows(min_row=2, max_row=2, values_only=True), ())
        finally:
            wb.close()
    except Exception:
        return "foil"
    heads = {re.sub(r"\s+", " ", str(v or "")).strip().casefold() for v in row2}
    # ознака лакового файла — заголовок колонки «I» лакового формату (з LAK_COLS, а не окремий літерал)
    return "lak" if _col_title("I", LAK_COLS).casefold() in heads else "foil"


def _lak_formulas(r):
    A, B, D, F, J, V, M = (X(k, r) for k in "ABDFJVM")
    fact = f'IF(N({D})=0,{F},{F}/{D}*IF({M}="",{D},{M}))'
    return {
        "country": sup_text_expr(r, "country"),
        "contract": sup_text_expr(r, "contract"),
        "route": f'IF(AND({B}="",{V}=""),"","{ROUTE_EU}")',
        "price": f'IF(OR({F}="",N({D})=0),"",{F}/{D})',
        "cur": f'IF(AND({B}="",{F}=""),"","EUR")',
        # 1.27.0: від фактичної кількості; до оплати — мінус часткові оплати журналу «Платежі» (частина 2)
        "E": f'IF({F}="","",{fact}-IF({J}<>"",{fact},0))',
        "I": f'IF({A}="","",{A}+{lead_expr(r, "prod")})',
        **_lak_ux_formulas(r),
    }


def _lak_ux_formulas(r):
    A, B, D, F, I, J, M, R, V = (X(k, r) for k in "ABDFIJMRV")
    sup_list = f"'{SUPPLIERS}'!$A$2:$A$200"
    checks = [
        (f'AND({A}<>"",NOT(ISNUMBER({A})))', "⚠ «Дата заявки» — не дата (потрібно ДД.ММ.РРРР, а не текст)"),
        (f'AND({J}<>"",NOT(ISNUMBER({J})))', "⚠ «Фактична дата оплати» — не дата (потрібно ДД.ММ.РРРР)"),
        (f'AND({D}<>"",NOT(ISNUMBER({D})))', "⚠ «Кількість планова» — не число (без літер і «кг»)"),
        (f'AND({F}<>"",NOT(ISNUMBER({F})))', "⚠ «Сума по замовленню» — не число (без літер і валюти)"),
        (f'AND({M}<>"",NOT(ISNUMBER({M})))', "⚠ «Кількість фактична» — не число (без літер і «кг»)"),
        (f'{F}=""', "⚠ Немає суми замовлення — внесіть «Сума по замовленню»"),
        (f'AND({V}<>"",ISNA(MATCH({V},{sup_list},0)))',
         "⚠ Постачальника немає на листі «Постачальники» — додайте його там або оберіть зі списку"),
        (f'AND({J}<>"",{A}<>"",{J}<{A})', "⚠ «Фактична дата оплати» раніша за «Дата заявки» — перевірте дати"),
    ]
    tail = (f'IF({J}="",IF({I}="","Чекаємо виготовлення",IF({I}>TODAY(),"Чекаємо виготовлення до "&{ddmm(I)},'
            f'"Оплатити до "&{ddmm(I)})),"Прийшло? Поставте ✔ у «Прихід»")')
    body = tail
    for cond, msg in reversed(checks):
        body = f'IF({cond},"{msg}",{body})'
    no_code = f'IF(OR({A}<>"",{D}<>"",{F}<>""),"⚠ Немає «Внутренний код ТМЦ» — внесіть код","")'
    nxt = (f'IFERROR(IF({B}="",{no_code},IF({R}<>"","Прийшло",{body})),'
           f'"⚠ У рядку помилка — перевірте дати й суми (жовті клітинки)")')
    st = (f'IFERROR(IF({B}="","",IF({R}<>"","Прийшло",IF({J}<>"","У дорозі (їде Європою)",'
          f'IF(AND({I}<>"",{I}<=TODAY()),"Склад постачальника","У виробництві")))),"⚠ див. «Що далі»")')
    return {"next": nxt, "status": st}


def _lak_compute(row, lt, suppliers):
    lt = row_lead(row, suppliers, lt)
    F, D = _num(row.get("F")), _num(row.get("D"))
    A, J = _d(row.get("A")), _d(row.get("J"))
    out = {}
    sup = _sup_of(row, suppliers)
    has_sup = row.get("V") not in (None, "")
    for k in ("country", "contract"):
        v = (sup or {}).get(k)
        out[k] = "" if not has_sup or v in (None, "") else str(v)
    out["route"] = ROUTE_EU if (row.get("B") not in (None, "") or has_sup) else ""
    out["price"] = F / D if F is not None and D else None
    out["cur"] = "EUR" if (row.get("B") not in (None, "") or F is not None) else ""
    M = _num(row.get("M"))
    tf = None if F is None else (F / D * (M if M is not None else D) if D else F)
    out["E"] = None if F is None else tf - (tf if J else 0)
    out["I"] = None if A is None else A + dt.timedelta(days=lt["production_days"])
    if (row.get("_man") or {}).get("I"):
        out["I"] = row["_man"]["I"]
    out.update(compute_ux_lak(row, out))
    return out


def edit_money_keys():
    """1.26.0: суми частин, які можна редагувати поверх формули (лише фольга; у лаків сум частин немає)."""
    return tuple(k for k in MONEY_EDIT_KEYS if k in L) if PROFILE != "lak" else ()


def _source_manual(path, colmap, plan_keys, money_keys=()):
    """{рядок_файла: {ключ: значення}} — планові дати, введені вручну (клітинка без формули в колонці, де є
    формули). Колонки без жодної формули (старі файли) ручними не вважаються."""
    try:
        wb = openpyxl.load_workbook(path, data_only=False)
    except Exception:
        return {}
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
    out = {}
    for k in tuple(plan_keys) + tuple(money_keys):
        c = colmap.get(k)
        if not c:
            continue
        cells = [(r, ws.cell(r, c).value) for r in range(3, ws.max_row + 1)]
        if not any(isinstance(v, str) and v.startswith("=") for _r, v in cells):
            continue
        for r, v in cells:
            if v is None or (isinstance(v, str) and v.startswith("=")):
                continue
            if k in money_keys:
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    out.setdefault(r, {})[k] = round(float(v), 2)
            elif _d(v) is not None:
                out.setdefault(r, {})[k] = _d(v)
    return out


def build_blank(dst, profile="foil", rows_total=300):
    """1.33.1: порожній файл заявок для нового користувача (з усіма формулами, списками й листом «Як заповнювати»).
    Без нього новачок не мав чистого файла: «Оновити файл заявок» вимагає наявний файл."""
    import tempfile
    cols = LAK_COLS if profile == "lak" else COLS
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(["Заявки"])
    ws.append([c[1] for c in cols])
    tmp = os.path.join(tempfile.mkdtemp(prefix="foilcast_blank_"), "blank_src.xlsx")
    wb.save(tmp)
    try:
        return build(tmp, dst, rows_total, profile=profile)
    finally:
        shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)


def _ver_tuple(v):
    try:
        return tuple(int(x) for x in str(v).strip().split("."))
    except ValueError:
        return ()


def needs_update(path):
    """1.31.0: чи потрібно оновити формат файла заявок. -> причина (текст для людини) або None."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return None
    try:
        ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
        row2 = next(ws.iter_rows(min_row=2, max_row=2, values_only=True), ())
        heads = {re.sub(r"\s+", " ", str(v or "")).strip().casefold() for v in row2}
        ver = None
        if PARAMS in wb.sheetnames:
            for r in wb[PARAMS].iter_rows(min_row=1, max_col=3, values_only=True):
                if len(r) > 2 and str(r[2] or "").strip() == "file_format":
                    ver = r[1]
    finally:
        wb.close()
    if _col_title("B", FOIL_SPEC["COLS"]).casefold() not in heads:
        return None                     # не файл заявок — вирішує перевірка ролі
    if _col_title("next", FOIL_SPEC["COLS"]).casefold() not in heads:
        return "у файлі немає колонок «Що далі» і «Статус» (формат до 1.30.0)"
    if not ver:
        return "формат 1.30.0: у «Що далі» може бути #NAME? (виправлено в 1.31.0), немає кнопок простого / повного вигляду"
    if _ver_tuple(ver) < _ver_tuple(FILE_FORMAT):
        return f"формат файла {ver}, програма працює з {FILE_FORMAT}"
    return None


def update_in_place(path, backup_dir=None, profile=None):
    """1.31.0: оновлює файл заявок на місці. Спершу копія «<назва> (копія ДД.ММ.РРРР ГГ-ХХ).xlsx» у backup_dir
    (типово — папка «Резервні копії» поруч із файлом), потім новий файл записується поверх старого.
    -> (статистика build, шлях копії). Файл, відкритий в Excel, — PermissionError з поясненням."""
    path = os.path.abspath(path)
    folder = backup_dir or os.path.join(os.path.dirname(path), "Резервні копії")
    os.makedirs(folder, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(path))
    backup = os.path.join(folder, f"{stem} (копія {dt.datetime.now():%d.%m.%Y %H-%M-%S}){ext}")
    shutil.copy2(path, backup)
    tmp = os.path.join(os.path.dirname(path), f"~foilcast_{os.getpid()}_{stem}.xlsx")
    try:
        info = build(backup, tmp, profile=profile)
        try:
            os.replace(tmp, path)
        except PermissionError as exc:
            raise PermissionError(f"файл «{os.path.basename(path)}» відкрито в Excel — закрийте його й повторіть "
                                  f"(копію збережено: {backup})") from exc
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return info, backup


def build(src, dst, rows_total=300, lead=None, default_shares=None, clear_default_shares=True, fx_eur=None,
          profile=None):
    """1.21.0: profile — 'foil' (фольга, повний формат) або 'lak' (лаки: без прихованих колонок, післяоплата,
    маршрут Європа, EUR, виготовлення = заявка + 20 дн.). None — визначити за вхідним файлом."""
    prof = profile or detect_profile(src)
    prev = _activate(prof)
    try:
        return _build_impl(src, dst, rows_total, lead, default_shares, clear_default_shares, fx_eur)
    finally:
        _activate(prev)


def _build_impl(src, dst, rows_total=300, lead=None, default_shares=None, clear_default_shares=True, fx_eur=None):
    """src -> новий файл dst у форматі 1.20.0. Ручні частки, що дорівнюють типовим (заповнені автоматично у 1.7–1.8),
    очищаються, щоб працювали умови постачальника (clear_default_shares). Курс EUR→USD: параметр → лист «Параметри»
    вхідного файла → settings.json (zayavky.fx_rates.EUR) → порожньо. Повертає статистику."""
    lak = PROFILE == "lak"
    lead = {**dict(LEAD_DEFAULTS), **LEAD, **({"production_days": LAK_PROD_DAYS} if lak else {}), **(lead or {})}
    if lak and default_shares is None:
        default_shares = list(LAK_SHARES)
    if default_shares is None:
        try:
            from .settings import load_effective
            default_shares = load_effective()[0].get("purchase_forecast", {}).get("shares")
        except Exception:
            default_shares = None
    defaults = [float(x) for x in (default_shares or DEFAULT_SHARES)]
    if fx_eur is None:
        fx_eur = read_fx(src) or _settings_fx()
    data = read_source(src)
    suppliers_rows = read_suppliers(src)
    cleared = 0
    if lak:
        # 1.21.0: лаки — післяоплата: умови всіх постачальників 0 / 100 / 0, маршрут «Європа»
        for sr in suppliers_rows:
            sr["s1"], sr["s2"], sr["s3"], sr["route"] = LAK_SHARES[0], LAK_SHARES[1], LAK_SHARES[2], ROUTE_EU
            if _num(sr.get("prod")) is None:
                sr["prod"] = None
    if clear_default_shares and not lak:
        for row in data:
            if [_num(row.get(c)) for c in "STU"] in ([int(x) if float(x).is_integer() else x for x in defaults],
                                                     list(DEFAULT_SHARES), defaults):
                if row.get("V") in (None, ""):
                    for c in "STU":
                        row[c] = None
                    cleared += 1
    sup_map = {str(r["name"]).strip().casefold(): r for r in suppliers_rows}
    ship2_default = _read_param(src, "ship_share2")
    ship2_default = SHIP2_DEFAULT if ship2_default is None else ship2_default
    view_mode = _read_param_text(src, "view_mode")
    view_mode = VIEW_FULL if str(view_mode or "").strip().casefold() == VIEW_FULL.casefold() else VIEW_SIMPLE
    migrated = migrate_containers(data, read_legacy_containers(src)) if not lak else 0
    groups = groups_from_rows(data) if not lak else {}
    ship_of = ship_shares(data, groups) if not lak else {}
    nosum_ok, sum_cnt = {}, {}
    for i_, g_ in groups.items():
        nosum_ok[g_] = nosum_ok.get(g_, False) or bool(_num(data[i_].get("cont_sum")))
        sum_cnt[g_] = sum_cnt.get(g_, 0) + (1 if _num(data[i_].get("cont_sum")) else 0)
    if len(data) > rows_total:
        rows_total = len(data) + 50
    last = 2 + rows_total
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    thin = Side(style="thin", color="BFBFBF")
    thick = Side(style="medium", color="7F7F7F")
    block_of = {}
    for name, k1, k2, colors in BLOCKS:
        i1, i2 = KEYS.index(k1) + 1, KEYS.index(k2) + 1
        for i in range(i1, i2 + 1):
            block_of[KEYS[i - 1]] = (colors, i == i1)
        c1, c2 = get_column_letter(i1), get_column_letter(i2)
        cell = ws[f"{c1}1"]
        cell.value = name
        cell.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for i in range(i1, i2 + 1):
            ws.cell(1, i).fill = PatternFill("solid", start_color=colors[0])
            ws.cell(1, i).border = Border(left=thick if i == i1 else thin, top=thin, bottom=thin)
        if i2 > i1:
            ws.merge_cells(f"{c1}1:{c2}1")
    missing = [k for k in KEYS if k not in block_of]
    if missing:
        raise RuntimeError(f"Колонки поза блоками: {missing}")
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 60
    # 1.30.0: легенда кольорів у рядку 1 (замість довгої примітки); деталі — лист «Як заповнювати»
    nc = KEYS.__len__() + 2
    for j, (txt, fill, font) in enumerate(LEGEND):
        c = ws.cell(1, nc + j, txt)
        c.fill = PatternFill("solid", start_color=fill)
        c.font = Font(name="Calibri", size=10, bold=True, color=font)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.column_dimensions[get_column_letter(nc + j)].width = 16
    from openpyxl.comments import Comment as _Cm
    ws.cell(2, 1).comment = _Cm(
        "Що далі — наступна дія для рядка або підказка, що виправити (⚠).\n"
        "Кольори клітинок: жовте — вводите ви; сіре — рахує формула; помаранчеве — рахується, але можна вписати своє; "
        "червоне — помилка; зелене — партія прийшла.\nДеталі — лист «" + HINTS_SHEET + "».", "FoilCast")
    ws.cell(2, 1).comment.width, ws.cell(2, 1).comment.height = 380, 170
    note = ws.cell(2, nc, f"Як заповнювати — окремий лист «{HINTS_SHEET}». Простий / повний вигляд — кнопки «1» "
                          f"(простий) і «2» (повний) у лівому верхньому куті над заголовками колонок, або «+» / «−» "
                          f"над окремою групою колонок.")
    ws.merge_cells(start_row=2, start_column=nc, end_row=2, end_column=nc + len(LEGEND) - 1)
    note.font = Font(name="Calibri", size=9, italic=True, color="595959")
    note.alignment = Alignment(wrap_text=True, vertical="top")

    for key, title, kind, fmt in COLS:
        col = L[key]
        colors, first = block_of[key]
        hc = ws[f"{col}2"]
        hc.value = title
        hc.font = Font(name="Calibri", size=10, bold=(kind == "in"), color=F_FONT if kind == "f" else "000000")
        is_plan = key in PLAN_KEYS or key in edit_money_keys()   # 1.26.0: суми частин теж можна змінити
        hc.fill = PatternFill("solid", start_color=(F_PLAN_HEAD if is_plan else F_HEAD) if kind == "f" else IN_HEAD)
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        hc.border = Border(left=thick if first else thin, right=thin, top=thin, bottom=thick)
        ws.column_dimensions[col].width = WIDTH.get(key, 12)
        fill = PatternFill("solid", start_color=(F_PLAN_DATA if is_plan else F_DATA) if kind == "f" else IN_DATA)
        font = Font(name="Calibri", size=10, color=F_FONT if kind == "f" else "000000")
        border = Border(left=thick if first else thin, right=thin, top=thin, bottom=thin)
        align = Alignment(horizontal="center" if fmt in ("date", "pct", "mark", "code", "days") else
                          ("left" if fmt == "text" else "right"), vertical="center")
        prot = Protection(locked=(kind == "f" and not is_plan))   # 1.21.0: планові дати можна змінити
        for r in range(3, last + 1):
            c = ws[f"{col}{r}"]
            c.fill, c.font, c.border, c.alignment, c.protection = fill, font, border, align, prot
            c.number_format = FMT[fmt]

    caches = {}
    n_manual = 0
    n_fixed_k = 0
    for i, r in enumerate(range(3, last + 1)):
        src_row = data[i] if i < len(data) else {}
        row = {}
        for key, title, kind, fmt in COLS:
            if kind == "in":
                v = src_row.get(key)
                if fmt == "date" and isinstance(v, dt.datetime):
                    v = v.date() if v.year >= 1901 else None
                if key == "cur" and v not in (None, ""):
                    v = norm_currency(v) or v
                row[key] = v
                if v not in (None, ""):
                    ws[f"{L[key]}{r}"].value = v
        man = dict(src_row.get("_manual") or {})
        # 1.25.0: 2-га частина вже оплачена (є «Дата оплати авансу 60% (фактична)») і у вихідному файлі її сума була
        # формулою — фіксуємо сплачену суму значенням: нова формула (від фактичної кількості) не змінює сплачене
        if not lak and "K" not in man and src_row.get("J") not in (None, "") and _num(src_row.get("K")) is not None:
            man["K"] = round(_num(src_row.get("K")), 2)
            n_fixed_k += 1
        row["_man"] = man
        # 1.33.1: постачальник уведений, але його немає на листі «Постачальники» — підказка в «Що далі»
        v_ = row.get("V")
        row["_sup_unknown"] = bool(v_ not in (None, "") and str(v_).strip().casefold() not in sup_map)
        if not lak:
            row["_cont_dup"] = i in groups and groups[i][0] == "№" and sum_cnt.get(groups[i], 0) > 1
            row["_cont_nosum"] = i in groups and groups[i][0] == "№" and not nosum_ok.get(groups[i], False)
            # 1.29.0: доставка контейнера за «№ контейнера» (групування рядків Excel більше не використовується)
            row["_ship_cost"] = ship_of.get(i)
            sup_ = _sup_of(row, sup_map) or {}
            row["_ship2"] = _num(sup_.get("ship2")) if _num(sup_.get("ship2")) is not None else ship2_default
        for key, f in formulas(r).items():
            if key in man:
                ws[f"{L[key]}{r}"].value = man[key]       # 1.21.0 / 1.26.0: ручна дата або сума зберігається
            else:
                ws[f"{L[key]}{r}"].value = "=" + f
        caches[r] = {L[k]: v for k, v in compute(row, lead, sup_map, defaults).items() if k not in man}
        # 1.30.0: шаблон нового рядка — порожній рядок таблиці бере валюту, од. виміру й постачальника з рядка вище
        if i >= len(data) and r > 3:
            for k_ in TEMPLATE_KEYS:
                if k_ in L and dict((c[0], c[2]) for c in COLS).get(k_) == "in":
                    c_ = f"{L[k_]}{r - 1}"
                    ws[f"{L[k_]}{r}"].value = f'=IF(${L["B"]}{r}="","",IF({c_}="","",{c_}))'
        n_manual += sum(1 for k in man if k in PLAN_KEYS)

    tbl = Table(displayName=TABLE, ref=f"A2:{LAST_COL}{last}")
    tbl.tableStyleInfo = None
    tbl._initialise_columns()
    f3 = formulas(3)
    for tc, (key, title, *_rest) in zip(tbl.tableColumns, COLS):
        tc.name = title  # назва колонки таблиці = текст заголовка (інакше Excel «відновлює» файл)
        if key in f3:
            tc.calculatedColumnFormula = TableFormula(attr_text=f3[key])
    arrived_id = KEYS.index("R")   # «Прихід»: фільтр «лише порожні»
    tbl.autoFilter = AutoFilter(ref=f"A2:{LAST_COL}{last}",
                                filterColumn=[FilterColumn(colId=arrived_id, filters=Filters(blank=True))])
    ws.add_table(tbl)
    for r in range(3, last + 1):
        if ws[f"{L['R']}{r}"].value not in (None, ""):
            ws.row_dimensions[r].hidden = True

    def rng(key):
        return f"{L[key]}3:{L[key]}{last}"
    dv_q = DataValidation(type="list", formula1='"✔"', allow_blank=True, showErrorMessage=False,
                          showInputMessage=True, promptTitle="Прихід",
                          prompt="Оберіть ✔, якщо партія прийшла: рядок стане зеленим, програма його не рахує. Сховати — необов'язково.")
    dv_q.add(rng("R"))
    dv_p = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True,
                          showErrorMessage=True, errorTitle="Частка авансу",
                          error="Введіть число від 0 до 100 без знака % (наприклад 20). Сума трьох часток = 100.",
                          showInputMessage=True, promptTitle="Частка авансу, %",
                          prompt="Число 0–100 без знака %. Порожньо — частка з умов постачальника або типова. "
                                 "Сума трьох часток = 100.")
    if "S" in L:
        dv_p.add(f"{L['S']}3:{L['U']}{last}")
    dv_u = DataValidation(type="list", formula1=f"='{SUPPLIERS}'!$A$2:$A$200", allow_blank=True,
                          showErrorMessage=False, showInputMessage=True, promptTitle="Постачальник",
                          prompt="Оберіть постачальника зі списку (лист «Постачальники»): країна, контракт, маршрут "
                                 "і частки авансу підтягнуться з довідника.")
    dv_u.add(rng("V"))
    date_prompt = {
        "N": ("Дата відправлення з порту", "Вводиться вручну. Планова дата оплати залишку = ця дата + днів."),
        "pl_plan": ("Планова дата доставки в Польщу", f"Лише для маршруту «{ROUTE_SEA}»: орієнтир для замовлення "
                                                      "фури Європою."),
        "pl_fact": ("Фактична дата прибуття в Польщу", "Коли контейнер фактично прибув у Польщу. З цієї дати партія — "
                                                       "«У дорозі (їде Європою)», до неї — «У дорозі (пливе)»."),
        "eu_disp": ("Фактична дата відправлення Європою", "Коли фура фактично виїхала з Польщі в Україну."),
    }
    if lak:
        date_prompt = {
            "J": ("Фактична дата оплати", "Дата, коли оплатили лак (післяоплата). Після неї партія — «У дорозі (їде "
                                          "Європою)». Порожньо: до планової дати виготовлення — «У виробництві», "
                                          "після — «Склад постачальника» (готове, неоплачене)."),
            "eu_disp": ("Фактична дата відправлення Європою", "Коли машина фактично виїхала від постачальника."),
        }
    # 1.33.1 (тест на новачку): дати, які вводить користувач, — також із перевіркою формату
    date_prompt["A"] = ("Дата заявки", "Дата у форматі ДД.ММ.РРРР (наприклад 01.12.2026).")
    if not lak:
        date_prompt["H"] = ("Дата оплати 1-ї частини", "Коли фактично сплатили 1-шу частину. Порожньо — ще не сплачено.")
        date_prompt["J"] = ("Дата оплати 2-ї частини", "Коли фактично сплатили 2-гу частину. Порожньо — ще не сплачено.")
        date_prompt["Q"] = ("Дата залишкової оплати", "Коли фактично сплатили залишок. Порожньо — ще не сплачено.")
    # 1.21.0: планові дати — підказка «можна змінити»
    for key in PLAN_KEYS:
        date_prompt[key] = ({"I": "Планова дата виготовлення", "L": "Орієнтовна дата поставки",
                             "O": "Дата завершальної оплати"}[key],
                            "Рахується формулою. Щоб задати свою дату — просто введіть її (формула заміниться, "
                            "клітинка стане помаранчево-жирною, програма візьме вашу дату). Повернути розрахунок — "
                            "скопіюйте клітинку з сусіднього рядка цієї колонки.")
    dvs = [dv_q, dv_u] + ([dv_p] if "S" in L else [])
    # 1.26.0: суми частин — підказка «можна ввести фактично сплачену суму»
    money_ttl = {"G": "1-ша частина (аванс)", "K": "2-га частина", "P": "Залишкова сума"}
    for key in edit_money_keys():
        d_ = DataValidation(type="decimal", operator="between", formula1="-1000000000", formula2="1000000000",
                            allow_blank=True, showErrorMessage=True, errorTitle=money_ttl[key],
                            error="Введіть число (суму у валюті рядка).", showInputMessage=True,
                            promptTitle=money_ttl[key],
                            prompt="Рахується формулою. Якщо сплатили іншу суму (напр. більшу по факту) — введіть її "
                                   "поверх формули: клітинка стане помаранчево-жирною, програма й баланс візьмуть "
                                   "вашу суму. Повернути розрахунок — скопіюйте клітинку з сусіднього рядка.")
        d_.add(rng(key))
        dvs.append(d_)
    for key, ttl, prm in (("D", "Кількість планова", "Число без літер і «кг», наприклад 10000."),
                          ("F", "Сума по замовленню", "Число без літер і валюти, наприклад 48450,00."),
                          ("M", "Кількість фактична", "Число без літер і «кг». Порожньо — ще не відомо.")):
        if key in L:
            d_ = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                                showErrorMessage=True, errorTitle=ttl, error="Потрібне число ≥ 0 (без літер, «кг» і валюти).",
                                showInputMessage=True, promptTitle=ttl, prompt=prm)
            d_.add(rng(key))
            dvs.append(d_)
    for key, (ttl, prm) in date_prompt.items():
        if key not in L:
            continue
        d_ = DataValidation(type="date", operator="between", formula1="DATE(1901,1,1)", formula2="DATE(2100,12,31)",
                            allow_blank=True, showErrorMessage=True, errorTitle=ttl,
                            error="Введіть дату у форматі ДД.ММ.РРРР.", showInputMessage=True, promptTitle=ttl,
                            prompt=prm)
        d_.add(rng(key))
        dvs.append(d_)
    dv_w = DataValidation(type="whole", operator="between", formula1="0", formula2="365", allow_blank=True,
                          showErrorMessage=True, errorTitle="Оплата залишку від порту",
                          error="Ціле число днів 0–365.", showInputMessage=True,
                          promptTitle="Оплата залишку від порту, днів",
                          prompt="Порожньо — строк постачальника (лист «Постачальники»), якщо й його немає — "
                                 "типовий з листа «Параметри».")
    if "W" in L:
        dv_w.add(rng("W"))
    dv_c = DataValidation(type="list", formula1='"' + ",".join(CURRENCIES) + '"', allow_blank=True,
                          showErrorMessage=True, errorTitle="Валюта", error="Оберіть USD, EUR або UAH.",
                          showInputMessage=True, promptTitle="Валюта",
                          prompt="USD, EUR або UAH; порожньо — USD. Суми рядка — у цій валюті; у звіті кожна валюта "
                                 "окремою колонкою і окремим планом оплат.")
    if not lak:
        dv_c.add(rng("cur"))
    dv_un = DataValidation(type="list", formula1='"кг"', allow_blank=True, showErrorMessage=False,
                           showInputMessage=True, promptTitle="Од. виміру",
                           prompt="Порожньо — кг. Залишки і списання програма рахує в кг: інша одиниця дасть "
                                  "попередження ZUnitNotKg.")
    dv_un.add(rng("unit"))
    for d_ in [dv_w, dv_c, dv_un] + dvs:
        ws.add_data_validation(d_)
    ws.conditional_formatting.add(
        f"A3:{LAST_COL}{last}", FormulaRule(formula=[f"LEN(TRIM(${L['R']}3))>0"],
                                            fill=PatternFill("solid", start_color=ARR_FILL, end_color=ARR_FILL),
                                            font=Font(color=ARR_FONT), stopIfTrue=True))
    _error_formats(ws, last, lak)
    if "S" in L:
        S_, T_, U_, B_ = L["S"], L["T"], L["U"], L["B"]
        ws.conditional_formatting.add(
            f"{S_}3:{U_}{last}", FormulaRule(
                formula=[f'AND(${B_}3<>"",COUNT(${S_}3:${U_}3)=3,ROUND(N(${S_}3)+N(${T_}3)+N(${U_}3),2)<>100)'],
                fill=PatternFill("solid", start_color=ERR_FILL, end_color=ERR_FILL),
                font=Font(bold=True, color=ERR_FONT)))
    # 1.21.0: планова дата, введена вручну (не формула) — помаранчева жирна; 1.26.0: так само суми частин
    for key in tuple(PLAN_KEYS) + edit_money_keys():
        k_ = L[key]
        ws.conditional_formatting.add(
            f"{k_}3:{k_}{last}", FormulaRule(formula=[f'AND({k_}3<>"",NOT(_xlfn.ISFORMULA({k_}3)))'],
                                             fill=PatternFill("solid", start_color="FFC000", end_color="FFC000"),
                                             font=Font(bold=True, color="000000")))
    ws.freeze_panes = f"{L['C']}3"     # 1.30.0: закріплено «Що далі», «Статус», дату й код
    # Лист «Параметри»: строки (днів) з settings.json → lead_times; на них посилаються формули; курс EUR→USD
    from openpyxl.workbook.defined_name import DefinedName
    pw = wb.create_sheet(PARAMS)
    pw.append(["Параметр", "Днів", "Ключ settings.json"])
    i = 1
    for key, name, label in LEAD_NAMES:
        i += 1
        if lak and key == "production_days":
            label = "Виготовлення лаку: днів від дати заявки (планова дата виготовлення = заявка + ці дні)"
        pw.append([label, lead[key], key])
        wb.defined_names[name] = DefinedName(name, attr_text=f"'{PARAMS}'!$B${i}")
    for k in range(3):
        i += 1
        pw.append([f"Типова {k + 1}-ша частка авансу, % (якщо немає ні ручної, ні постачальника)".replace(
            "2-ша", "2-га").replace("3-ша", "3-тя"), defaults[k], f"default_share{k + 1}"])
        nm = f"Частка{k + 1}_типова"
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"'{PARAMS}'!$B${i}")
    i += 1
    pw.append(["Типова частка доставки контейнера у 2-й частині, % (решта — у залишку; якщо в постачальника не задано)",
               ship2_default, "ship_share2"])
    wb.defined_names[SHIP2_NAME] = DefinedName(SHIP2_NAME, attr_text=f"'{PARAMS}'!$B${i}")
    i += 1
    pw.append(["Вигляд таблиці заявок: «Простий» — ховає довідкові колонки (УКТЗЕД, контракт, умови доставки, "
               "ідентифікатори, частки); «Повний» — показує все. Це вигляд після «Оновити файл заявок»; у самому "
               "файлі перемикайте кнопками «1» / «2» над заголовками колонок",
               view_mode, "view_mode"])
    pw.cell(i, 2).fill = PatternFill("solid", start_color=IN_DATA)
    i += 1
    pw.append(["Версія структури файла (для програми; не змінюйте)", FILE_FORMAT, "file_format"])
    dv_vm = DataValidation(type="list", formula1=f'"{VIEW_SIMPLE},{VIEW_FULL}"', allow_blank=False,
                           showErrorMessage=True, errorTitle="Вигляд", error=f"«{VIEW_SIMPLE}» або «{VIEW_FULL}»")
    dv_vm.add(f"B{i - 1}")
    pw.add_data_validation(dv_vm)
    if not lak:
        i += 1
        pw.append(["Наступний вільний № контейнера (рахується сам)",
                   f"=MAX('{SHEET}'!${L['cont_no']}$3:${L['cont_no']}${last})+1", "next_container"])
        pw.cell(i, 2).number_format = "0"
        pw.cell(i, 2).fill = PatternFill("solid", start_color="E2EFDA")
        pw.cell(i, 2).font = Font(bold=True)
        next_row = i
    i += 1
    pw.append(["Курс EUR → USD: скільки $ за 1 € (довідково; з 1.20.0 у розрахунках не використовується — кожна валюта "
               "рахується окремо)",
               fx_eur, FX_KEY])
    pw.cell(i, 2).number_format = "0.0000"
    pw.cell(i, 2).fill = PatternFill("solid", start_color="FFF2CC")
    wb.defined_names[FX_NAME] = DefinedName(FX_NAME, attr_text=f"'{PARAMS}'!$B${i}")
    dv_fx = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                           showErrorMessage=True, errorTitle="Курс", error="Число > 0, напр. 1,08")
    dv_fx.add(f"B{i}")
    pw.add_data_validation(dv_fx)
    # Лист «Постачальники»: довідник (країна, контракт, маршрут) і умови за замовчуванням
    sw = wb.create_sheet(SUPPLIERS)
    sw.append([t for _k, t, _w in SUP_COLS])
    for row in suppliers_rows:
        sw.append([row.get(k) for k, _t, _w in SUP_COLS])
    for c in sw[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="F8CBAD")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i_, (_k, _t, w) in enumerate(SUP_COLS, 1):
        sw.column_dimensions[get_column_letter(i_)].width = w
    sw.row_dimensions[1].height = 32
    from openpyxl.comments import Comment
    sup_notes = {
        "name": "Назва постачальника — так само, як у колонці «Постачальник» листа заявок (з випадного списку).",
        "country": "Країна постачальника — підтягується в рядок заявки (колонка «Країна»).",
        "contract": "Контракт — підтягується в рядок заявки (колонка «Контракт»).",
        "route": f"«{ROUTE_SEA}» — контейнер морем до Польщі, далі фура: у звіті «У дорозі (пливе)», з фактичної "
                 f"дати прибуття в Польщу — «У дорозі (їде Європою)». «{ROUTE_EU}» — постачальник у Європі, "
                 f"«{ROUTE_UA}» — український трейдер: одразу «їде». Порожньо — маршрут за папкою «Группа ТМЦ» "
                 f"(шаблон виключень програми), інакше «{ROUTE_SEA}».",
        "s1": "Частки оплати постачальника, %. Сума трьох = 100. Діють, якщо в рядку заявки частки порожні. "
              "Приклади: 20 / 60 / 20 — звичайні умови; 50 / 50 / 0 — дві частини, 2-га завершальна (після неї партія "
              "«У дорозі»); 0 / 100 / 0 — післяоплата (лаки): виготовлення від дати заявки, оплата перед відвантаженням.",
        "s2": "2-га частина, %. При 50/50 — тут 50 (це завершальна оплата; 3-тя = 0).",
        "s3": "3-тя (залишкова) частина, %. 0 — умов з третьою частиною немає: тоді 2-га частина — завершальна.",
        "prod": "Скільки днів постачальник виготовляє партію після оплати 1-ї частини. Порожньо — типові дні "
                "з листа «Параметри».",
        "transit": "Скільки днів партія їде після оплати 2-ї частини. Порожньо — типові дні.",
        "rest": "Лише прогноз програми: через скільки днів після оплати 2-ї частини авансу орієнтовно платимо "
                "залишок, поки в заявці немає «Дати відправлення з порту». Порожньо — типові дні.",
        "port": "Через скільки днів після відправлення з порту платимо залишок. Порожньо або 0 — типові дні з "
                "листа «Параметри». Ручне значення в рядку заявки — у пріоритеті.",
        "min_batch": "Мінімальна партія (кг): прогноз закупівель округлює рекомендовану заявку вгору до кратного числа.",
    }
    for k_, txt in sup_notes.items():
        sw[f"{SUP_L[k_]}1"].comment = Comment(txt, "FoilCast")
    sw.freeze_panes = "A2"
    wb.defined_names[SUP_RANGE] = DefinedName(SUP_RANGE, attr_text=f"'{SUPPLIERS}'!$A$2:${SUP_L['comment']}$200")
    dv_d = DataValidation(type="whole", operator="between", formula1="0", formula2="365", allow_blank=True,
                          showErrorMessage=True, errorTitle="Дні", error="Ціле число днів 0–365 (0 або порожньо — типові)")
    dv_d.add(f"{SUP_L['prod']}2:{SUP_L['port']}200")
    dv_m = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                          showErrorMessage=True, errorTitle="Мінімальна партія", error="Число кг ≥ 0")
    dv_m.add(f"{SUP_L['min_batch']}2:{SUP_L['min_batch']}200")
    dv_s = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True,
                          showErrorMessage=True, errorTitle="Частка авансу", error="Число 0–100 без знака %")
    dv_s.add(f"{SUP_L['s1']}2:{SUP_L['s3']}200")
    dv_r = DataValidation(type="list", formula1='"' + ",".join(ROUTES) + '"', allow_blank=True,
                          showErrorMessage=True, errorTitle="Маршрут", error="«" + "», «".join(ROUTES) + "»")
    dv_r.add(f"{SUP_L['route']}2:{SUP_L['route']}200")
    for d_ in (dv_d, dv_m, dv_s, dv_r):
        sw.add_data_validation(d_)
    s1_, s2_, s3_ = SUP_L["s1"], SUP_L["s2"], SUP_L["s3"]
    sw.conditional_formatting.add(
        f"{s1_}2:{s3_}200", FormulaRule(formula=[f'AND($A2<>"",ROUND(N(${s1_}2)+N(${s2_}2)+N(${s3_}2),2)<>100)'],
                                        fill=PatternFill("solid", start_color="FFC000", end_color="FFC000")))
    pw.append([])
    pw.append(["Строки беруться з settings.json програми FoilCast (lead_times). Якщо змінити тут — формули "
               "файла рахуватимуть за новими днями, а програма попередить про розбіжність (ZLeadMismatch). "
               "Курс EUR → USD — довідковий (кожна валюта рахується окремо)."])
    for c in pw[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9D9D9")
    pw.column_dimensions["A"].width = 60
    pw.column_dimensions["B"].width = 9
    pw.column_dimensions["C"].width = 20
    pw.column_dimensions["C"].hidden = True
    # 1.31.0: аркуш без захисту — інакше Excel не дає натискати кнопки групування колонок «1» / «2» / «+» / «−»
    # (простий / повний вигляд). Сірі формули відновлює «Оновити файл заявок».
    ws.protection.sheet = False
    wb.calculation.fullCalcOnLoad = True

    if not lak:
        ws.column_dimensions[L["ship_cost"]].hidden = True      # 1.29.0: розрахунок доступний, але не захаращує таблицю
        # 1.30.0: список № контейнера — 1 … наступний вільний (прихована колонка E листа «Параметри»)
        pw.column_dimensions["E"].hidden = True
        for n_ in range(1, rows_total + 2):
            pw.cell(n_ + 1, 5, n_)
        wb.defined_names[CONT_LIST] = DefinedName(
            CONT_LIST, attr_text=f"OFFSET('{PARAMS}'!$E$2,0,0,MAX(1,MIN({rows_total + 1},'{PARAMS}'!$B${next_row})),1)")
        _container_formats(ws, last)
    simple = view_mode != VIEW_FULL
    _group_columns(ws, [L[k_] for k_ in SIMPLE_HIDE if k_ in L], simple)
    _write_hints(wb, lak, lead)
    if HINTS_SHEET in wb.sheetnames:       # «Як заповнювати» — другим листом, одразу після таблиці
        wb.move_sheet(HINTS_SHEET, offset=-(len(wb.sheetnames) - 2))
    tmp = dst + ".tmp.xlsx"
    wb.save(tmp)
    _inject_cache(tmp, dst, caches)
    os.remove(tmp)
    return {"rows_data": len(data), "rows_total": rows_total, "last": last, "suppliers": len(suppliers_rows),
            "cleared_default_shares": cleared, "fx_eur": fx_eur, "profile": PROFILE, "manual_dates": n_manual, "fixed_adv2": n_fixed_k,
            "manual_money": sum(1 for x in data for k in (x.get("_manual") or {}) if k in edit_money_keys()),
            "eur_rows": sum(1 for r_ in data if norm_currency(r_.get("cur")) == "EUR"),
            "view_mode": view_mode,
            "groups": len({g for g in groups.values() if g[0] == "№"}) if not lak else 0, "migrated_containers": migrated if not lak else 0}


HINTS_SHEET = "Як заповнювати"     # 1.30.0: замість «Підказки»
CONT_LIST = "Контейнери_номери"
TEMPLATE_KEYS = ("cur", "unit", "V")
LEGEND = (("Жовте — вводите", IN_HEAD, "000000"), ("Сіре — рахується", F_HEAD, "404040"),
          ("Помаранчеве — можна змінити", F_PLAN_HEAD, "000000"), ("Червоне — помилка", ERR_FILL, ERR_FONT),
          ("Зелене — прийшло", ARR_FILL, ARR_FONT))


def _group_columns(ws, letters, collapsed):
    """1.31.0: довідкові колонки — групи Excel (кнопки «1» / «2» і «+» / «−»); суміжні колонки — одна група."""
    from openpyxl.utils import column_index_from_string
    idx = sorted(column_index_from_string(c) for c in letters)
    runs = []
    for i in idx:
        if runs and i == runs[-1][1] + 1:
            runs[-1][1] = i
        else:
            runs.append([i, i])
    ws.sheet_properties.outlinePr.summaryRight = True
    ws.sheet_properties.outlinePr.applyStyles = False
    for a, b in runs:
        for i in range(a, b + 1):
            d = ws.column_dimensions[get_column_letter(i)]
            d.outlineLevel = 1
            d.hidden = collapsed
        # кнопка «+» стоїть праворуч від групи: позначка згорнутої групи — на наступній колонці
        if collapsed:
            ws.column_dimensions[get_column_letter(b + 1)].collapsed = True


def _error_formats(ws, last, lak):
    """1.30.0: помилки прямо в рядку — червоним; порада — у «Що далі»."""
    red = dict(fill=PatternFill("solid", start_color=ERR_FILL, end_color=ERR_FILL), font=Font(bold=True, color=ERR_FONT))
    nx, B = L["next"], L["B"]
    # «Що далі»: помилка (⚠) або прострочена оплата
    if lak:
        late = f'AND(LEFT(${nx}3,8)="Оплатити",${L["I"]}3<>"",${L["I"]}3<TODAY())'
    else:
        I_, J_, O_ = L["I"], L["J"], L["O"]
        late = (f'AND(LEFT(${nx}3,8)="Оплатити",OR(AND(${J_}3="",${I_}3<>"",${I_}3<TODAY()),'
                f'AND(${J_}3<>"",${O_}3<>"",${O_}3<TODAY())))')
    ws.conditional_formatting.add(f"{nx}3:{nx}{last}", FormulaRule(formula=[f'OR(LEFT(${nx}3,1)="⚠",{late})'],
                                                                stopIfTrue=True, **red))
    F_ = L["F"]
    ws.conditional_formatting.add(f"{F_}3:{F_}{last}", FormulaRule(formula=[f'AND(${B}3<>"",${F_}3="")'],
                                                                stopIfTrue=True, **red))
    if not lak:
        for k_, d_ in (("G", "H"), ("K", "J"), ("P", "Q")):
            c_ = L[k_]
            ws.conditional_formatting.add(f"{c_}3:{c_}{last}", FormulaRule(
                formula=[f'AND({c_}3<>"",NOT(_xlfn.ISFORMULA({c_}3)),${L[d_]}3="")'], stopIfTrue=True, **red))
CONT_COLORS = ("DDEBF7", "E2EFDA", "FFF2CC", "FCE4D6", "EDE2F6", "D9F2F2")   # колір рядків контейнера за № (по колу)


def _container_formats(ws, last):
    """1.29.0: підсвічування контейнерів і помилок, перевірка введення «№ контейнера»."""
    no, cs, f_ = L["cont_no"], L["cont_sum"], L["F"]
    R = lambda k: f"${L[k]}$3:${L[k]}${last}"
    # червона «Сума контейнера»: сума вписана в кількох рядках одного №
    ws.conditional_formatting.add(f"{cs}3:{cs}{last}", FormulaRule(
        formula=[f'AND(${no}3<>"",{cs}3<>"",COUNTIFS({R("cont_no")},${no}3,{R("cont_sum")},"<>")>1)'],
        fill=PatternFill("solid", start_color="FF0000", end_color="FF0000"), font=Font(bold=True, color="FFFFFF"),
        stopIfTrue=True))
    # червоний №: у контейнера немає суми, або різні постачальники / валюти
    ws.conditional_formatting.add(f"{no}3:{no}{last}", FormulaRule(
        formula=[f'AND(${no}3<>"",OR(SUMIFS({R("cont_sum")},{R("cont_no")},${no}3)=0,'
                 f'COUNTIFS({R("cont_no")},${no}3,{R("V")},"<>"&${L["V"]}3)>0,'
                 f'COUNTIFS({R("cont_no")},${no}3,{R("cur")},"<>"&${L["cur"]}3)>0))'],
        fill=PatternFill("solid", start_color=ERR_FILL, end_color=ERR_FILL), font=Font(bold=True, color=ERR_FONT),
        stopIfTrue=True))
    # колір контейнера за № (6 кольорів по колу) — клітинки «№ контейнера» і «Сума контейнера»
    for k, col in enumerate(CONT_COLORS):
        ws.conditional_formatting.add(f"{no}3:{cs}{last}", FormulaRule(
            formula=[f'AND(ISNUMBER(${no}3),MOD(${no}3-1,{len(CONT_COLORS)})={k})'],
            fill=PatternFill("solid", start_color=col, end_color=col)))
    dv = DataValidation(type="list", formula1=CONT_LIST, allow_blank=True,
                        showErrorMessage=True, errorTitle="№ контейнера",
                        error="Оберіть № зі списку: наявні номери і наступний вільний (останній у списку).",
                        showInputMessage=True, promptTitle="№ контейнера",
                        prompt="Однаковий № — заявки одного контейнера (рядки можуть стояти будь-де). Новий контейнер — "
                               "останній № у списку. Суму доставки впишіть в «Сума контейнера» лише в "
                               "ОДНОМУ рядку контейнера. Одна заявка — № не потрібен.")
    dv.add(f"{no}3:{no}{last}")
    ws.add_data_validation(dv)
    dv2 = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                         showErrorMessage=True, errorTitle="Сума контейнера", error="Число ≥ 0 у валюті заявок.",
                         showInputMessage=True, promptTitle="Сума контейнера",
                         prompt="Вартість доставки контейнера — в одному рядку з цим №. Ділиться між рядками "
                                "контейнера за вагою; частка постачальника — у 2-й частині, решта — у залишку.")
    dv2.add(f"{cs}3:{cs}{last}")
    ws.add_data_validation(dv2)


def _read_param_text(path, key):
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    try:
        if PARAMS not in wb.sheetnames:
            return None
        for row in wb[PARAMS].iter_rows(min_row=1, max_col=3, values_only=True):
            if len(row) > 2 and str(row[2] or "").strip() == key:
                return row[1]
        return None
    finally:
        wb.close()


def _read_param(path, key):
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    try:
        if PARAMS not in wb.sheetnames:
            return None
        for row in wb[PARAMS].iter_rows(min_row=1, max_col=3, values_only=True):
            if len(row) > 2 and str(row[2] or "").strip() == key:
                return _num(row[1])
        return None
    finally:
        wb.close()


def _write_hints(wb, lak, lead):
    """1.30.0: лист «Як заповнювати» — 5 кроків на прикладі одного рядка (без літер колонок і кодів)."""
    ws = wb.create_sheet(HINTS_SHEET)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 100
    pd_ = lead["production_days"]
    sup_step = ("Крок 0. Один раз: постачальник", "Лист «Постачальники» → у першому порожньому рядку впишіть назву "
                "постачальника (так, як писатимете в заявках), країну, маршрут і частки оплати 1-ша / 2-га / 3-тя "
                "(разом 100). Далі постачальник обирається зі списку в колонці «Постачальник». Нового постачальника, "
                "якого немає на листі, файл підкаже в «Що далі»: «⚠ Постачальника немає на листі…».")
    if lak:
        title = "ЛАКИ: як заповнювати (приклад: лак 100 кг, 900 €, постачальник із довідника)"
        rows = [
            sup_step,
            ("Крок 1. Нова заявка", "Жовті клітинки: «Дата заявки» 01.12.2026, «Внутренний код ТМЦ», «Наименование», "
                                    "«Постачальник» (зі списку), «Кількість планова» 100, «Сума по замовленню» 900. "
                                    "«Статус» — «У виробництві»; «Що далі» — «Чекаємо виготовлення до …»."),
            ("Крок 2. Лак готовий", f"Планова дата виготовлення = дата заявки + {pd_} дн. (сіра, можна замінити своєю "
                                    "датою — стане помаранчевою). Після неї «Статус» — «Склад постачальника», «Що далі» — "
                                    "«Оплатити до …» (червоне — дата минула)."),
            ("Крок 3. Оплата", "Внесіть «Фактична дата оплати». «Статус» — «У дорозі (їде Європою)». Якщо прийшло "
                               "менше чи більше — «Кількість фактична»: баланс перерахується."),
            ("Крок 4. Машина виїхала", "За потреби — «Фактична дата відправлення Європою» (довідково)."),
            ("Крок 5. Прийшло", "Оберіть ✔ у «Прихід» — рядок зелений, зі звіту виключається. Більше нічого робити не треба."),
            ("Якщо в «Що далі» ⚠", "Це підказка, що виправити в цьому рядку: дата чи число введені текстом, немає суми, "
                                   "коду чи постачальника. Виправте й підказка зникне сама."),
        ]
    else:
        title = "ФОЛЬГА: як заповнювати (приклад: 1 000 кг, 10 000 $, умови 20 / 60 / 20)"
        rows = [
            sup_step,
            ("Крок 1. Нова заявка", "Жовті клітинки: «Дата заявки» (ДД.ММ.РРРР), «Внутренний код ТМЦ», «Наименование», "
                                    "«Постачальник» (зі списку — умови оплати й строки підтягнуться), «Кількість планова» "
                                    "1000, «Сума по замовленню» 10000 (лише числа, без «кг» і валюти), «Валюта». Валюта, од. "
                                    "виміру й постачальник у новому рядку підставляються з рядка вище — змініть, якщо інші. "
                                    "«Що далі» — «Оплатити 1-шу частину»."),
            ("Крок 2. Оплатили 1-шу частину", "Сума 1-ї частини рахується сама (2 000 = 20 %). Внесіть «Дата оплати 1-ї "
                                              "частини (фактична)». «Статус» — «У виробництві», «Що далі» — «Чекаємо "
                                              f"виготовлення до …» (дата оплати + {pd_} дн.). Якщо сплатили іншу суму — "
                                              "впишіть її поверх формули (помаранчеве) і обов'язково дату оплати."),
            ("Крок 3. Перед 2-ю частиною: факт і контейнер", "Коли дата виготовлення настала: «Статус» — «Склад "
                                              "постачальника», «Що далі» — «Внести «Кількість фактична» → оплатити 2-гу "
                                              "частину до …». Внесіть «Кількість фактична» — 2-га частина перерахується сама. "
                                              "Кілька заявок їдуть одним контейнером: у «№ контейнера» оберіть той самий номер "
                                              "(зі списку; новий — останній номер), а «Сума контейнера» впишіть лише в "
                                              "ОДНОМУ рядку контейнера — програма сама поділить її за вагою."),
            ("Крок 4. Оплатили 2-гу частину", "Внесіть «Дата оплати 2-ї частини (фактична)» — «Статус» стане «У дорозі "
                                              "(пливе)». Після цього не змінюйте «Кількість фактична»: сума 2-ї частини "
                                              "перерахується. Якщо сплатили іншу суму, ніж розраховано, — впишіть її поверх "
                                              "формули (помаранчеве): вона вже не зміниться."),
            ("Крок 5. В дорозі — залишок", "Внесіть «Дата відправлення з порту» — з'явиться дата оплати залишку, «Що далі» — "
                                           "«Оплатити залишок до …». Прибуття в Польщу — «Фактична дата прибуття в Польщу» "
                                           "(статус «їде Європою»). Оплатили — «Дата залишкової оплати (фактична)»."),
            ("Крок 6. Прийшло", "Оберіть ✔ у «Прихід» — рядок зелений і виключається зі звіту. Більше нічого робити не треба."),
            ("Якщо в «Що далі» ⚠", "Це підказка, що виправити в цьому рядку: дата чи число введені текстом (наприклад "
                                   "«10 000 кг»), немає суми, коду чи постачальника, дати йдуть не по порядку, сума "
                                   "контейнера вписана в кількох рядках. Виправте — і підказка зникне сама."),
            ("Кольори", "Жовте — вводите. Сіре — рахується. Помаранчеве — рахується, але можна вписати своє. Червоне — "
                        "помилка: порада в колонці «Що далі». Зелене — прийшло. (Те саме — у примітці до заголовка «Що далі».)"),
            ("Простий / Повний вигляд", "Кнопки «1» (простий) і «2» (повний) у лівому верхньому куті над заголовками "
                                        "колонок; «+» / «−» над групою — показати / сховати лише її. Вигляд, з яким "
                                        "файл створює програма, — лист «Параметри» → «Вигляд таблиці заявок»."),
            ("Захист аркуша", "Аркуш не захищений (інакше кнопки вигляду не працюють). Сірі клітинки — формули: не "
                              "вписуйте в них. Якщо формулу випадково стерли — у програмі «Оновити файл заявок» "
                              "відновить її."),
        ]
    ws.append([title, ""])
    for a, b in rows:
        ws.append([a, b])
    from openpyxl.styles import Alignment as _Al, Font as _Fo
    ws["A1"].font = _Fo(bold=True, size=13)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).font = _Fo(bold=True)
        ws.cell(r, 2).alignment = _Al(wrap_text=True, vertical="top")
        ws.cell(r, 1).alignment = _Al(wrap_text=True, vertical="top")


def _inject_cache(src, dst, caches):
    """Записує кеш формул у XML листа: число/дата → <v>, текст → t="str" <v>текст</v>, порожньо → t="str" <v></v>."""
    with zipfile.ZipFile(src) as zi:
        names = zi.namelist()
        files = {n: zi.read(n) for n in names}
    sheet = "xl/worksheets/sheet1.xml"
    x = files[sheet].decode("utf-8")
    fcols = {L[k] for k in FORMULA_KEYS}
    pat = re.compile(r'<c r="([A-Z]{1,3})(\d+)"((?:\s+(?!t=)[\w:]+="[^"]*")*)(?:\s+t="[^"]*")?\s*>\s*(<f>[^<]*</f>)'
                     r'\s*(?:<v\s*/>|<v>[^<]*</v>)?\s*</c>')
    hits = [0]

    def rep(m):
        col, r, attrs, f = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        if col not in fcols or r not in caches or col not in caches[r]:
            return m.group(0)
        hits[0] += 1
        v = caches[r][col]
        if v is None or v == "":
            return f'<c r="{col}{r}"{attrs} t="str">{f}<v></v></c>'
        if isinstance(v, str):
            return f'<c r="{col}{r}"{attrs} t="str">{f}<v>{html.escape(v, quote=False)}</v></c>'
        if isinstance(v, dt.date):
            v = _serial(v)
        return f'<c r="{col}{r}"{attrs}>{f}<v>{round(v, 10)!r}</v></c>'
    x = pat.sub(rep, x)
    # 1.31.0: рівень групування колонок — щоб Excel показав кнопки «1» / «2» (openpyxl не пише outlineLevelCol)
    if 'outlineLevel="1"' in x and "outlineLevelCol" not in x:
        x = re.sub(r"<sheetFormatPr\b", '<sheetFormatPr outlineLevelCol="1"', x, count=1)
    need = sum(len(c) for c in caches.values())
    if hits[0] != need:
        raise SystemExit(f"Кеш формул записано для {hits[0]} з {need} клітинок — збірку зупинено")
    files[sheet] = x.encode("utf-8")
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for n in names:
            zo.writestr(n, files[n])


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if "--new" in argv:       # 1.33.1: python -m foilcast.engine.zayavky_file --new ВИХІД.xlsx [--profile lak]
        ap0 = argparse.ArgumentParser(description="Порожній файл заявок")
        ap0.add_argument("--new", dest="dst", required=True)
        ap0.add_argument("--profile", choices=("foil", "lak"), default="foil")
        a0 = ap0.parse_args(argv)
        res = build_blank(a0.dst, a0.profile)
        print(f"Готово: {a0.dst} — порожній файл заявок ({a0.profile}), рядків таблиці {res['rows_total']}")
        return 0
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--rows", type=int, default=300)
    ap.add_argument("--profile", choices=("foil", "lak"), default=None,
                    help="foil — фольга; lak — лаки (типово — за вхідним файлом)")
    a = ap.parse_args(argv)
    if os.path.abspath(a.src) == os.path.abspath(a.dst):
        raise SystemExit("Вихідний файл не може збігатися з вхідним")
    res = build(a.src, a.dst, a.rows, profile=a.profile)  # noqa
    print(f"Готово: {a.dst} — рядків з даними {res['rows_data']}, рядків таблиці {res['rows_total']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
