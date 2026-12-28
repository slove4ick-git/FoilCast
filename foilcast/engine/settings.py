"""Налаштування: defaults -> settings.json (користувацькі) -> параметри запуску.

Єдине джерело правил (SSOT). Опис правил у звіті генерується з effective settings.
"""
import copy
import json
import os
import sys

from . import profile as _profile
from . import terms as _terms
from foilcast import i18n as _i18n
from foilcast.i18n import _L

DEFAULTS = {
    # Профіль вхідного формату (foilcast/profiles/<id>.json): заголовки й ознаки вхідних файлів. Змінюється лише тут або
    # в settings.json / --input-profile; engine працює з ідентифікаторами полів, а не з текстом заголовків.
    "input_profile": _profile.DEFAULT_ID,
    # 3.0: імпорт текстових форматів (CSV / JSON / буфер). auto — визначати за даними колонки; типове значення діє лише
    # для двозначних випадків («1,234», «05/06/2026») і ЗАВЖДИ повідомляється в «Проблеми» (ImportAmbiguous).
    # 4.0: режим «лише залишки і списання»: orders = "off" ігнорує файл заявок (звіт без оплат і станів «у дорозі»);
    # "auto" (типово) — заявки використовуються, якщо файл задано
    "inputs": {"orders": "auto"},
    # 6.0: бізнес-значення профілю: names — назви для токенів @@…@@ у текстах (посередник, компанія, ERP); решта — у settings профілю
    "business": {"names": {}},
    # 0.7.0: маршрути (етапи поставки) і строки за групою / постачальником — з профілю (docs/BUSINESS.md)
    "routes": {},
    "lead_rules": {"group": {}, "supplier": {}},
    # 6.0: підтримувані валюти (порядок = порядок колонок), їх знаки; курси — zayavky.fx_rates (задає користувач, офлайн)
    "currencies": {"supported": ["USD", "EUR", "UAH", "CNY"], "symbols": {"USD": "$", "EUR": "€", "UAH": "грн", "CNY": "¥"}},  # i18n:skip
    # 5.0: мови. report — звіт, шаблони, повідомлення engine; ui — вікна. auto = мова системи (а якщо не підтримується — en);
    # допустимо також uk | en | zh-CN. Змінна оточення FOILCAST_LANG діє, лише коли тут "auto".
    "language": {"report": "auto", "ui": "auto"},
    "import": {
        "encoding": "auto",              # auto | utf-8 | gb18030 | cp1251 | …
        "delimiter": "auto",             # auto | , | ; | tab | |
        "decimal": "auto",               # auto | , | .   (десятковий роздільник чисел)
        "default_decimal": ",",          # для двозначного «1,234» (профіль може змінити)
        "date_order": "auto",            # auto | DMY | MDY   (для ДД/ММ/РРРР)
        "default_date_order": "DMY",
        "excel_text": "coerce",          # coerce | off — обережно читати ТЕКСТОВІ клітинки Excel/ODS як числа/дати (звітується)
        "convert_units": True,           # т / г / lb -> кг з явним коефіцієнтом (UnitConverted)
        "validate": True,                # перевірки імпорту: дублі, написання, сумнівні значення
    },
    # 2.0 (фаза 2): заголовки вхідних файлів — у профілі вхідного формату (foilcast/profiles/example_ua_two_row.json)
    "sources": _profile.sources(),
    "zayavky": {
        # 0.10.0: додаткові заголовки колонок файла заявок {ключ колонки: [назви]} — для власних/старих назв
        "header_aliases": {},
        "rules_version": "1.32.0",
        "block_title": "Заявки та оплати",
        "today": "",
        "min_valid_date": "1901-01-01",
        "move_qty_source": "fact_if_filled",
        "qty_column": "qty",
        "skip_arrived": True,
        "date_fields": ["date_req", "adv1_date", "prod_date", "adv2_date", "port_date", "delivery_date", "rest_date",
                        "rest_paid_date", "poland_plan", "poland_fact", "eu_dispatch"],
        "money_fields": ["balance", "total", "adv1", "adv2", "rest_sum"],
        "currency_default": "USD",
        "fx_rates": {"USD": 1.0, "EUR": None},
        "number_fields": ["qty", "balance", "total", "adv1", "adv2", "qty_fact", "rest_sum", "share1", "share2",
                          "share3", "port_days"],
        "columns": [
            {"id": "date_req", "title": "Дата заявки", "field": "date_req", "format": "date"},
            {"id": "qty", "title": "К-сть по заявці", "field": "qty", "format": "qty", "subtotal": True},
            {"id": "total", "title": "Загальна вартість (факт / план), $", "format": "money",
             "subtotal": True},
            {"id": "unpaid", "title": "Неоплачено, $", "format": "money", "subtotal": True},
            {"id": "adv1", "title": "1-ша частина, $", "field": "adv1", "format": "money",
             "subtotal": True},
            {"id": "adv1_plan", "title": "Планова дата оплати 1-ї частини", "field": "date_req",
             "format": "date"},
            {"id": "prod_date", "title": "Орієнтовна дата виготовлення", "field": "prod_date", "format": "date"},
            {"id": "adv2_plan", "title": "Планова дата оплати 2-ї частини", "field": "prod_date",
             "format": "date"},
            {"id": "adv2", "title": "2-га частина, $", "field": "adv2", "format": "money",
             "subtotal": True},
            {"id": "delivery_date", "title": "Орієнтовна дата поставки", "field": "delivery_date",
             "format": "date"},
            {"id": "rest_date", "title": "Дата завершальної оплати (планова)", "field": "rest_date",
             "format": "date"},
            {"id": "rest_sum", "title": "Завершальна оплата, $", "field": "rest_sum", "format": "money",
             "subtotal": True},
            {"id": "in_production", "title": "У виробництві", "format": "qty", "subtotal": True},
            {"id": "supplier_stock", "title": "Склад постачальника", "format": "qty", "subtotal": True},
            {"id": "in_transit_sea", "title": "У дорозі (пливе)", "format": "qty", "subtotal": True},
            {"id": "awaiting_eu", "title": "Очікує транспорту для перевезення Європою", "format": "qty", "subtotal": True},
            {"id": "in_transit_eu", "title": "У дорозі (їде Європою)", "format": "qty", "subtotal": True},
            {"id": "eu_plan", "title": "Планова дата поставки в Європу", "field": "poland_plan", "format": "date"}
        ],
        "state_rules": [
            {"name": "аванс @@P2@@% оплачено, у Європі (маршрут «Європа» / «Україна» або є фактична дата прибуття в "
                     "Польщу чи відправлення Європою)",
             "column": "in_transit_eu", "if": "_transit_eu", "cond": "filled"},
            # 0.7.0: у хабі (Польща) — настала планова дата доставки в Польщу або є фактична дата прибуття, а фура ще не виїхала
            {"name": "аванс @@P2@@% оплачено, контейнер у хабі (настала планова дата доставки в Польщу або є фактична дата "
                     "прибуття), фактичної дати відправлення Європою ще немає",
             "column": "awaiting_eu", "if": "_awaiting_eu", "cond": "filled"},
            {"name": "аванс @@P2@@% оплачено, контейнер пливе (маршрут «Море + Європа»)",
             "column": "in_transit_sea", "if": "_transit_sea", "cond": "filled"},
            {"name": "виготовлено (дата виготовлення ≤ сьогодні), аванс @@P2@@% не оплачено",
             "column": "supplier_stock", "if": "prod_date", "cond": "reached"},
            {"name": "аванс @@P1@@% оплачено", "column": "in_production", "if": "adv1_date", "cond": "filled"}
        ],
        "hide_rules": [
            {"name": "аванс @@P1@@% оплачено", "if": "adv1_date", "hide": ["adv1", "adv1_plan"]},
            {"name": "аванс @@P2@@% оплачено (чекаємо прихід)", "if": "adv2_date",
             "hide": ["adv1", "adv1_plan", "adv2", "adv2_plan", "prod_date"]},
            {"name": "залишок оплачено", "if": "rest_paid_date",
             "hide": ["adv1", "adv1_plan", "adv2", "adv2_plan", "prod_date", "rest_date", "rest_sum"]}
        ],
        "unpaid_parts": [
            {"sum": "adv1", "paid_if": "adv1_date"},
            {"sum": "adv2", "paid_if": "adv2_date"},
            {"sum": "rest_sum", "paid_if": "rest_paid_date"}
        ],
        "multi_batch_dates": "earliest",
        "currency": "$",
        "adv2_share": 0.6,
        "adv1_share": 0.2,
        "forecast": {"enabled": True, "font_color": "808080"},
        "overpaid_title": "Переплата / до повернення",
        "calc_tolerance": 1.0,
        "no_advance_warn_days": 30,
        "max_valid_year": 2100,
        "date_order": ["date_req", "adv1_date", "prod_date", "adv2_date", "port_date", "delivery_date",
                       "rest_paid_date"],
        "multi_batch_fill": "E4DFEC",
        "payment_types": [
            {"id": "adv1", "title": "1-ша частина", "sum": "adv1", "paid_if": "adv1_date", "plan": "date_req"},
            {"id": "adv2", "title": "2-га частина", "sum": "adv2", "paid_if": "adv2_date", "plan": "prod_date"},
            {"id": "rest", "title": "Завершальна оплата", "sum": "rest_sum", "paid_if": "rest_paid_date",
             "plan": "rest_date"}
        ],
        # 0.1.0: від якої події (дати) рахувати планову дату кожної частини — опційно; "default" = як раніше (профіль /
        # стандартні правила). Події: zayavky.TRIGGER_EVENTS; days — зсув від дати події (може бути від'ємним)
        "payment_triggers": {"adv1": {"event": "default", "days": 0}, "adv2": {"event": "default", "days": 0},
                             "rest": {"event": "default", "days": 0}},
        "payment_plan": {
            "sheet": "План оплат",
            "data_sheet": "Оплати_список",
            "default_mode": "Протерміновані + оплати на N днів наперед",
            "default_days": 7,
            "plan_days": 14,
            "chart_days": 30,
            "chart_weeks": 13,
            "list_order": ["Завершальна оплата", "2-га частина", "1-ша частина"],
            "include_forecast_default": "Ні",
            "modes": ["Протерміновані", "Оплати на N днів наперед", "Протерміновані + оплати на N днів наперед"]
        }
    },
    "lead_times": {
        "_comment": "Єдине місце для строків (днів). Ті самі значення пишуться на лист «Параметри» файла заявок "
                    "(tools/build_zayavky_file.py); програма звіряє їх і попереджає про розбіжність. "
                    "rest_after_port_days — оплата залишку після «Дата відправлення з порту» (типово; постачальник "
                    "і ручне значення в рядку — у пріоритеті); rest_days — лише прогноз: днів після оплати 2-ї "
                    "частини авансу, поки дату відправлення з порту не введено.",
        "production_days": 50,
        "transit_days": 60,
        "rest_days": 60,
        "rest_after_port_days": 20
    },
    "stock_status": {
        "_comment": "B3/B4: «Запасу вистачить, днів» — червоний, якщо менше циклу закупівлі (виготовлення + доставка), "
                    "жовтий — якщо менше циклу + yellow_extra_days.",
        "yellow_extra_days": 40
    },
    "report_date": {
        "_comment": "D1/D2: дата звіту (для станів партій, прогнозів, плиток). source: stock — з заголовка «Остаток на "
                    "ДД.ММ.РРРР» файла Залишків; system — системна дата. zayavky.today / --today мають пріоритет. "
                    "max_gap_days — допуск розбіжності дат файлів (StaleFiles).",
        "source": "stock",
        "max_gap_days": 7
    },
    "risk_checks": {
        "_comment": "R1: захисні перевірки ризиків запасу та споживання.",
        "dead_stock_months": 12,
        "stock_drop_percent": 70,
        "consumption_spike_percent": 150,
        "consumption_compare_months": 3,
        "_spike_comment": "1.18.0 Ф8: ConsumptionSpike — останній ПОВНИЙ місяць проти середнього consumption_compare_months "
                          "повних місяців перед ним (місяць без списань = 0); поточний неповний місяць — за темпом "
                          "(факт / днів минуло × днів у місяці) з тим самим порогом consumption_spike_percent; "
                          "consumption_pace_min_days — мінімум днів поточного місяця для перевірки темпу.",
        "consumption_pace_min_days": 7,
        "_partial_comment": "1.18.0 Ф1: PartialWriteoffMonth — остання «Дата операции» у «Списано» раніше за останній "
                            "день останнього повного місяця перед датою звіту більше ніж на partial_month_tolerance_days "
                            "днів (вихідні / дні без списань). Лише попередження: місяць з прогнозу не виключається.",
        "partial_month_tolerance_days": 3
    },
    "hide_service_sheets": True,
    "seasonality": {
        "_comment": "C6: сезонність прогнозу вмикається сама, коли історія списань ≥ min_months повних місяців.",
        "enabled": True,
        "min_months": 12,
        "min_index": 0.2,
        "max_index": 3.0
    },
    "consolidation": {
        "_comment": "C5: зведення прогнозу за товщиною (… AL) і шириною (… мм) з назви матеріалу.",
        "enabled": True,
        "thickness_regex": "(\\d+(?:[.,]\\d+)?)\\s*(?:мкм|mkm|мк)?\\s*[AАaа][LlЛл]",  # i18n:skip
        "width_regex": "(\\d{2,4}(?:[.,]\\d+)?)\\s*мм"  # i18n:skip
    },
    "compare_previous": {
        "_comment": "C2: порівняння з попереднім звітом — найновіший result_*.xlsx у папці результату.",
        "enabled": True
    },
    "exceptions_file": "",
    "_payment_summary_comment": "1.23.0: окремий файл «План_оплат_фольга_лаки_….xlsx» у папці результату після кожного "
                                "формування з файлом заявок: останній звіт фольги + останній звіт лаків. stale_days — "
                                "через скільки днів звіт іншого профілю вважати застарілим (попередження).",
    "payment_summary": {"enabled": False, "stale_days": 7},
    "excluded_warn_ratio": 0.5,
    "_markup_comment": "1.22.0: націнка посередника @@INT@@, % від суми платежу постачальнику (@@INT_SUPPLIER@@). "
                       "Типово default_pct; окремі папки / коди — шаблон виключень, лист «Націнка посередника» (повний "
                       "шлях «Группа ТМЦ» або Внутренний код ТМЦ). Змінюється у «Налаштування».",
    # 6.0: посередник — ВИМКНЕНО типово; профіль (business.settings.markup) вмикає його зі своїми значеннями й назвами
    "markup": {"enabled": False, "default_pct": 0.0, "supplier_suffix": "(@@INT_SUPPLIER@@)",  # i18n:skip
               "markup_title": "@@INT_MARKUP@@", "total_title": "@@INT_TOTAL@@"},  # i18n:skip
    "_problems_visibility_comment": "1.20.0: видимість попереджень за кодом: {\"ZLeadByFolder\": {\"app\": false, "
                                    "\"file\": true}} — app: у вікні програми; file: у файлі результату («Проблеми», "
                                    "«Огляд»). Типово обидва true. Змінюється у «Налаштування» → «Попередження…».",
    "problems_visibility": {},
    "exceptions_sheet": "Виключені групи",
    "unit_kg": list(_profile.aliases(_profile.DEFAULT_ID)["unit_kg"]),
    "purchase_forecast": {
        "enabled": True,
        "sheet": "Прогноз закупівель",
        "avg_months": 3,
        "safety_months": 1,
        "horizon_months": 6,
        "min_batch_kg": 0,
        "_review_comment": "1.18.0 Ф3: review_months — на скільки місяців наперед одна рекомендована заявка (1–6): "
                           "покриває місяці від приходу + review_months; запізнілі місяці з тим самим приходом "
                           "об'єднуються. 1 — як 1.17.1 для вчасних заявок.",
        "review_months": 2,
        "shares": [20, 60, 20],
        "price_source": "zayavky",
        "_method_comment": "1.17.0: method — avg (середнє за avg_months, C6) | ly_month (місяць минулого року) | "
                           "ly_season (місяць минулого року ± season_window з вагами season_weights). Для ly_*: "
                           "ly_years auto — 2 роки, якщо історії вистачає; trend — коефіцієнт «останні months міс. / "
                           "ті самі місяці минулого року» в межах [min; max]; outlier_cap — місяць минулого року не "
                           "більше factor × медіана ненульових місяців коду за 12 міс.; історія < min_history_months "
                           "— для всього звіту fallback.",
        "method": "avg",
        "season_window": 1,
        "season_weights": [0.25, 0.5, 0.25],
        "ly_years": "auto",
        "trend": {"enabled": True, "months": 3, "min": 0.5, "max": 2.0},
        "outlier_cap": {"enabled": False, "factor": 3},
        "min_history_months": 13,
        "fallback": "avg",
        "_stage3_comment": "1.17.0 етап 3: stock_days_basis — forecast («Запасу вистачить, днів» проходом уперед по "
                           "помісячному прогнозу) | history (як у 1.16.0: Всього / середнє); safety_basis — avg (як "
                           "у 1.16.0: страховий = safety_months × прогноз цього місяця) | forecast (прогноз на "
                           "safety_months наступних місяців); show_legacy_stock_days — колонка «Днів (за середнім, "
                           "1.16)» на листі прогнозу для порівняння.",
        "stock_days_basis": "forecast",
        "safety_basis": "avg",
        "show_legacy_stock_days": True,
        "_level_comment": "1.17.0 етап 5: level — code (кожен код окремо, як 1.16) | spec (коди з однаковою "
                          "специфікацією «товщина × ширина» з назви, у кг, рахуються разом: попит і баланс запасу — "
                          "сумою; рекомендована кількість ділиться між кодами за часткою списання за 12 міс., "
                          "без списань — порівну; коди без розпізнаної специфікації — окремо, як code).",
        "level": "code",
        "_backtest_comment": "1.17.0 етап 6: перевірка точності методів на історії — для останніх months повних "
                             "місяців кожен метод прогнозує місяць так, ніби прогноз складали напередодні; WAPE = "
                             "Σ|факт − прогноз| ÷ Σ факт, загалом і за специфікаціями. Лише рекомендація — метод не "
                             "перемикається. Потрібно ≥ min_history_months + months місяців історії.",
        "backtest": {"enabled": True, "months": 3}
    },
    "profile": "foil",
    "_profiles_comment": "1.21.0: профілі обробки. foil — фольга (Залишки + Списано + Довідник + Заявки, прогноз). "
                         "lak — лаки: лише Довідник ТМЦ + файл заявок, без прогнозу; післяоплата 0/100/0, "
                         "виготовлення = заявка + 20 дн., маршрут «Європа», валюта EUR. Профіль обирається у вікні "
                         "програми («Матеріал») або --profile у CLI; значення профілю накладаються на налаштування.",
    "profiles": {},
    "layout": [
        {"title": "", "header": "merge", "columns": [
            {"id": "group", "width": 18.2}, {"id": "code", "width": 11}, {"id": "name", "width": 21},
            {"id": "price", "width": 12}, {"id": "currency", "width": 9}, {"id": "days_in", "width": 12},
            {"id": "date_in", "width": 11}, {"id": "days_move", "width": 12}, {"id": "date_move", "width": 11}]},
        {"title": "Заявки та оплати", "columns": [
            {"id": "z:date_req", "width": 13}, {"id": "z:prod_date", "width": 13},
            {"id": "z:delivery_date", "width": 13}]},
        {"title": "", "header": "merge", "columns": [{"id": "unit", "width": 7}]},
        {"title": "@@COMPANY@@", "columns": [  # i18n:skip
            {"id": "ost_qty", "title": "{top} {sub}", "width": 13},
            {"id": "ost_price", "title": "{sub}", "width": 12, "hidden": True},
            {"id": "ost_sum", "title": "{sub}", "width": 15, "hidden": True},
            {"id": "res_qty", "title": "{top} {sub}", "width": 13},
            {"id": "res_sum", "title": "{sub}", "width": 15, "hidden": True},
            {"id": "free_qty", "title": "{top} {sub}", "width": 13},
            {"id": "free_sum", "title": "{sub}", "width": 15, "hidden": True}]},
        {"title": "", "header": "row2", "columns": [
            {"id": "z:qty", "width": 13}, {"id": "z:in_production", "width": 13},
            {"id": "z:supplier_stock", "width": 13}, {"id": "z:in_transit_sea", "width": 13},
            {"id": "z:awaiting_eu", "width": 15}, {"id": "z:in_transit_eu", "width": 13}, {"id": "z:eu_plan", "width": 13},
            {"id": "calc:total_all", "width": 13}, {"id": "calc:stock_days", "width": 11},
            {"id": "calc:status", "width": 16}]},
        {"title": "План оплат", "columns": [
            {"id": "z:total", "width": 15}, {"id": "z:unpaid", "width": 13}, {"id": "z:adv1", "width": 13},
            {"id": "z:adv1_plan", "width": 11}, {"id": "z:adv2_plan", "width": 13}, {"id": "z:adv2", "width": 15},
            {"id": "z:rest_date", "width": 11}, {"id": "z:rest_sum", "width": 15}]},
        {"title": "{writeoff}", "columns": [{"id": "months", "width": 13}]}
    ],
    "header_scan_rows": 30,
    "group_sources": [
        "dovidnyk",
        "zalyshky",
        "spysano"
    ],
    "name_sources": [
        "dovidnyk",
        "zalyshky",
        "spysano"
    ],
    "group_separator": " - ",
    "group_root": "Материалы - Папір - Фольга",  # i18n:skip
    "zalyshky_sum_fields": [
        "ost_qty",
        "ost_sum",
        "res_qty",
        "res_sum",
        "free_qty",
        "free_sum"
    ],
    "zalyshky_max_fields": [
        "date_move",
        "date_in"
    ],
    "zalyshky_price_rule": [
        "ost_price",
        "ost_qty",
        "ost_sum"
    ],
    "max_outline_depth": 7,
    "no_group_label": "(Група не визначена)",
    "only_with_activity": False,
    "subtotals": "formulas",
    # 0.8.0 (фаза 7): копії звіту без Excel поруч із книгою — <result>.html (один файл, фільтри й сортування) і <result>_csv/*.csv
    "exports": {"html": True, "csv": True, "csv_delimiter": ";"},
    # 0.9.0 (фаза 8): оновлення програми. mode: off (типово) | folder (локальна/мережева папка-дзеркало) | github
    # (публічний репозиторій «власник/назва», releases/latest без токена). Адрес у коді немає; ключі підпису —
    # лише foilcast/update_keys.json у збірці (не тут). auto_check — фонова перевірка при запуску і кожні 4 год.
    "update": {"mode": "off", "folder_path": "", "github_repo": "", "auto_check": True},
    "months_continuous": True,
    "month_names": [
        "Січень",
        "Лютий",
        "Березень",
        "Квітень",
        "Травень",
        "Червень",
        "Липень",
        "Серпень",
        "Вересень",
        "Жовтень",
        "Листопад",
        "Грудень"
    ],
    "writeoff_block_title": "Списано у виробництво (Кол-во)",
    "name_mismatch_warn_ratio": 0.5,
    "output_name": "result_{date}.xlsx",
    "output_columns": [
        {
            "id": "group",
            "title": "Группа ТМЦ"
        },
        {
            "id": "code",
            "title": "Внутренний код ТМЦ"
        },
        {
            "id": "name",
            "title": "Наименование"
        },
        {
            "id": "price",
            "src": "dovidnyk",
            "format": "price"
        },
        {
            "id": "currency",
            "src": "dovidnyk",
            "format": "text"
        },
        {
            "id": "days_in",
            "src": "dovidnyk",
            "format": "int"
        },
        {
            "id": "days_move",
            "src": "dovidnyk",
            "format": "int"
        },
        {
            "id": "date_move",
            "src": "zalyshky",
            "format": "date"
        },
        {
            "id": "date_in",
            "src": "zalyshky",
            "format": "date"
        },
        {
            "id": "unit",
            "src": "zalyshky",
            "format": "text"
        },
        {
            "id": "ost_qty",
            "src": "zalyshky",
            "format": "qty",
            "subtotal": True
        },
        {
            "id": "ost_price",
            "src": "zalyshky",
            "format": "price"
        },
        {
            "id": "ost_sum",
            "src": "zalyshky",
            "format": "money",
            "subtotal": True
        },
        {
            "id": "res_qty",
            "src": "zalyshky",
            "format": "qty",
            "subtotal": True
        },
        {
            "id": "res_sum",
            "src": "zalyshky",
            "format": "money",
            "subtotal": True
        },
        {
            "id": "free_qty",
            "src": "zalyshky",
            "format": "qty",
            "subtotal": True
        },
        {
            "id": "free_sum",
            "src": "zalyshky",
            "format": "money",
            "subtotal": True
        }
    ]
}

USER_SETTINGS_FILE = "settings.json"


def app_root():
    """Корінь застосунку: для EXE — папка EXE, для джерел — корінь проєкту."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


MK = "_mk"


def money_base_title(title):
    t = str(title or "")
    return (t[:-3], ", $") if t.endswith(", $") else (t, "")


def _ensure_awaiting_state(eff):
    """0.7.0: стан «Очікує транспорту для перевезення Європою» у розділі zayavky зі старого settings.json (без rules_version
    міграції): колонка — після «У дорозі (пливе)», правило стану — після правила «їде Європою». Ідемпотентно."""
    zs = eff.get("zayavky") or {}
    cols = zs.get("columns") or []
    ids = [c.get("id") for c in cols]
    if "awaiting_eu" in ids or "in_transit_sea" not in ids:
        return
    ref = next(c for c in DEFAULTS["zayavky"]["columns"] if c["id"] == "awaiting_eu")
    cols.insert(ids.index("in_transit_sea") + 1, copy.deepcopy(ref))
    rules = zs.get("state_rules") or []
    if not any(r.get("column") == "awaiting_eu" for r in rules):
        rr = next(r for r in DEFAULTS["zayavky"]["state_rules"] if r["column"] == "awaiting_eu")
        j = next((k for k, r in enumerate(rules) if r.get("column") == "in_transit_eu"), None)
        rules.insert(j + 1 if j is not None else 0, copy.deepcopy(rr))


def _apply_markup_columns(eff):
    """1.22.0: грошові колонки блоку заявок — суми «посередник - виробник» (суфікс у назві) + поруч колонка націнки  # i18n:skip
    «компанія - посередник» (id «<id>_mk»). Те саме в layout: «z:<id>_mk» одразу після «z:<id>». Ідемпотентно."""  # i18n:skip
    mk = eff.get("markup") or {}
    zs = eff.get("zayavky") or {}
    cols = zs.get("columns") or []
    if not mk.get("enabled"):                      # 6.0: без посередника — колонок націнки й суфікса «посередник - виробник» немає
        return
    if any(str(c.get("id", "")).endswith(MK) for c in cols):
        return
    suf, mtitle = mk.get("supplier_suffix", "(@@INT_SUPPLIER@@)"), mk.get("markup_title",  # i18n:skip
                                                                             "@@INT_MARKUP@@")  # i18n:skip
    out, mids = [], []
    for c in cols:
        if c.get("format") == "money":
            base, cur = money_base_title(c["title"])
            c2 = dict(c, title=f"{base} {suf}{cur}", base_title=base)
            m = {"id": c["id"] + MK, "title": f"{mtitle}: {base}{cur}", "format": "money",
                 "subtotal": bool(c.get("subtotal")), "markup_of": c["id"], "base_title": f"{mtitle}: {base}"}
            out += [c2, m]
            mids.append(c["id"])
        else:
            out.append(c)
    zs["columns"] = out
    for b in eff.get("layout") or []:
        new = []
        for spec in b.get("columns", []):
            new.append(spec)
            sid = spec.get("id", "")
            if sid.startswith("z:") and sid[2:] in mids:
                new.append({"id": sid + MK, "width": spec.get("width", 13)})
        b["columns"] = new


# 1.23.0: міграція settings.json між версіями правил заявок (rules_version)
MIGRATE_SECTIONS = (("zayavky",), ("sources", "zayavky"))


def _compatible(user_v, def_v):
    if isinstance(def_v, bool) or isinstance(user_v, bool):
        return isinstance(def_v, bool) and isinstance(user_v, bool)
    if def_v is None:
        return isinstance(user_v, (int, float, str)) or user_v is None
    if isinstance(def_v, (int, float)):
        return isinstance(user_v, (int, float))
    return isinstance(user_v, type(def_v))


def _migrate_dict(user_d, def_d, prefix, kept, reset):
    """Новий розділ = типовий; поверх — сумісні скалярні значення користувача (рекурсивно). Списки (колонки, правила,
    види оплат, поля) — структурні: завжди нові. Невідомі ключі (немає в нових правилах) — відкидаються."""
    out = copy.deepcopy(def_d)
    for k, v in user_d.items():
        path = f"{prefix}{k}"
        if k.startswith("_") or k == "rules_version":
            continue
        if k not in def_d:
            reset.append(path + _L(" (немає в нових правилах)"))
            continue
        dv = def_d[k]
        if isinstance(dv, dict) and isinstance(v, dict):
            out[k] = _migrate_dict(v, dv, path + ".", kept, reset)
        elif isinstance(dv, (list, tuple)) or isinstance(v, (list, tuple)):
            if v != dv:
                reset.append(path)
        elif _compatible(v, dv):
            if v != dv:
                kept.append(path)
            out[k] = copy.deepcopy(v)
        else:
            reset.append(path + _L(" (інший тип)"))
    return out


DEFAULT_UNIT = {"uk": "кг", "en": "kg", "zh-CN": "公斤"}  # i18n:skip
PART_TYPE_TITLES = {"lc": {"uk": "Акредитив", "en": "Letter of credit", "zh-CN": "信用证"}}


def _resolve_part_titles(eff, lang):
    """Назви частин оплати з профілю, задані словником мов -> текст мовою звіту."""
    for pt in ((eff.get("zayavky") or {}).get("payment_types") or []):
        d = pt.get("title_i18n")
        if isinstance(d, dict) and d:
            pt["title"] = d.get(lang) or d.get("en") or next(iter(d.values()))


def material_to_profile(m):
    """0.7.0: опис матеріалу профілю (business.materials.<id>) -> накладка налаштувань (`profiles.<id>`), як у профілю лаків.
    Короткі ключі: title, file_suffix, unit {label: текст | {мова: текст}, aliases: [...]}, consolidation {enabled, thickness_regex,
    width_regex}, containers, summary_keep_prod_date, forecast (true / false), lead_times; решта — `settings` (сирі налаштування)."""
    out = copy.deepcopy(m.get("settings") or {})
    for k in ("title", "file_suffix", "summary_keep_prod_date", "lead_times"):
        if k in m:
            out[k] = copy.deepcopy(m[k])
    unit = m.get("unit")
    if isinstance(unit, dict):
        if unit.get("aliases"):
            out["unit_kg"] = [str(a) for a in unit["aliases"]]
        if unit.get("label"):
            out.setdefault("business", {}).setdefault("names", {})["UNIT"] = copy.deepcopy(unit["label"])
    if isinstance(m.get("consolidation"), dict):
        out["consolidation"] = {k: v for k, v in m["consolidation"].items() if k in ("enabled", "thickness_regex", "width_regex")}
    if "containers" in m:
        out.setdefault("zayavky", {})["containers"] = bool(m["containers"])
    if "forecast" in m:
        out.setdefault("purchase_forecast", {})["enabled"] = bool(m["forecast"])
    return out


def business_to_settings(biz):
    """Секція `business` профілю -> фрагмент налаштувань (SSOT бізнес-правил, docs/BUSINESS.md). Короткі розділи:
        intermediary {enabled, default_pct}      — посередник і націнка (типово вимкнено)
        payment      {shares: [a, b, c]}         — схема оплат: до 3 частин, сума 100 (напр. [30, 70, 0], [100, 0, 0])
        currencies   {supported, default, symbols, fx_rates} — валюти; курси задає користувач (офлайн)
        lead_times   {production_days, transit_days, rest_days, rest_after_port_days}
        route        {default: sea_europe | europe | ukraine}
    Сирі налаштування (`business.settings`) накладаються поверх — для всього іншого."""
    out = {}
    inter = biz.get("intermediary")
    if isinstance(inter, dict):
        out["markup"] = {k: inter[k] for k in ("enabled", "default_pct") if k in inter}
    pay = biz.get("payment")
    if isinstance(pay, dict) and isinstance(pay.get("parts"), list):
        # 0.7.0: частини оплати — назва, тригер (подія + днів), тип (advance / final / lc); до 3 частин (як колонки файла заявок)
        pts = copy.deepcopy(DEFAULTS["zayavky"]["payment_types"])
        for i, part in enumerate(pay["parts"][:3]):
            if not isinstance(part, dict):
                continue
            title = part.get("title") or (PART_TYPE_TITLES.get(part.get("type")) if part.get("type") == "lc" else None)
            if isinstance(title, dict):
                pts[i]["title_i18n"] = dict(title)
            elif isinstance(title, str) and title:
                pts[i]["title"] = title
            trg = part.get("trigger") or ({"event": "shipment", "days": 0} if part.get("type") == "lc" else None)
            if isinstance(trg, dict):
                pts[i]["trigger"] = {"event": trg.get("event"), "days": int(trg.get("days") or 0)}
            if part.get("type"):
                pts[i]["kind"] = part["type"]
        out.setdefault("zayavky", {})["payment_types"] = pts
    if isinstance(pay, dict) and pay.get("shares"):
        sh = [float(x) for x in pay["shares"]]
        sh = (sh + [0.0, 0.0, 0.0])[:3]
        out.setdefault("purchase_forecast", {})["shares"] = [int(x) if float(x).is_integer() else x for x in sh]
        out.setdefault("zayavky", {}).update({"adv1_share": sh[0] / 100.0, "adv2_share": sh[1] / 100.0})
    cur = biz.get("currencies")
    if isinstance(cur, dict):
        spec = {k: cur[k] for k in ("supported", "symbols") if k in cur}
        if spec:
            out["currencies"] = spec
        zs = out.setdefault("zayavky", {})
        if cur.get("default"):
            zs["currency_default"] = str(cur["default"]).upper()
        if isinstance(cur.get("fx_rates"), dict):
            zs["fx_rates"] = dict(cur["fx_rates"])
    if isinstance(biz.get("lead_times"), dict):
        lt = dict(biz["lead_times"])
        rules = {k: lt.pop(k) for k in ("by_group", "by_supplier") if isinstance(lt.get(k), dict)}
        out["lead_times"] = lt
        if rules:
            out["lead_rules"] = {"group": rules.get("by_group", {}), "supplier": rules.get("by_supplier", {})}
    rt = biz.get("route")
    if isinstance(rt, dict) and rt.get("default"):
        out.setdefault("zayavky", {})["route_default"] = rt["default"]
    if isinstance(biz.get("routes"), dict):
        out["routes"] = dict(biz["routes"])
    if isinstance(biz.get("materials"), dict):
        out["profiles"] = {mid: material_to_profile(m) for mid, m in biz["materials"].items()
                           if isinstance(m, dict) and not str(mid).startswith("_")}
    return out


def defaults_for(profile_id=None):
    """Типові налаштування для профілю вхідного формату: DEFAULTS + sources / unit_kg з профілю (SSOT заголовків)."""
    pid = profile_id or DEFAULTS["input_profile"]
    out = copy.deepcopy(DEFAULTS)
    out["input_profile"] = pid
    out["sources"] = _profile.sources(pid)
    out["unit_kg"] = list(_profile.aliases(pid)["unit_kg"])
    prof = _profile.load(pid)
    # ієрархія груп і формати чисел/дат — властивості системи обліку, тому типові значення беруться з профілю
    h = prof.get("hierarchy") or {}
    if h.get("separator"):
        out["group_separator"] = h["separator"]
    if "root" in h:
        out["group_root"] = h["root"]
    if h.get("max_depth"):
        out["max_outline_depth"] = int(h["max_depth"])
    for k, v in (prof.get("formats") or {}).items():
        out["import"][k] = v
    biz = prof.get("business") or {}                         # 6.0: бізнес-правила профілю (див. docs/BUSINESS.md)
    out = deep_merge(out, business_to_settings(biz))
    if biz.get("settings"):
        out = deep_merge(out, biz["settings"])
    out["business"] = {"names": dict(biz.get("names") or {}), "title": biz.get("title") or ""}
    return out


def migrate_user(user, defaults=None):
    """-> (user з перенесеними розділами zayavky / sources.zayavky, [перенесені шляхи], [оновлені шляхи])."""
    defaults = defaults or DEFAULTS
    user = copy.deepcopy(user)
    kept, reset = [], []
    for sec in MIGRATE_SECTIONS:
        d, ddef = user, defaults
        for k in sec[:-1]:
            d, ddef = d.get(k) if isinstance(d.get(k), dict) else {}, ddef[k]
        uv = d.get(sec[-1])
        if not isinstance(uv, dict):
            continue
        new = _migrate_dict(uv, ddef[sec[-1]], ".".join(sec) + ".", kept, reset)
        for k_ in [k_ for k_ in uv if k_.startswith("_")]:
            new[k_] = uv[k_]                     # коментарі користувача зберігаються
        if sec == ("zayavky",):
            new["rules_version"] = DEFAULTS["zayavky"]["rules_version"]
        d[sec[-1]] = new
    return user, kept, reset


def migrate_settings_file(settings_path=None):
    """Записує міграцію у settings.json, якщо rules_version застарів. Перед записом — копія
    settings.json.bak_<стара версія>. -> (шлях копії або None, перенесені, оновлені)."""
    import shutil
    path = settings_path or os.environ.get("FOILCAST_SETTINGS_PATH") or os.path.join(app_root(), USER_SETTINGS_FILE)
    if not os.path.isfile(path):
        return None, [], []
    with open(path, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    uz = data.get("zayavky")
    if not isinstance(uz, dict) or uz.get("rules_version") == DEFAULTS["zayavky"]["rules_version"]:
        return None, [], []
    old_v = str(uz.get("rules_version") or "old")
    bak = f"{path}.bak_{old_v}"
    shutil.copy2(path, bak)
    new, kept, reset = migrate_user(data)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(new, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    os.replace(tmp, path)
    return bak, kept, reset


def deep_merge(base, extra):
    out = copy.deepcopy(base)
    for k, v in (extra or {}).items():
        if k.startswith("_"):
            continue
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def business_names(eff):
    """Назви для токенів `@@…@@` з ефективних налаштувань: `business.names` профілю + частки схеми оплат (P1, P2, P3, SCHEME, SCHEME_SP)."""
    names = dict((eff.get("business") or {}).get("names") or {})
    names.setdefault("UNIT", dict(DEFAULT_UNIT))           # 0.7.0: одиниця кількості матеріалу (business.materials.<id>.unit)
    sh = (eff.get("purchase_forecast") or {}).get("shares") or [20, 60, 20]
    try:
        g = [f"{float(x):g}" for x in sh]
    except (TypeError, ValueError):
        g = ["20", "60", "20"]
    names.update({"P1": g[0], "P2": g[1], "P3": g[2] if len(g) > 2 else "0", "SCHEME": "/".join(g), "SCHEME_SP": " / ".join(g)})
    return names


def apply_context(eff, scheme_of=None):
    """Робить активними бізнес-значення профілю: назви для токенів, схему оплат, валюти. Викликається запуском обробки й вікнами.
    scheme_of — налаштування, з яких брати назви часток схеми (@@P1@@ …): для матеріалу — базові налаштування профілю, бо ці
    числа входять у назви колонок файла заявок (напр. «Дата оплати авансу 60%»)."""
    names = business_names(eff)
    if scheme_of is not None:
        names.update({k: v for k, v in business_names(scheme_of).items() if k in ("P1", "P2", "P3", "SCHEME", "SCHEME_SP")})
    _i18n.set_names(names)
    cur = eff.get("currencies") or {}
    _terms.set_currencies(cur, (eff.get("zayavky") or {}).get("currency_default"))
    _terms.set_flags(markup=bool((eff.get("markup") or {}).get("enabled")))
    _terms.set_routes(eff.get("routes"))
    from . import zayavky_file as _zf                # 0.10.0: приватні заголовки файла заявок (zayavky.header_aliases)
    _zf.set_extra_aliases((eff.get("zayavky") or {}).get("header_aliases"))
    return eff


def activate_profile(profile_id=None):
    """Робить активними назви й схему оплат профілю вхідного формату — для вікон і допоміжних викликів поза запуском обробки."""
    try:
        eff = defaults_for(profile_id)
    except _profile.ProfileError:
        eff = {}
    # 0.1.0: власні назви користувача (settings.json → business.names, zayavky.header_aliases) мають перевагу над
    # назвами профілю й у вікнах / шаблонах — лише для профілю, вибраного в settings.json (назви належать йому).
    # Читається «сирий» settings.json: load_effective повертає вже локалізовані тексти.
    try:
        path = os.environ.get("FOILCAST_SETTINGS_PATH") or os.path.join(app_root(), USER_SETTINGS_FILE)
        with open(path, "r", encoding="utf-8-sig") as fh:
            user = json.load(fh)
        user_pid = user.get("input_profile") or DEFAULTS["input_profile"]
        if eff and isinstance(user, dict) and (profile_id or DEFAULTS["input_profile"]) == user_pid:
            names = (user.get("business") or {}).get("names")
            if isinstance(names, dict) and names:
                eff["business"]["names"] = {**eff["business"].get("names", {}), **names}
            ha = (user.get("zayavky") or {}).get("header_aliases")
            if isinstance(ha, dict):
                eff.setdefault("zayavky", {})["header_aliases"] = ha
    except (OSError, ValueError, AttributeError):          # немає / пошкоджений settings.json — назви профілю
        pass
    apply_context(eff)
    return _i18n.get_names()


def load_effective(settings_path=None, overrides=None, apply_language=False):
    """Повертає (effective_settings, warnings, used_settings_path).

    Мова звіту: apply_language=True (запуск обробки) — береться з overrides / settings.json / системи й ВСТАНОВЛЮЄТЬСЯ як поточна;
    інакше (допоміжні виклики з engine, GUI) поточна мова не змінюється, якщо мову явно не задано в overrides."""
    warnings = []
    path = settings_path or os.environ.get("FOILCAST_SETTINGS_PATH") or os.path.join(app_root(), USER_SETTINGS_FILE)
    user = {}
    if os.path.isfile(path):
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                user = json.load(fh)
            if not isinstance(user, dict):
                raise ValueError(_L("корінь JSON має бути об'єктом"))
        except Exception as exc:
            warnings.append(_terms.Tagged(_L("settings.json не прочитано ({exc}); використано типові налаштування", exc=exc),
                                          "settings_unreadable"))
            user = {}
    else:
        warnings.append(_terms.Tagged(_L("settings.json не знайдено ({path}); використано типові налаштування", path=path),
                                      "settings_missing"))
        path = None
    # 5.0: мова звіту — до першого повідомлення (їх тексти залежать від мови)
    _explicit = ((overrides or {}).get("language") or {}).get("report")
    _lp = _explicit or ((user.get("language") if isinstance(user, dict) else None) or {}).get("report") or "auto"
    if apply_language or _explicit:
        try:
            _rl = _i18n.set_language(_lp, "report")
        except ValueError:
            _rl = _i18n.set_language("auto", "report")
            warnings.append(_L("language.report='{p1}' не підтримується; використано мову системи ({lang})", p1=_lp, lang=_rl))
    else:
        _rl = _i18n.report_lang()
    # Профіль вхідного формату: параметри запуску → settings.json → типовий. Невідомий / пошкоджений профіль — попередження
    # і типовий профіль (не мовчки): користувач бачить, що заголовки читаються за іншим профілем.
    pid = (overrides or {}).get("input_profile") or user.get("input_profile") or DEFAULTS["input_profile"]
    try:
        base = defaults_for(pid)
    except _profile.ProfileError as exc:
        warnings.append(_terms.Tagged(_L("input_profile='{pid}': {exc}; використано '{_profile_DEFAULT_ID}'", pid=pid, exc=exc, _profile_DEFAULT_ID=_profile.DEFAULT_ID),
                                      "input_profile_invalid"))
        pid = _profile.DEFAULT_ID
        base = defaults_for(pid)
    uz = user.get("zayavky")
    if isinstance(uz, dict) and uz.get("rules_version") != DEFAULTS["zayavky"]["rules_version"]:
        # 1.23.0: міграція замість скидання — сумісні значення (числа, рядки, перемикачі) переносяться, структурні
        # (списки колонок, правил, видів оплат) беруться з нових правил
        user, kept, reset = migrate_user(user, base)
        old_v = uz.get("rules_version") or _L("без rules_version")
        warnings.append(
            _L("settings.json: розділ «zayavky» від іншої версії правил ({old_v}) — rules_version "
            "{old_v} → {p1}: перенесено ваших значень {p2}", old_v=old_v, p1=DEFAULTS['zayavky']['rules_version'], p2=len(kept))
            + (f" ({', '.join(kept[:8])}{'…' if len(kept) > 8 else ''})" if kept else "")
            + _L("; оновлено до нових правил {p1}", p1=len(reset))
            + (f" ({', '.join(reset[:8])}{'…' if len(reset) > 8 else ''})" if reset else "")
            + _L(". Щоб записати це у файл (з копією settings.json.bak_…) — «Налаштування» → «Зберегти»."))
    eff = deep_merge(base, user)
    eff = deep_merge(eff, overrides or {})
    eff["input_profile"] = pid
    if apply_language:                                       # запуск обробки: назви з профілю діють для всіх текстів звіту
        apply_context(eff)
    eff["language"] = {**{"report": "auto", "ui": "auto"}, **(eff.get("language") if isinstance(eff.get("language"), dict) else {})}
    for _ch in ("report", "ui"):
        if eff["language"].get(_ch) not in ("auto", "uk", "en", "zh-CN") + ((_i18n.PSEUDO,) if os.environ.get("FOILCAST_PSEUDO") else ()):
            warnings.append(_L("language.{ch}='{p1}' не підтримується; використано 'auto'", ch=_ch, p1=eff["language"].get(_ch)))
            eff["language"][_ch] = "auto"
    # 1.21.0: профіль обробки (lak — лаки) накладається поверх; явні overrides — ще раз поверх профілю
    prof = eff.get("profile") or "foil"
    if prof != "foil":
        pv = (eff.get("profiles") or {}).get(prof)
        if pv is None:
            warnings.append(_L("profile='{prof}' невідомий; використано 'foil'", prof=prof))
            eff["profile"] = "foil"
        else:
            _base_eff = eff
            eff = deep_merge(eff, {k: v for k, v in pv.items() if k not in ("title", "file_suffix")})
            eff = deep_merge(eff, {k: v for k, v in (overrides or {}).items() if k != "profile"})
            if apply_language:                       # 0.7.0: одиниця / назви / маршрути матеріалу
                apply_context(eff, scheme_of=_base_eff)
    apply_payment_triggers(eff, warnings)
    if eff.get("subtotals") not in ("formulas", "values"):
        warnings.append(_L("subtotals='{p1}' невідоме; використано 'formulas'", p1=eff.get('subtotals')))
        eff["subtotals"] = "formulas"
    pf = eff.get("purchase_forecast", {})
    if pf.get("method", "avg") not in ("avg", "ly_month", "ly_season"):
        warnings.append(_L("purchase_forecast.method='{p1}' невідомий; використано 'avg'", p1=pf.get('method')))
        pf["method"] = "avg"
    if pf.get("fallback", "avg") != "avg":
        warnings.append(_L("purchase_forecast.fallback='{p1}' не підтримується; використано 'avg'", p1=pf.get('fallback')))
        pf["fallback"] = "avg"
    for key, allowed, dflt in (("stock_days_basis", ("forecast", "history"), "forecast"),
                               ("safety_basis", ("avg", "forecast"), "avg"),
                               ("level", ("code", "spec"), "code")):
        if pf.get(key, dflt) not in allowed:
            warnings.append(_L("purchase_forecast.{key}='{p1}' невідоме; використано '{dflt}'", key=key, p1=pf.get(key), dflt=dflt))
            pf[key] = dflt
    if not isinstance(pf.get("show_legacy_stock_days", True), bool):
        warnings.append(_L("purchase_forecast.show_legacy_stock_days має бути true/false; використано true"))
        pf["show_legacy_stock_days"] = True
    if str(pf.get("ly_years", "auto")) not in ("auto", "1", "2"):
        warnings.append(_L("purchase_forecast.ly_years='{p1}' невідоме; використано 'auto'", p1=pf.get('ly_years')))
        pf["ly_years"] = "auto"
    try:
        rm = int(pf.get("review_months", 2))
    except (TypeError, ValueError):
        rm = 0
    if not 1 <= rm <= 6:
        warnings.append(_L("purchase_forecast.review_months='{p1}' поза межами 1–6; використано 2", p1=pf.get('review_months')))
        rm = 2
    pf["review_months"] = rm
    inp = eff.setdefault("inputs", {})
    if inp.get("orders") not in ("auto", "off"):
        warnings.append(_L("inputs.orders='{p1}' невідоме; використано 'auto'", p1=inp.get('orders')))
        inp["orders"] = "auto"
    imp = eff.setdefault("import", {})
    for key, allowed, dflt in (("decimal", ("auto", ",", "."), "auto"), ("default_decimal", (",", "."), ","),
                               ("date_order", ("auto", "DMY", "MDY"), "auto"), ("default_date_order", ("DMY", "MDY"), "DMY")):
        if imp.get(key) not in allowed:
            warnings.append(_L("import.{key}='{p1}' невідоме; використано '{dflt}'", key=key, p1=imp.get(key), dflt=dflt))
            imp[key] = dflt
    if imp.get("excel_text") not in ("coerce", "off"):
        warnings.append(_L("import.excel_text='{p1}' невідоме; використано 'coerce'", p1=imp.get('excel_text')))
        imp["excel_text"] = "coerce"
    for key in ("convert_units", "validate"):
        if not isinstance(imp.get(key, True), bool):
            warnings.append(_L("import.{key} має бути true/false; використано true", key=key))
            imp[key] = True
    depth = int(eff.get("max_outline_depth", 7))
    if not (1 <= depth <= 7):
        warnings.append(_L("max_outline_depth має бути 1..7 (обмеження Excel); встановлено 7"))
        eff["max_outline_depth"] = 7
    # 5.0: відображувані тексти налаштувань (заголовки колонок, назви місяців, режими …) — мовою звіту; заголовки ВХІДНИХ файлів
    # (sources.*.fields) не чіпаються, підписи джерел — перекладаються
    _ensure_awaiting_state(eff)                # 0.7.0: стан «Очікує транспорту…» і для старого розділу zayavky
    eff = _i18n.localize_tree(eff, _rl)
    _resolve_part_titles(eff, _rl)
    _apply_markup_columns(eff)                 # після локалізації: підписи колонок будуються з уже перекладених назв
    _i18n.sources_labels(eff.get("sources", {}), _rl)
    # назви аркушів Excel із налаштувань (переклад міг вийти за 31 символ) — до допустимих
    for _path in (("zayavky", "payment_plan", "sheet"), ("zayavky", "payment_plan", "data_sheet"), ("purchase_forecast", "sheet"),
                  ("exceptions_sheet",)):
        _d = eff
        for _k in _path[:-1]:
            _d = _d.get(_k) if isinstance(_d, dict) else None
        if isinstance(_d, dict) and isinstance(_d.get(_path[-1]), str):
            _d[_path[-1]] = _terms.safe_sheet_name(_d[_path[-1]])
    return eff, warnings, path


# Параметри, які користувач змінює у вікні «Налаштування» (A3): шлях у settings.json -> (тип, мін, макс)
PAYMENT_PART_IDS = ("adv1", "adv2", "rest")
PAYMENT_EVENTS = ("order", "advance1_paid", "production", "shipment", "hub_arrival", "dispatch", "delivery")


def apply_payment_triggers(eff, warnings):
    """0.1.0: користувацький вибір події для частин оплати (zayavky.payment_triggers) поверх профілю. "default" — тригер
    профілю (або стандартна планова дата) без змін. -> eff (змінюється на місці)."""
    zs = eff.get("zayavky") or {}
    ut = zs.get("payment_triggers")
    if not isinstance(ut, dict):
        return eff
    for pt in zs.get("payment_types") or []:
        cfg = ut.get(pt.get("id"))
        if not isinstance(cfg, dict):
            continue
        ev = cfg.get("event", "default")
        if ev in (None, "", "default"):
            continue
        if ev not in PAYMENT_EVENTS:
            warnings.append(_L("zayavky.payment_triggers.{pid}.event='{ev}' невідома; залишено типове правило", pid=pt.get("id"), ev=ev))
            continue
        try:
            days = int(cfg.get("days") or 0)
        except (TypeError, ValueError):
            warnings.append(_L("zayavky.payment_triggers.{pid}.days має бути цілим; використано 0", pid=pt.get("id")))
            days = 0
        pt["trigger"] = {"event": ev, "days": max(-365, min(365, days))}
        pt["trigger_src"] = "user"
    return eff

EDITABLE = {
    ("markup", "default_pct"): (float, 0, 100),
    ("lead_times", "production_days"): (int, 1, 365),
    ("lead_times", "transit_days"): (int, 1, 365),
    ("lead_times", "rest_days"): (int, 0, 365),
    ("lead_times", "rest_after_port_days"): (int, 0, 365),
    ("purchase_forecast", "avg_months"): (int, 1, 12),
    ("purchase_forecast", "safety_months"): (float, 0, 12),
    ("purchase_forecast", "horizon_months"): (int, 1, 24),
    ("purchase_forecast", "min_batch_kg"): (float, 0, 1000000),
    ("purchase_forecast", "review_months"): (int, 1, 6),
    ("purchase_forecast", "shares", 0): (float, 0, 100),
    ("purchase_forecast", "shares", 1): (float, 0, 100),
    ("purchase_forecast", "shares", 2): (float, 0, 100),
    ("zayavky", "payment_plan", "default_days"): (int, 0, 365),
    ("zayavky", "payment_plan", "plan_days"): (int, 0, 365),
    # 1.17.0: метод прогнозу списання (engine/demand.py). CHOICE — вибір зі списку допустимих значень.
    ("purchase_forecast", "method"): ("choice", ("avg", "ly_month", "ly_season"), None),
    ("purchase_forecast", "season_window"): (int, 1, 3),
    ("purchase_forecast", "ly_years"): ("choice", ("auto", "1", "2"), None),
    ("purchase_forecast", "trend", "enabled"): ("choice", (True, False), None),
    ("purchase_forecast", "trend", "months"): (int, 1, 6),
    ("purchase_forecast", "trend", "min"): (float, 0.1, 1),
    ("purchase_forecast", "trend", "max"): (float, 1, 5),
    ("purchase_forecast", "outlier_cap", "enabled"): ("choice", (True, False), None),
    ("purchase_forecast", "outlier_cap", "factor"): (float, 1.5, 10),
    ("purchase_forecast", "min_history_months"): (int, 13, 36),
    # 1.17.0 етап 3
    ("purchase_forecast", "stock_days_basis"): ("choice", ("forecast", "history"), None),
    ("purchase_forecast", "safety_basis"): ("choice", ("avg", "forecast"), None),
    ("purchase_forecast", "show_legacy_stock_days"): ("choice", (True, False), None),
    # 1.17.0 етап 5
    ("purchase_forecast", "level"): ("choice", ("code", "spec"), None),
    # 1.17.0 етап 6
    ("purchase_forecast", "backtest", "enabled"): ("choice", (True, False), None),
    ("purchase_forecast", "backtest", "months"): (int, 1, 12),
    # 0.1.0: від якої події рахувати частини оплати (опційно; "default" — без змін)
    **{("zayavky", "payment_triggers", _p, "event"): ("choice", ("default",) + PAYMENT_EVENTS, None) for _p in PAYMENT_PART_IDS},
    **{("zayavky", "payment_triggers", _p, "days"): (int, -365, 365) for _p in PAYMENT_PART_IDS},
    # 0.9.0 (фаза 8): оновлення програми; TEXT — рядок до hi символів (перевірка формату — engine/updates.py)
    ("update", "mode"): ("choice", ("off", "folder", "github"), None),
    ("update", "folder_path"): ("text", None, 1000),
    ("update", "github_repo"): ("text", None, 140),
    ("update", "auto_check"): ("choice", (True, False), None),
}
CHOICE = "choice"
TEXT = "text"


def is_choice(path):
    return EDITABLE.get(path, (None,))[0] == CHOICE


def get_path(d, path):
    for k in path:
        d = d[k]
    return d


def save_user(values, settings_path=None):
    """Записує лише змінені користувачем параметри (EDITABLE) у settings.json, решту файла не чіпає.

    values: {path_tuple: value}. Перевіряє межі; сума часток має бути 100. Атомарний запис (tmp + replace).
    Повертає шлях файла. Помилка значення -> ValueError з українським текстом."""
    for path, v in values.items():
        if path not in EDITABLE:
            raise ValueError(_L("параметр {p1} не можна змінювати з вікна", p1='.'.join(map(str, path))))
        typ, lo, hi = EDITABLE[path]
        if typ == CHOICE:
            if v not in lo or isinstance(v, bool) != isinstance(lo[0], bool):
                raise ValueError(_L("{p1}: «{v}» — недопустиме значення (можна: {p2})", p1='.'.join(map(str, path)), v=v, p2=', '.join(map(str, lo))))
            continue
        if typ == TEXT:
            if not isinstance(v, str) or len(v) > hi or any(ord(ch) < 32 for ch in v):
                raise ValueError(_L("{p1}: некоректний текст (до {hi} символів, без керівних символів)", p1='.'.join(map(str, path)), hi=hi))
            continue
        if isinstance(v, bool) or not (lo <= float(v) <= hi):
            raise ValueError(_L("{p1}: {v} поза межами {lo}…{hi}", p1='.'.join(map(str, path)), v=v, lo=lo, hi=hi))
    trend = {k: values.get(("purchase_forecast", "trend", k)) for k in ("min", "max")}
    if None not in trend.values() and float(trend["min"]) >= float(trend["max"]):
        raise ValueError(_L("межі коефіцієнта тренду: мінімум {p1} має бути меншим за максимум {p2}", p1=trend['min'], p2=trend['max']))
    shares = [values.get(("purchase_forecast", "shares", i)) for i in range(3)]
    if all(x is not None for x in shares) and abs(sum(map(float, shares)) - 100) > 0.01:
        raise ValueError(_L("сума часток авансу {p1} ≠ 100", p1=' / '.join(f'{float(x):g}' for x in shares)))
    _check_update_values(values)
    path = settings_path or os.path.join(app_root(), USER_SETTINGS_FILE)
    data = {}
    if os.path.isfile(path):
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    for p, v in values.items():
        typ = EDITABLE[p][0]
        d = data
        for k in p[:-1]:
            if isinstance(k, int):
                continue
            nxt = p[p.index(k) + 1]
            if isinstance(nxt, int):
                d = d.setdefault(k, list(get_path(DEFAULTS, p[:-1])))
            else:
                d = d.setdefault(k, {})
        d[p[-1]] = v.strip() if typ == TEXT else (v if typ == CHOICE else (int(v) if typ is int else float(v)))
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    os.replace(tmp, path)
    return path


def _check_update_values(values):
    """0.9.0: режим folder потребує папки, github — репозиторію «власник/назва» (формат перевіряє engine/updates.py)."""
    mode = values.get(("update", "mode"))
    if mode is None:
        return
    from foilcast.engine import updates as _U8
    probe = {"update": {"mode": mode, "folder_path": str(values.get(("update", "folder_path")) or "").strip(),
                        "github_repo": str(values.get(("update", "github_repo")) or "").strip()}}
    try:
        _U8.source_from_settings(probe)
    except _U8.UpdateError as exc:
        raise ValueError(str(exc)) from exc


def save_problems_visibility(vis, settings_path=None):
    """1.20.0: записує problems_visibility у settings.json (лише відхилення від типових true/true), решту файла
    не чіпає. vis: {код: {"app": bool, "file": bool}}."""
    clean = {}
    for k, v in (vis or {}).items():
        a, f = bool((v or {}).get("app", True)), bool((v or {}).get("file", True))
        if not (a and f):
            clean[str(k)] = {"app": a, "file": f}
    path = settings_path or os.path.join(app_root(), USER_SETTINGS_FILE)
    data = {}
    if os.path.isfile(path):
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    data["problems_visibility"] = clean
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    os.replace(tmp, path)
    return path


def defaults_for_editable(profile_id=None):
    """Типові значення редагованих параметрів; з профілем — з урахуванням його бізнес-значень (схема оплат, посередник, строки)."""
    base = defaults_for(profile_id) if profile_id else DEFAULTS
    return {p: get_path(base, p) for p in EDITABLE}
