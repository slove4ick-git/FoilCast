"""Шаблон виключень груп (templates/exceptions.xlsx) — які папки «Группа ТМЦ» не виводити в результат.

Лист «Виключені групи»: Група | Спосіб збігу | Активно | Коментар.
Спосіб збігу: «назва папки» — будь-який рівень шляху групи дорівнює назві (з усіма вкладеними папками);
«повний шлях» — група дорівнює шляху або починається з нього (+ розділювач).
"""
import os

from foilcast import i18n as _i18n
from . import readers, terms

DEFAULT_ROWS = [      # 0.1.0: ПРИКЛАДИ — замініть назвами своїх папок (рядок діє, лише якщо в даних є така папка)
    ("Напівфабрикат A", "назва папки", "так", "приклад: напівфабрикат — не закуповується"),
    ("Позиції для розрахунків", "назва папки", "так", "приклад: позиції для прорахунків, не склад"),
    ("Напівфабрикат B", "назва папки", "так", "приклад: напівфабрикат — не закуповується"),
    ("Напівфабрикат C", "назва папки", "так", "приклад: напівфабрикат — не закуповується"),
    ("Матеріал замовника", "назва папки", "так", "приклад: давальницька сировина замовника"),
    ("Напівфабрикат D", "назва папки", "так", "приклад: напівфабрикат — не закуповується"),
]


LEAD_SHEET = terms.label_in("sheet.exc_lead", "uk")          # шаблон виключень — фіксована українська
LEAD_HEAD = ["Корінь папки (повний шлях «Группа ТМЦ») або Внутренний код ТМЦ", "Походження", "Маршрут доставки", "Виготовлення, днів",
             "Доставка, днів", "Активно", "Коментар"]
_ROOT = "Материалы - Папір - Фольга - "
# 1.20.0: типові строки за коренем папки. Китайська — 50 + 60 = 110 дн. (= lead_times програми, приклад
# користувачем). Європейська і китайська через торгового посередника — строки НЕ відомі: порожньо = типові lead_times.
LEAD_ROWS = [
    (_ROOT + "Фольга закупівельна - китайська", "Китай", "Море + Європа", 50, 60, "так",
     "закупівельна фольга з Китаю (типові 50 + 60 = 110 дн.)"),
    (_ROOT + "Фольга закупівельна - європейська", "Європа", "Європа", None, None, "так",
     "строки не задано — уточніть; поки порожньо, діють типові 50 / 60"),
    (_ROOT + "Фольга закупівельна - китайська /трейдер/", "Китай (трейдер)", "Європа", None, None, "так",
     "приклад: везе торговий посередник; строки не задано — уточніть"),
    (_ROOT + "Фольга напівфабрикат - китайська", "Китай", "Море + Європа", 50, 60, "так",
     "папка виключена на листі «Виключені групи» — рядок діє, лише якщо виключення вимкнено"),
    (_ROOT + "Фольга напівфабрикат - європейська", "Європа", "Європа", None, None, "так",
     "папка виключена на листі «Виключені групи»; строки не задано"),
    (_ROOT + "Фольга напівфабрикат - китайська /трейдер/", "Китай (трейдер)", "Європа", None, None, "так",
     "папка виключена на листі «Виключені групи»; строки не задано"),
]


def _days(v):
    from .readers import parse_number
    n, ok = parse_number(v)
    if not ok or n is None or n <= 0:
        return None
    return int(round(n))


def _load_sheet(path, sheet_name, sid):
    """Лист шаблону: назва з налаштувань, а якщо такого немає — назва в будь-якій мові каталогу (ідентифікатор `sid`)."""
    try:
        return readers.load_sheet(path, sheet_name)
    except ValueError:
        for alt in terms.sheet_aliases(sid):
            if alt != sheet_name:
                try:
                    return readers.load_sheet(path, alt)
                except ValueError:
                    continue
        raise


def load_leads(path, sheet_name=LEAD_SHEET):
    """1.20.0 -> (rules [{root, origin, route, production_days, transit_days, comment}], warning|None).
    Немає файла / листа — ([], None): строки за папками просто не застосовуються."""
    if not path or not os.path.isfile(path):
        return [], None
    try:
        sh = _load_sheet(path, sheet_name, "exc_lead")
    except ValueError:
        return [], None   # старий шаблон без листа «Строки за папками»
    except Exception as exc:
        return [], f"лист «{sheet_name}» шаблону не прочитано ({type(exc).__name__}: {exc})"
    rules = []
    for i_, row in enumerate(sh.rows[1:], start=2):
        row = list(row) + [None] * 7
        root = readers.norm_text(row[0])
        if not root:
            continue
        if terms.is_false_flag(row[5]):
            continue
        rules.append({"row": i_, "sheet": sheet_name,
                      "root": root, "origin": readers.norm_text(row[1]), "route": readers.norm_text(row[2]),
                      "production_days": _days(row[3]), "transit_days": _days(row[4]),
                      "comment": readers.norm_text(row[6])})
    return rules, None


def _is_code(root):
    """1.21.0: рядок «Строки за папками» з кодом ТМЦ (лише цифри/літери без « - ») — окрема позиція."""
    t = readers.norm_text(root)
    return bool(t) and " - " not in t and len(t) <= 20 and any(ch.isdigit() for ch in t)


def match_lead(group, rules, sep, code=None):
    """1.21.0: окрема позиція (рядок з кодом ТМЦ) — найвищий пріоритет; далі найдовший корінь папки (за повними
    рівнями шляху), з якого починається група, або None.
    «… - китайська» НЕ збігається з «… - китайська /трейдер/» — порівнюються цілі рівні."""
    if not rules:
        return None
    if code is not None:
        cn = readers.norm_code(code)
        for r in rules:
            if _is_code(r["root"]) and readers.norm_code(r["root"]) == cn:
                return dict(r, kind="code")
    if not group:
        return None
    sepc = (sep or " - ").strip().casefold()
    segs = [x.strip() for x in readers.norm_header(group).split(sepc)]
    best, blen = None, -1
    for r in rules:
        if _is_code(r["root"]):
            continue
        rs = [x.strip() for x in readers.norm_header(r["root"]).split(sepc)]
        if len(rs) <= len(segs) and segs[:len(rs)] == rs and len(rs) > blen:
            best, blen = r, len(rs)
    return best


MARKUP_SHEET = terms.label_in("sheet.exc_markup", "uk")
MARKUP_HEAD = ["Повний шлях папки «Группа ТМЦ» або Внутренний код ТМЦ", "Націнка @@INT@@, %", "Активно",
               "Коментар"]


def load_markups(path, sheet_name=MARKUP_SHEET):
    """1.22.0 -> (rules [{root, pct, comment}], warning|None). Немає листа — ([], None): діє типовий %."""
    if not path or not os.path.isfile(path):
        return [], None
    try:
        sh = _load_sheet(path, sheet_name, "exc_markup")
    except ValueError:
        return [], None
    except Exception as exc:
        return [], f"лист «{sheet_name}» шаблону не прочитано ({type(exc).__name__}: {exc})"
    rules, bad = [], []
    for i, row in enumerate(sh.rows[1:], start=2):
        row = list(row) + [None] * 4
        root = readers.norm_text(row[0])
        if not root:
            continue
        if terms.is_false_flag(row[2]):
            continue
        n, ok = readers.parse_number(row[1])
        if not ok or n is None or n < 0 or n > 100:
            bad.append(i)
            continue
        rules.append({"row": i, "sheet": sheet_name,
                      "root": root, "pct": float(n), "comment": readers.norm_text(row[3]),
                      "production_days": None, "transit_days": None})
    warn = (f"лист «{sheet_name}»: у рядках {', '.join(map(str, bad))} відсоток порожній або поза 0–100 — "
            f"рядки пропущено") if bad else None
    return rules, warn


def markup_pct(group, code, rules, sep, default):
    """1.22.0: % націнки — окремий код → найдовший повний шлях папки → типовий. -> (pct, джерело)."""
    r = match_lead(group, rules, sep, code) if rules else None
    if r is None:
        return float(default), terms.MarkupSrc(terms.label("markup.default"), "default")
    kind = "code" if r.get("kind") == "code" else "folder"
    return r["pct"], terms.MarkupSrc(terms.label("markup.kind_" + ("code" if kind == "code" else "folder")) + r["root"],
                                     kind)


def load(path, sheet_name):
    """-> (rules [{group, mode, comment}], warning|None). Порожні/неактивні рядки пропускаються."""
    if not path:
        return [], None
    if not os.path.isfile(path):
        return [], f"шаблон виключень не знайдено ({path}) — виключення не застосовано"
    try:
        sh = _load_sheet(path, sheet_name, "exc_groups")
    except Exception as exc:
        return [], f"шаблон виключень не прочитано ({type(exc).__name__}: {exc}) — виключення не застосовано"
    rules = []
    for row in sh.rows[1:]:
        g = readers.norm_text(row[0] if row else None)
        if not g:
            continue
        mode = terms.match_mode(row[1] if len(row) > 1 else "")
        if terms.is_false_flag(row[2] if len(row) > 2 else "так"):
            continue
        rules.append({"group": g, "mode": mode, "comment": readers.norm_text(row[3] if len(row) > 3 else "")})
    return rules, None


def match(group, rules, sep):
    """Перше правило, під яке підпадає група, або None."""
    if not group or not rules:
        return None
    g = readers.norm_header(group)
    segs = [x.strip() for x in g.split(sep.casefold())] if sep else [g]
    for r in rules:
        v = readers.norm_header(r["group"])
        if r["mode"] == "name" and v in segs:
            return r
        if r["mode"] == "path" and (g == v or g.startswith(v + sep.casefold())):
            return r
    return None


def write_template(path):
    """Створює шаблон із типовими виключеннями (для пакета програми)."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = terms.sheet("exc_groups")
    ws.append(["Група", "Спосіб збігу", "Активно", "Коментар"])
    for r in DEFAULT_ROWS:
        ws.append(list(r))
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="D9E1F2")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["A1"].comment = Comment("Назва папки (рівня) з колонки «Группа ТМЦ», напр. «Позиції для розрахунків». Позиції цієї "
                               "папки і всіх вкладених не потрапляють у результат.", "FoilCast")
    ws["B1"].comment = Comment("«назва папки» — збіг з будь-яким рівнем шляху групи;\n«повний шлях» — група "
                               "дорівнює шляху або починається з нього (напр. «Материалы - Папір - Фольга - "
                               "Позиції для розрахунків»).", "FoilCast")
    ws["C1"].comment = Comment("«так» — виключати; «ні» — тимчасово вимкнути правило, не видаляючи рядок.",
                               "FoilCast")
    dv1 = DataValidation(type="list", formula1='"назва папки,повний шлях"', allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"так,ні"', allow_blank=True)
    dv1.add("B2:B200")
    dv2.add("C2:C200")
    ws.add_data_validation(dv1)
    ws.add_data_validation(dv2)
    for col, w in zip("ABCD", (42, 16, 10, 50)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    _write_lead_sheet(wb)
    _write_markup_sheet(wb)
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    _i18n.apply_names_workbook(wb)
    wb.save(path)


def _write_lead_sheet(wb):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    ws = wb.create_sheet(LEAD_SHEET)
    ws.append(LEAD_HEAD)
    for r in LEAD_ROWS:
        ws.append(list(r))
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="E2EFDA")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws["A1"].comment = Comment("Повний шлях папки з «Группа ТМЦ» до потрібного рівня (діє на цю папку і всі вкладені; "
                               "якщо підходять кілька рядків — найдовший шлях; «… - китайська» і «… - китайська "
                               "/трейдер/» — різні папки) АБО Внутренний код ТМЦ окремої позиції. Пріоритет строків: "
                               "код → папка → постачальник (файл заявок) → типові 50 + 60.", "FoilCast")
    ws["C1"].comment = Comment("«Море + Європа» — контейнер морем до Польщі, далі фура; «Європа» — лише фура. "
                               "Діє, якщо на листі «Постачальники» файла заявок маршрут постачальника порожній.",
                               "FoilCast")
    ws["D1"].comment = Comment("Днів від оплати 1-ї частини до виготовлення. Порожньо — строк постачальника з файла "
                               "заявок, інакше типові (settings.json → lead_times, 50). Цей лист має пріоритет над "
                               "постачальником.", "FoilCast")
    ws["E1"].comment = Comment("Днів від оплати 2-ї частини до приходу. Порожньо — типові.", "FoilCast")
    dv_r = DataValidation(type="list", formula1='"Море + Європа,Європа"', allow_blank=True)
    dv_r.add("C2:C200")
    dv_d = DataValidation(type="whole", operator="between", formula1="1", formula2="365", allow_blank=True,
                          showErrorMessage=True, errorTitle="Дні", error="Ціле число 1–365 (порожньо — типові)")
    dv_d.add("D2:E200")
    dv_a = DataValidation(type="list", formula1='"так,ні"', allow_blank=True)
    dv_a.add("F2:F200")
    for d in (dv_r, dv_d, dv_a):
        ws.add_data_validation(d)
    for col, w in zip("ABCDEFG", (70, 20, 16, 13, 12, 9, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"


def _write_markup_sheet(wb):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    ws = wb.create_sheet(MARKUP_SHEET)
    ws.append(MARKUP_HEAD)
    ws.append(["Материалы - Папір - Фольга - Фольга закупівельна - китайська", None, "ні",
               "приклад: впишіть %, якщо для цієї папки націнка інша, ніж типова; «Активно» = так"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", start_color="FCE4D6")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws["A1"].comment = Comment("Повний шлях папки з «Группа ТМЦ» (діє на цю папку і вкладені; найдовший шлях — у "
                               "пріоритеті) АБО Внутренний код ТМЦ окремої позиції (найвищий пріоритет). Решта позицій — "
                               "типовий % з «Налаштування» (5 %).", "FoilCast")
    ws["B1"].comment = Comment("Націнка посередника @@INT@@, % від суми платежу виробнику. 0 — без націнки.",
                               "FoilCast")
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True,
                        showErrorMessage=True, errorTitle="Націнка", error="Число 0–100")
    dv.add("B2:B500")
    da = DataValidation(type="list", formula1='"так,ні"', allow_blank=True)
    da.add("C2:C500")
    ws.add_data_validation(dv)
    ws.add_data_validation(da)
    for col, w in zip("ABCD", (80, 14, 9, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"


def ensure_markup_sheet(path):
    """1.22.0: додати лист «Націнка посередника» до наявного шаблону виключень (інші листи не змінюються).
    -> True, якщо лист додано."""
    import openpyxl
    if not path or not os.path.isfile(path):
        return False
    wb = openpyxl.load_workbook(path)
    if MARKUP_SHEET in wb.sheetnames:
        return False
    _write_markup_sheet(wb)
    _i18n.apply_names_workbook(wb)
    wb.save(path)
    return True


def unmatched_rules(rules, groups_by_code, sep):
    """1.24.0: правила «Строки за папками» / «Націнка посередника», які не підходять жодній позиції.
    groups_by_code: {код: «Группа ТМЦ» | None} — усі коди звіту. Правило з кодом — немає такого коду; правило зі
    шляхом — жодна група не починається з цього шляху (порівнюються цілі рівні). -> [(rule, підказка)]."""
    sepc = (sep or " - ").strip().casefold()
    codes = {readers.norm_code(c) for c in groups_by_code}
    groups = {readers.norm_header(g) for g in groups_by_code.values() if g}
    seg_groups = [[x.strip() for x in g.split(sepc)] for g in groups]
    out = []
    for r in rules:
        if _is_code(r["root"]):
            if readers.norm_code(r["root"]) not in codes:
                out.append((r, "такого коду ТМЦ немає в жодному вхідному файлі"))
            continue
        rs = [x.strip() for x in readers.norm_header(r["root"]).split(sepc)]
        if any(len(rs) <= len(g) and g[:len(rs)] == rs for g in seg_groups):
            continue
        best = max(seg_groups, key=lambda g: sum(1 for a, b in zip(g, rs) if a == b) if g[:1] == rs[:1] else -1,
                   default=None)
        hint = "жодна «Группа ТМЦ» не починається з цього шляху"
        if best and best[:1] == rs[:1]:
            k = 0
            while k < min(len(best), len(rs)) and best[k] == rs[k]:
                k += 1
            if k < len(rs):
                hint += f"; збіг до рівня {k}, далі у файлі ТМЦ «{best[k] if k < len(best) else '—'}», у правилі " \
                        f"«{rs[k]}» (перевірте написання, пробіли, «-»)"
        out.append((r, hint))
    return out
