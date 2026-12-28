"""Бізнес-логіка зведення (SSOT). Не імпортує GUI."""
import datetime as dt
import logging
import os
import re
import time

from . import readers, zayavky, exceptions, exports, forecast, terms, importing
from .settings import load_effective, app_root
from foilcast import i18n as _i18n
from foilcast.i18n import _L
from foilcast.i18n import lazy

SOURCE_ORDER = ("zalyshky", "spysano", "dovidnyk", "zayavky")


class ProcessingError(Exception):
    """Очікувана помилка з коротким українським повідомленням."""


class Cancelled(Exception):
    pass


class Problem:
    __slots__ = ("kind", "source", "row", "code", "text", "field", "sid")

    def __init__(self, kind, source, row, code, text, field=None, sid=None):
        """sid — ідентифікатор джерела (zalyshky | spysano | dovidnyk | zayavky | system_date), якщо відомий;
        `source` — підпис для показу (рішення ухвалюються за sid / terms.source_id, а не за текстом)."""
        self.kind, self.source, self.row, self.code, self.text = kind, source, row, code, text
        self.field = field
        self.sid = sid


PROBLEM_TITLES = lazy({
    "ImportFormat": "Імпорт: формат файла визначено автоматично",
    "ImportEncoding": "Імпорт: кодування визначено евристично",
    "ImportFormatMismatch": "Імпорт: розширення файла не відповідає вмісту",
    "ImportBadValues": "Імпорт: значення не розпізнано",
    "ImportAmbiguous": "Імпорт: двозначний формат числа / дати",
    "ImportCode": "Імпорт: код приведено до тексту",
    "ImportCodeScientific": "Імпорт: код у науковому записі (точність втрачено)",
    "UnitConverted": "Імпорт: одиницю перераховано в @@UNIT@@",
    "UnitUnknown": "Імпорт: невідома одиниця виміру",
    "ImportCodeVariants": "Імпорт: коди відрізняються лише нулями / регістром",
    "ImportGroupSpelling": "Імпорт: групи відрізняються лише написанням",
    "ImportSimilarNames": "Імпорт: однакові назви в різних кодів",
    "ImportDuplicateRows": "Імпорт: можливі дублі рядків",
    "ImportAmountMismatch": "Імпорт: кількість × ціна ≠ вартість",
    "ImportSuspicious": "Імпорт: сумнівні значення",
    "ImportExampleData": "Імпорт: у даних лишилися приклади з шаблону",
    "HeaderMoved": "Заголовок не в заданому рядку",
    "FooterCount": "Розбіжність із «Всего строк»",
    "EmptyCode": "Рядок без коду ТМЦ",
    "DuplicateCode": "Дубль коду",
    "NotNumber": "Нечислове значення",
    "BadDate": "Невірна дата операції",
    "NotInDovidnyk": "Код відсутній у Довіднику",
    "NameMismatch": "Різні назви для одного коду",
    "GroupMismatch": "Різні групи для одного коду",
    "NoGroup": "Група не визначена",
    "MixedUnits": "Різні од. виміру в підсумку групи",
    "DepthLimited": "Глибина групи > ліміту Excel",
    "MultiRowSummed": "Кілька рядків залишку (склади) — підсумовано",
    "UnitConflict": "Різні од. виміру в рядках одного коду",
    "OutsideRoot": "Група поза кореневою групою",
    "ZBadDate": "Заявки: нерозпізнана дата",
    "ZDateStub": "Заявки: дата-заглушка з формули (вважається порожньою)",
    "NoFormulaCache": "Формула без збереженого результату",
    "ZNoQty": "Заявки: партія без кількості",
    "ZMultiBatch": "Заявки: кілька партій одного коду — підсумок у рядку позиції",
    "ZArrived": "Заявки: партія з позначкою «Прихід» — не включена",
    "ZUnpaidUnknown": "Заявки: «Неоплачено» не обчислено",
    "ZCalcMismatch": "Заявки: сума у файлі ≠ розрахунку за правилами часток авансу",
    "ZDateOrder": "Заявки: порушено послідовність дат",
    "ZNoAdvance": "Заявки: заявка без оплати 1-ї частини довше норми",
    "ZMaybeArrived": "Заявки: можливо, партія вже прийшла (не відмічено «Прихід»)",
    "ZShareSum": "Заявки: сума часток авансу ≠ 100 %",
    "ZUnknownSupplier": "Заявки: постачальника немає на листі «Постачальники»",
    "ZCurrencyMismatch": "Заявки: валюта файла не збігається з валютою звіту",
    "ZInvalidQty": "Заявки: кількість не більша за нуль",
    "ZNegativeTotal": "Заявки: від'ємна загальна вартість",
    "ZZeroTotal": "Заявки: нульова загальна вартість",
    "ZPossibleDuplicateBatch": "Заявки: можливий дубль партії",
    "ZPriceJump": "Заявки: різка зміна ціни",
    "ZOverpaid": "Заявки: переплата (до повернення / зарахування)",
    "ZLeadMismatch": "Заявки: строки на листі «Параметри» ≠ settings.json",
    "ZBadCurrency": "Заявки: непідтримувана валюта партії",
    "ZUnitNotKg": "Заявки: од. виміру партії не @@UNIT@@",
    "ZNoPolandPlan": "Заявки: партія пливе без планової дати доставки в Польщу",
    "ZPolandPlanIgnored": "Заявки: дати Польщі для маршруту без моря не враховано",
    "ZPolandArrivalNotConfirmed": "Заявки: планова дата в Польщу минула, фактичної немає",
    "ZEuDateOrder": "Заявки: дати Польщі / відправлення Європою не по порядку",
    "ZLeadByFolder": "Заявки: дати за строками шаблону виключень (папка / окремий код)",
    "ZPlanDateManual": "Заявки: планову дату задано вручну",
    "ZMoneyManual": "Заявки: суму частини задано вручну",
    "ZNoTotalPayments": "Заявки: суми частин без суми замовлення — не в плані оплат",
    "ZMoneyManualUnpaid": "Заявки: суму частини введено вручну, дати оплати немає",
    "ZFactAfterPaid2": "Заявки: факт після оплати 2-ї частини — різниця в залишку",
    "ZContNoSum": "Заявки: контейнер без «Сума контейнера»",
    "ZContDupSum": "Заявки: «Сума контейнера» в кількох рядках одного №",
    "ZContMixed": "Заявки: різні постачальники / валюти в одному контейнері",
    "ZContNoTotal": "Заявки: рядок контейнера без суми замовлення",
    "ZFileFormatOld": "Заявки: файл старого формату — оновіть файл заявок",
    "UnitNotKg": "«Всього» не обчислено: од. виміру не @@UNIT@@",
    "Excluded": "Позиції виключених груп (шаблон виключень)",
    "ExcludedMajority": "Шаблон виключень прибрав більшість позицій",
    "RuleNotApplied": "Шаблон виключень: правило не підходить жодній позиції",
    "ZNoGroupDefaults": "Заявки: код без «Группа ТМЦ» — типова націнка й строки",
    "CurrencyDovMismatch": "Валюта заявки ≠ валюта ціни в Довіднику",
    "ExceptionsFile": "Шаблон виключень не прочитано",
    "StaleFiles": "Дати вхідних файлів розходяться (застарілі дані)",
    "DaysMismatch": "Дні з останнього приходу/руху відрізняються",
    "DeadStock": "Залишок без списання",
    "ConsumptionSpike": "Різкий ріст списання",
    "ZMissingQtyOrTotal": "Заявки: кількість або сума відсутні",
    "ForecastFallback": "Прогноз: код на запасному методі",
    "ForecastShortHistory": "Прогноз: історії замало для обраного методу",
    "ForecastOutlierCapped": "Прогноз: разовий тираж минулого року обмежено",
    "SpecPartialPrice": "Специфікація: частина кодів без ціни",
    "NegativeWriteoff": "Від'ємне списання за місяць (сторно / повернення)",
    "PartialWriteoffMonth": "«Списано» вивантажено не до кінця місяця",
}, "report")


def _exceptions_path(settings):
    p = settings.get("exceptions_file") or ""
    if p and not os.path.isabs(p):
        p = os.path.join(app_root(), p)
    return p


def _natural_key(s):
    s = readers.norm_header(s)
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)]


class _Ctx:
    def __init__(self, progress, cancel):
        self.progress = progress
        self.cancel = cancel

    def step(self, pct, msg):
        if self.cancel is not None and self.cancel.is_set():
            raise Cancelled()
        if self.progress:
            self.progress(int(pct), msg)

    def check(self):
        if self.cancel is not None and self.cancel.is_set():
            raise Cancelled()


def _read_source(src_id, path, cfg, settings, problems, ctx):
    label = cfg["label"]
    if not path:
        raise ProcessingError(_L("Не вибрано файл «{label}»", label=label))
    if not os.path.isfile(path):
        raise ProcessingError(_L("Файл «{label}» не знайдено: {path}", label=label, path=path))
    try:
        sheet = readers.load_sheet(path, cfg.get("sheet", ""), importing.file_options(settings))
    except ValueError as exc:
        raise ProcessingError(f"«{label}»: {exc}") from exc
    except Exception as exc:
        raise ProcessingError(_L("«{label}»: файл не вдалося відкрити ({p1})", label=label, p1=type(exc).__name__)) from exc
    ctx.check()
    fields = cfg["fields"]
    rows_count = int(cfg.get("header_rows_count", 1))
    top, warn = readers.locate_header(sheet, int(cfg.get("header_row", 1)), rows_count,
                                      fields["code"], int(settings.get("header_scan_rows", 30)))
    if top is None:
        raise ProcessingError(
            _L("«{label}»: не знайдено заголовок «{p1}» у рядку {p2} та в перших {p3} рядках (лист "
            "«{sheet_title}»)", label=label, p1=fields['code'] if isinstance(fields['code'], str) else ' / '.join(fields['code']), p2=cfg.get('header_row'), p3=settings.get('header_scan_rows'), sheet_title=sheet.title))
    if warn:
        problems.append(Problem("HeaderMoved", label, top + 1, "", warn))
    cols = readers.build_header_map(sheet, top, rows_count)
    colmap, labels, missing = {}, {}, []
    for fid, spec in fields.items():
        col = readers.find_column(cols, spec)
        if col is None:
            if fid not in cfg.get("optional_fields", []):
                alts = spec if isinstance(spec, (list, tuple)) else [spec]
                missing.append(" / ".join(x.replace("*", "…") for x in alts))
            continue
        colmap[fid] = col["col"]
        labels[fid] = (col["top"], col["sub"])
    if missing:
        found = "; ".join(c["top"] + ("/" + c["sub"] if c["sub"] else "") for c in cols)
        raise ProcessingError(_L("«{label}»: не знайдено колонки: {p1}. Знайдено заголовки: {found}", label=label, p1=', '.join(missing), found=found))
    role = {"zalyshky": "zalyshky", "spysano": "spysano", "dovidnyk": "dovidnyk", "zayavky": "zayavky"}.get(src_id, src_id)
    # 3.0: CSV / JSON / буфер — клітинки текстом: типізація за профілем і схемою (числа, дати, коди); XLSX/XLS/ODS — без змін
    importing.report_format(sheet, problems, Problem, label, src_id)
    importing.prepare_sheet(sheet, colmap, top + rows_count, role, cfg, settings, problems, Problem, label, src_id)
    check_cols = None
    if cfg.get("empty_code_check_fields"):
        check_cols = [colmap[f] for f in cfg["empty_code_check_fields"] if f in colmap]
    records, footer_n, first = [], None, top + rows_count
    n_nocode_data, n_template = 0, 0      # 1.23.0: для діагностики «Всего строк»
    for r in range(first, len(sheet.rows)):
        if (r - first) % 2000 == 0:
            ctx.check()
        row = sheet.rows[r]
        if not any(readers.norm_text(v) for v in row):
            continue
        raw_code = row[colmap["code"]] if colmap["code"] < len(row) else None
        code = readers.norm_code(raw_code)
        if code and isinstance(raw_code, str) and readers.footer_count([raw_code]) is not None:
            footer_n = readers.footer_count([raw_code])   # 1.23.0: «Всего строк: N» у колонці коду — не позиція
            continue
        if not code and check_cols is not None and not any(
                c < len(row) and readers.norm_text(row[c]) for c in check_cols):
            n_template += 1
            continue  # рядок-шаблон без коду й без введених даних (лише результати формул)
        if not code:
            fc = readers.footer_count(row)
            if fc is not None:
                footer_n = fc
            else:
                n_nocode_data += 1
                problems.append(Problem("EmptyCode", label, r + 1, "",
                                        _L("рядок має дані, але не має коду ТМЦ — пропущено")))
            continue
        vals = {fid: (row[c] if c < len(row) else None) for fid, c in colmap.items()}
        vals["code_raw"] = raw_code
        records.append({"row": r + 1, "code": code, "v": vals})
    if footer_n is not None and footer_n != len(records):
        problems.append(Problem("FooterCount", label, None, "",
                                _footer_diag(footer_n, records, n_nocode_data, n_template, top + rows_count)))
    importing.normalize_units(role, records, cfg, settings, problems, Problem, label, src_id, sheet.fmt)
    return {"id": src_id, "label": label, "path": path, "sheet": sheet.title,
            "header_row": top + 1, "header_rows_count": rows_count,
            "labels": labels, "records": records, "footer": footer_n,
            "has": set(colmap), "colmap": colmap, "fmt": sheet.fmt}


def _check_dov_currency(zay, dov, zsrc, problems):
    """1.23.0: валюта партії заявки ≠ «Валюта продажной цены» Довідника (по коду — один запис)."""
    from .zayavky_file import norm_currency
    CURRENCIES = terms.currencies()
    for code, batches in zay.items():
        rec = dov.get(code)
        if not rec:
            continue
        raw = readers.norm_text(rec["v"].get("currency"))
        dc = norm_currency(raw)
        if dc not in CURRENCIES:
            continue      # у Довіднику валюту не вказано / не розпізнано — не порівнюємо
        diff = [b for b in batches if (b.get("currency") or terms.default_currency()) != dc]
        if diff:
            curs = sorted({b.get("currency") or terms.default_currency() for b in diff})
            problems.append(Problem("CurrencyDovMismatch", zsrc.get("label", terms.label("source.zayavky")), diff[0]["row"], code,
                                    _L("валюта заявки {p1} (партій: {p2}), а в Довіднику «Валюта продажной цены» = {raw} — "
            "суми не перераховуються, перевірте валюту", p1=', '.join(curs), p2=len(diff), raw=raw)))


def _footer_diag(footer_n, records, n_nocode, n_template, first_row):
    """1.23.0: пояснення розбіжності «Всего строк» (ERP) і прочитаних рядків з кодом."""
    n = len(records)
    diff = footer_n - n
    codes = [r_["code"] for r_ in records]
    dups = len(codes) - len(set(codes))
    parts = [_L("у файлі «Всего строк: {footer_n}», прочитано рядків з кодом: {n} (різниця {diff:+d})", footer_n=footer_n, n=n, diff=diff),
             _L("дані починаються з рядка {p1}", p1=first_row + 1)]
    if n_nocode:
        parts.append(_L("рядків з даними без коду ТМЦ: {n_nocode} (див. EmptyCode)", n_nocode=n_nocode))
    if n_template:
        parts.append(_L("порожніх рядків-шаблонів без коду: {n_template}", n_template=n_template))
    if dups:
        parts.append(_L("повторів коду: {dups}", dups=dups))
    if diff > 0 and diff == n_nocode:
        why = _L("різницю пояснюють рядки без коду — заповніть код у цих рядках або перевірте їх у @@ERP@@")
    elif diff > 0:
        why = (_L("у файлі менше рядків, ніж рахує @@ERP@@: найімовірніше, у звіті @@ERP@@ ввімкнено фільтр / "
            "згорнуто групу, або «Всего строк» враховує рядок групи чи прихований рядок. "
            "Вивантажте звіт повторно без фільтрів і порівняйте кількість"))
    else:
        why = _L("у файлі більше рядків, ніж рахує @@ERP@@: можливо, рядки дописано вручну після вивантаження")
    return "; ".join(parts) + ". " + why


def _empty_source(src_id, cfg):
    """1.21.0: джерело, якого немає в профілі (лаки: Залишки, Списано) — без рядків."""
    return {"id": src_id, "label": cfg["label"], "path": None, "sheet": "", "header_row": 0, "header_rows_count": 1,
            "labels": {}, "records": [], "footer": None, "has": set(), "colmap": {}, "empty": True}


def _source_metrics(src_id, src):
    records = src["records"]
    result = {"rows": len(records), "codes": len({record["code"] for record in records}), "metrics": []}

    def total(field, title, unit=""):
        value, valid, invalid = 0.0, 0, 0
        for record in records:
            parsed, ok = readers.parse_number(record["v"].get(field))
            if not ok:
                invalid += 1
            elif parsed is not None:
                value += parsed
                valid += 1
        if valid or invalid:
            result["metrics"].append({"title": title, "value": round(value, 3), "unit": unit,
                                      "valid": valid, "invalid": invalid})

    if src_id == "zalyshky":
        units = {readers.norm_text(record["v"].get("unit")) for record in records
                 if readers.norm_text(record["v"].get("unit"))}
        unit = next(iter(units)) if len(units) == 1 else _L("змішані одиниці")
        total("ost_qty", _L("Залишок за файлом"), unit)
        total("ost_sum", _L("Вартість залишку за файлом"))
    elif src_id == "spysano":
        value, valid, invalid = 0.0, 0, 0
        for record in records:
            if readers.parse_date(record["v"].get("date")) is None:
                continue
            parsed, ok = readers.parse_number(record["v"].get("qty"))
            if not ok:
                invalid += 1
            elif parsed is not None:
                value += parsed
                valid += 1
        if valid or invalid:
            result["metrics"].append({"title": _L("Списання за файлом"), "value": round(value, 3), "unit": _L("од."),
                                      "valid": valid, "invalid": invalid})
    elif src_id == "zayavky":
        total("qty", _L("Кількість заявок за файлом"), _L("@@UNIT@@"))
        currency = " ".join(str(part) for part in src.get("labels", {}).get("total", ()) if part)
        if "currency" in src.get("colmap", {}):
            currency = _L("у валютах рядків (без перерахунку)")
        total("total", _L("Сума заявок за файлом"), currency)
    if src_id == "dovidnyk":
        result["duplicates"] = len(records) - result["codes"]
    return result


def _source_metadata(src_id, src, settings):
    from . import freshness
    data_date, date_source = freshness.source_data_date(src_id, src, settings)
    try:
        modified = dt.datetime.fromtimestamp(os.path.getmtime(src["path"]))
    except OSError:
        modified = None
    return {key: value for key, value in src.items() if key != "records"} | {
        "rows": len(src["records"]),
        "data_date": data_date,
        "date_source": date_source,
        "file_mtime": modified,
        "audit": _source_metrics(src_id, src),
    }


def _index_unique(src, problems):
    idx = {}
    for rec in src["records"]:
        if rec["code"] in idx:
            first = idx[rec["code"]]
            problems.append(Problem("DuplicateCode", src["label"], rec["row"], rec["code"],
                                    _L("код повторюється (перший — рядок {p1}); використано перший рядок", p1=first['row'])))
            continue
        idx[rec["code"]] = rec
    return idx


def _aggregate_zalyshky(src, settings, problems):
    """Кілька рядків одного коду (різні склади) -> один запис.
    Кількості та вартості сумуються; Цена = Σ Стоимость / Σ Кол-во (середньозважена);
    дати — найпізніші; порожні значення в суму не входять (усі порожні -> порожньо)."""
    sum_f = settings.get("zalyshky_sum_fields", [])
    max_f = settings.get("zalyshky_max_fields", [])
    price_f, qty_f, cost_f = settings.get("zalyshky_price_rule", ["ost_price", "ost_qty", "ost_sum"])
    groups = {}
    for rec in src["records"]:
        groups.setdefault(rec["code"], []).append(rec)
    idx = {}
    for code, recs in groups.items():
        first = recs[0]
        if len(recs) == 1:
            idx[code] = first
            continue
        v = dict(first["v"])
        for f in sum_f:
            total, has = 0, False
            for r in recs:
                val, ok = readers.parse_number(r["v"].get(f))
                if ok and val is not None:
                    total += val
                    has = True
                elif ok:
                    continue
                else:
                    problems.append(Problem("NotNumber", src["label"], r["row"], code,
                                            _L("{f}: «{p1}» не є числом — у суму не включено", f=f, p1=r['v'].get(f)),
                                            field=f))
            v[f] = round(total, 6) if has else None
        for f in max_f:
            ds = [readers.parse_date(r["v"].get(f)) for r in recs]
            ds = [d for d in ds if d]
            v[f] = max(ds) if ds else None
        q, c = v.get(qty_f), v.get(cost_f)
        if isinstance(q, (int, float)) and isinstance(c, (int, float)) and q:
            v[price_f] = round(c / q, 4)
        else:
            prices = {r["v"].get(price_f) for r in recs if r["v"].get(price_f) not in (None, "")}
            v[price_f] = prices.pop() if len(prices) == 1 else None
        units = {readers.norm_text(r["v"].get("unit")) for r in recs if readers.norm_text(r["v"].get("unit"))}
        if len(units) > 1:
            problems.append(Problem("UnitConflict", src["label"], first["row"], code,
                                    _L("од. виміру в рядках: {p1} — кількості підсумовано як є", p1=', '.join(sorted(units)))))
        rows = ", ".join(str(r["row"]) for r in recs)
        problems.append(Problem("MultiRowSummed", src["label"], first["row"], code,
                                _L("{p1} рядків (рядки {rows}) підсумовано; Цена = Стоимость / Кол-во", p1=len(recs), rows=rows)))
        idx[code] = {"row": first["row"], "code": code, "v": v, "n": len(recs)}
    return idx


def _check_days_consistency(stock, catalog, catalog_src, current_date, problems):
    fields = (
        ("days_in", "date_in", _L("днів з останнього приходу")),
        ("days_move", "date_move", _L("днів з останнього руху")),
    )
    mismatches = []
    for code, record in catalog.items():
        stock_record = stock.get(code)
        if stock_record is None:
            continue
        for days_field, date_field, label in fields:
            days, valid = readers.parse_number(record["v"].get(days_field))
            event_date = readers.parse_date(stock_record["v"].get(date_field))
            if not valid or days is None or event_date is None:
                continue
            whole_days = float(days).is_integer()
            expected_days = (current_date - event_date).days
            if not whole_days or int(days) != expected_days:
                mismatches.append((record["row"], code, days_field, label, event_date, days, expected_days))
    if not mismatches:
        return
    examples = "; ".join(
        _L("{code}: {label} {event_date:%d.%m.%Y} + {actual} дн.; для поточної дати потрібно "
            "{expected} дн.", code=code, label=label, event_date=event_date, actual=actual, expected=expected)
        for _, code, _, label, event_date, actual, expected in mismatches[:5]
    )
    row, code, field, _, _, _, _ = mismatches[0]
    problems.append(Problem(
        "DaysMismatch", catalog_src["label"], row, code,
        _L("Для {p1} значень дата + дні не дорівнюють даті звіту {current_date:%d.%m.%Y}. "
            "Можливо, файли сформовані в різні дні або застаріли. Приклади: {examples}. Це лише "
            "підказка.", p1=len(mismatches), current_date=current_date, examples=examples),
        field=field,
    ))


def _check_maybe_arrived(zay, zal, label, settings, problems, Problem):
    """Попереджає про партію «У дорозі», яка могла вже бути врахована у залишках."""
    for code, batches in zay.items():
        din = readers.parse_date(zal[code]["v"].get("date_in")) if code in zal else None
        if not din:
            continue
        for batch in batches:
            delivery = batch.get("delivery_real")
            if terms.is_transit(batch["state"]) and delivery and din >= delivery:
                problems.append(Problem("ZMaybeArrived", label, batch["row"], code,
                                        _L("партія «{p1}», орієнтовна поставка {delivery:%d.%m.%Y}, а в Залишках «Дата "
            "последнего прихода» {din:%d.%m.%Y} — якщо партія прийшла, відмітьте «Прихід» у "
            "файлі заявок (інакше кількість рахується двічі)", p1=terms.state_label(batch['state'], settings), delivery=delivery, din=din),
                                        field="arrived"))


def _kpi(items, fc, today, days_ahead=7):
    """4 головні цифри для вікна програми (A6). Лише реальні заявки (без прогнозних закупівель)."""
    from .payplan import collect, overpaid
    pays = collect(items)
    horizon = today + dt.timedelta(days=days_ahead)
    overdue = [p for p in pays if p["plan"] and p["plan"] < today]
    soon = [p for p in pays if p["plan"] and today <= p["plan"] <= horizon]
    rows = (fc or {}).get("rows", [])
    order_now = [r for r in rows if r["order_date"] <= horizon]
    deficit_codes = {str(r["code"]) for r in rows}
    # 1.18.0 Ф3: дефіцит, який нова заявка вже не покриє (його закриє вже замовлена партія, рекомендації немає),
    # теж «під загрозою» — за траєкторією (запас без нових заявок нижче страхового)
    for key, t in ((fc or {}).get("traj") or {}).items():
        if t.get("deficit"):
            if t.get("members"):
                deficit_codes.update(str(m["code"]) for m in t["members"])
            else:
                deficit_codes.add(str(t.get("code")))
    from .analytics import _by_cur
    from .payplan import overpaid_by_cur
    return {"overdue_by_cur": _by_cur((p.get("currency") or terms.default_currency(), p["sum"]) for p in overdue),
            "soon_by_cur": _by_cur((p.get("currency") or terms.default_currency(), p["sum"]) for p in soon),
            "overdue_mk_by_cur": _by_cur((p.get("currency") or terms.default_currency(), p.get("markup") or 0) for p in overdue),
            "soon_mk_by_cur": _by_cur((p.get("currency") or terms.default_currency(), p.get("markup") or 0) for p in soon),
            "order_now_by_cur": _by_cur((r.get("currency") or terms.default_currency(), r["amount"] or 0) for r in order_now),
            "overpaid_by_cur": overpaid_by_cur(items),
            "overdue_sum": round(sum(p["sum"] for p in overdue), 2), "overdue_n": len(overdue),
            "soon_sum": round(sum(p["sum"] for p in soon), 2), "soon_n": len(soon), "days_ahead": days_ahead,
            "order_now": len(order_now), "order_late": sum(1 for r in order_now if r["late"]),
            "order_now_sum": round(sum(r["amount"] or 0 for r in order_now), 2),
            "deficit": len(deficit_codes), "overpaid": overpaid(items)[0]}


def _risk_checks(items, sp_by_code, month_keys, today, settings, problems, Problem, last_date=None):
    """Dead stock and unusual writeoff growth; only creates data-level warnings."""
    cfg = settings.get("risk_checks", {})
    dead_months = int(cfg.get("dead_stock_months", 12))
    spike_pct = float(cfg.get("consumption_spike_percent", 150))
    compare_months = int(cfg.get("consumption_compare_months", 3))
    cutoff = dt.datetime(today.year, today.month, 1)
    for it in items:
        code = readers.norm_code(it.get("code"))
        ost = it.get("ost_qty")
        if isinstance(ost, (int, float)) and not isinstance(ost, bool) and ost > 0:
            months = sp_by_code.get(code, {})
            y, m = cutoff.year, cutoff.month
            for _ in range(dead_months):
                m -= 1
                if m == 0:
                    y -= 1
                    m = 12
            recent_cutoff = dt.datetime(y, m, 1)
            recent = sum(v for (y2, m2), v in months.items()
                         if dt.datetime(y2, m2, 1) >= recent_cutoff)
            if recent <= 0:
                problems.append(Problem(
                    "DeadStock", _L("Залишки"), None, code,
                    _L("залишок {ost:g}, але списань за останні {dead_months} міс. немає", ost=ost, dead_months=dead_months),
                    field="ost_qty"))

    if not month_keys:
        return
    # 1.18.0 Ф8: ConsumptionSpike — лише ПОВНІ місяці. Останній повний місяць (перед місяцем звіту) проти середнього
    # compare_months повних місяців перед ним (місяць без списань коду = 0). Поточний неповний місяць — окрема
    # перевірка за темпом (факт / днів минуло × днів у місяці) з тим самим порогом.
    import calendar
    from . import demand as _dm
    names = settings["month_names"]
    lab = lambda ym: _i18n.month_label(names, ym[0], ym[1])
    cur = (today.year, today.month)
    last_full = _dm.add_months(cur, -1)
    in_data = set(month_keys)
    prior_keys = [k for k in (_dm.add_months(last_full, -i) for i in range(1, compare_months + 1)) if k in in_data]
    pace_keys = [k for k in (_dm.add_months(last_full, -i) for i in range(0, compare_months)) if k in in_data]
    min_days = int(cfg.get("consumption_pace_min_days", 7))
    elapsed = None
    if last_date is not None and (last_date.year, last_date.month) == cur:
        elapsed = min(today, last_date).day
    dim = calendar.monthrange(*cur)[1]
    qty = lambda vals, k: max(0, vals.get(k, 0) or 0)
    for code in sorted(sp_by_code):
        vals = sp_by_code[code]
        if last_full in in_data and prior_keys:
            fq = qty(vals, last_full)
            avg = sum(qty(vals, k) for k in prior_keys) / len(prior_keys)
            if fq > 0 and avg > 0 and fq >= avg * (1 + spike_pct / 100):
                problems.append(Problem(
                    "ConsumptionSpike", _L("Списано у виробництво"), None, code,
                    _L("списання за {p1} (повний місяць) {fq:g} проти середнього {avg:g} за попередні {p2} "
            "повн. міс. ({p3:.1f}×)", p1=lab(last_full), fq=fq, avg=avg, p2=len(prior_keys), p3=fq / avg), field="qty"))
        cq = qty(vals, cur)
        if cq > 0 and elapsed is not None and elapsed >= min_days and pace_keys:
            avg = sum(qty(vals, k) for k in pace_keys) / len(pace_keys)
            pace = cq / elapsed * dim
            if avg > 0 and pace >= avg * (1 + spike_pct / 100):
                problems.append(Problem(
                    "ConsumptionSpike", _L("Списано у виробництво"), None, code,
                    _L("темп списання за {p1} (неповний місяць): {cq:g} за {elapsed} дн. → ≈{pace:.0f} за "
            "місяць проти середнього {avg:g} за останні {p2} повн. міс. ({p3:.1f}×)", p1=lab(cur), cq=cq, elapsed=elapsed, pace=pace, avg=avg, p2=len(pace_keys), p3=pace / avg),
                    field="qty"))


def _writeoff_quality(items, last_date, today, settings, problems, Problem, label):
    """1.18.0 Ф1: якість історії списань (лише попередження, дані не змінюються).
    NegativeWriteoff — сума списання коду за місяць < 0 (у прогноз іде як 0, demand.month_qty).
    PartialWriteoffMonth — остання «Дата операции» раніше за кінець останнього повного місяця перед датою звіту
    (з допуском risk_checks.partial_month_tolerance_days); місяць з розрахунку НЕ виключається (рішення 27.11.2026).
    -> dict покриття для «Огляду» і «Умови_обробки»."""
    import calendar
    names = settings["month_names"]
    lab = lambda ym: _i18n.month_label(names, ym[0], ym[1])
    neg = 0
    for it in items:
        for ym, v in sorted((it.get("months") or {}).items()):
            if isinstance(v, (int, float)) and not isinstance(v, bool) and v < 0:
                neg += 1
                problems.append(Problem(
                    "NegativeWriteoff", label, None, it.get("code"),
                    _L("«{p1}»: списання за {p2} = {v:g} (сторно або повернення більше за списання) — у "
            "колонці місяця показано як є, у прогноз узято 0", p1=readers.norm_text(it.get('name')), p2=lab(ym), v=v), field="qty"))
    full = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    full_end = dt.date(full[0], full[1], calendar.monthrange(*full)[1])
    tol = int(settings.get("risk_checks", {}).get("partial_month_tolerance_days", 3))
    cov = {"last": last_date, "full_month": lab(full), "full_end": full_end, "complete": True, "partial": [],
           "negative": neg, "tolerance": tol}
    if last_date is None:
        cov["complete"] = None
        return cov
    if (full_end - last_date).days > tol:
        ym, months = (last_date.year, last_date.month), []
        while ym <= full:
            months.append(lab(ym))
            ym = (ym[0] + 1, 1) if ym[1] == 12 else (ym[0], ym[1] + 1)
        cov.update(complete=False, partial=months)
        what = months[0] if len(months) == 1 else f"{months[0]} – {months[-1]}"
        problems.append(Problem(
            "PartialWriteoffMonth", label, None, "",
            _L("списання за {what} вивантажено до {last_date:%d.%m.%Y} (кінець місяця — "
            "{full_end:%d.%m.%Y}, допуск {tol} дн.) — середнє й прогноз можуть бути заниженими; "
            "місяць з розрахунку не виключено", what=what, last_date=last_date, full_end=full_end, tol=tol),
            field="date"))
    return cov


def _month_label(settings, y, m):
    return _i18n.month_label(settings['month_names'], y, m)


def run_processing(paths, out_dir=None, overrides=None, settings_path=None, progress=None, cancel=None):
    from .writer import write_result
    from . import VERSION

    t0 = time.time()
    ctx = _Ctx(progress, cancel)
    settings, s_warn, s_path = load_effective(settings_path, overrides, apply_language=True)
    problems = []
    ctx.step(2, _L("Перевірка налаштувань"))

    out_dir = out_dir or os.path.join(app_root(), "output")
    os.makedirs(out_dir, exist_ok=True)
    stock_only = (settings.get("inputs") or {}).get("orders") == "off"
    if stock_only:                                   # 4.0: режим «лише залишки і списання» — файл заявок ігнорується
        paths = {k: v for k, v in paths.items() if k != "zayavky"}
    in_paths = {os.path.normcase(os.path.abspath(p)) for p in paths.values() if p}

    src = {}
    for i, sid in enumerate(SOURCE_ORDER):
        cfg = settings["sources"][sid]
        if not cfg.get("required", True) and not paths.get(sid):
            # необов'язковий файл не вибрано — обробка як у 1.3.0; 1.21.0: Залишки / Списано (профіль «Лаки») —
            # порожнє джерело (позиції без складу й списань)
            src[sid] = _empty_source(sid, cfg) if sid in ("zalyshky", "spysano", "dovidnyk") else None
            continue
        ctx.step(5 + i * 11, _L("Читання: {p1}", p1=cfg['label']))
        src[sid] = _read_source(sid, paths.get(sid), cfg, settings, problems, ctx)

    # 4-й файл «Заявки та оплати» (необов'язковий): партії за кодом
    zay, price_log, suppliers = {}, [], {}
    from . import freshness
    try:
        today, today_src = freshness.resolve_today(settings, src.get("zalyshky"), problems, Problem)
    except ValueError as exc:
        raise ProcessingError(str(exc)) from exc
    dates_info = freshness.check(settings, src, today, problems, Problem)
    importing.validate_sources(src, settings, today, problems, Problem)     # 3.0: перевірки імпорту (Dataset)
    # 1.20.0: строки й маршрут за коренем папки «Группа ТМЦ» (шаблон виключень, лист «Строки за папками»)
    lead_rules, lead_warn = exceptions.load_leads(_exceptions_path(settings))
    if lead_warn:
        s_warn = list(s_warn) + [lead_warn]
    code_group = {}
    for sid in settings["group_sources"]:
        for rec in (src.get(sid) or {}).get("records", []):
            g = readers.norm_text(rec["v"].get("group"))
            if g and rec.get("code") not in code_group:
                code_group[rec.get("code")] = g
    sep0 = settings["group_separator"]

    def folder_of(code):
        return exceptions.match_lead(code_group.get(code), lead_rules, sep0, code) if lead_rules else None

    # 1.22.0: націнка посередника — окремий код → повний шлях папки (шаблон виключень) → типовий %
    mk_on = bool((settings.get("markup") or {}).get("enabled"))      # 6.0: посередник вимкнено типово
    if mk_on:
        mk_rules, mk_warn = exceptions.load_markups(_exceptions_path(settings))
        if mk_warn:
            s_warn = list(s_warn) + [mk_warn]
    else:
        mk_rules = []
    mk_default = float((settings.get("markup") or {}).get("default_pct", 0.0)) if mk_on else 0.0

    def markup_of(code):
        if not mk_on:
            return 0.0, terms.MarkupSrc(terms.label("markup.default"), "default")
        g_ = code_group.get(code) or code_group.get(readers.norm_code(code))
        return exceptions.markup_pct(g_, code, mk_rules, sep0, mk_default)

    # 1.24.0: правила шаблону, що не підходять жодній позиції (помилка в шляху / коді) — не діють мовчки
    all_codes = {}
    for sid in ("dovidnyk", "zalyshky", "spysano", "zayavky"):
        for rec in (src.get(sid) or {}).get("records", []):
            all_codes.setdefault(rec.get("code"), code_group.get(rec.get("code")))
    for rules_, title_ in ((lead_rules, exceptions.LEAD_SHEET), (mk_rules, exceptions.MARKUP_SHEET)):
        for rule_, hint_ in exceptions.unmatched_rules(rules_ or [], all_codes, sep0):
            problems.append(Problem("RuleNotApplied", _L("Шаблон виключень"), rule_.get("row"), "",
                                    _L("{p1}, лист «{title_}», рядок {p2}: «{p3}» — правило не застосовано: {hint_}", p1=os.path.basename(_exceptions_path(settings)), title_=title_, p2=rule_.get('row'), p3=rule_['root'], hint_=hint_)))

    if src.get("zayavky"):
        zsrc = src["zayavky"]
        try:
            fcells = readers.formula_cells(zsrc["path"], zsrc["sheet"])
            fall = readers.formula_cells(zsrc["path"], zsrc["sheet"], all_formulas=True)
        except Exception as exc:  # перевірка кешу формул не повинна зупиняти обробку
            fcells, fall = set(), set()
            s_warn = list(s_warn) + [_L("Заявки: не вдалося перевірити формули ({p1})", p1=type(exc).__name__)]
        suppliers = zayavky.load_suppliers(zsrc["path"], problems, Problem, zsrc["label"])
        zay = zayavky.process(zsrc, settings, problems, today, fcells, Problem, suppliers, price_log,
                              folder_of=folder_of, all_formula_cells=fall, markup_of=markup_of,
                              group_of=lambda c_: code_group.get(c_) or code_group.get(readers.norm_code(c_)))
        # 1.24.0: коди лише із заявок (без «Группа ТМЦ» у Довіднику / Залишках / Списано) — типові строки й %
        if lead_rules or mk_rules:
            for code_, bs_ in zay.items():
                if code_group.get(code_) or code_group.get(readers.norm_code(code_)):
                    continue
                pct_ = markup_of(code_)
                fl_ = folder_of(code_)
                problems.append(Problem(
                    "ZNoGroupDefaults", zsrc["label"], bs_[0]["row"], code_,
                    _L("коду немає в Довіднику / Залишках / Списано — «Группа ТМЦ» невідома, правила папок "
            "шаблону не застосовано: націнка ") + (f"{pct_[0]:g} % ({pct_[1]})" if terms.kind_of(pct_[1]) != "default" else
                                                _L("типова {p1:g} %", p1=pct_[0]))
                    + _L(", строки ") + (_L("за кодом з шаблону") if fl_ else _L("постачальника / типові"))
                    + _L(". Додайте код у Довідник ТМЦ або окремим рядком (кодом) у шаблон виключень")))
        # Строки на листі «Параметри» файла заявок мають збігатися з settings.json → lead_times
        fparams = zayavky.read_params(zsrc["path"])
        for k, v in (fparams or {}).items():
            want = settings.get("lead_times", {}).get(k)
            if want is not None and v is not None and float(v) != float(want):
                problems.append(Problem("ZLeadMismatch", zsrc["label"], None, "",
                                        _L("«Параметри»: {k} = {v:g} дн., у settings.json — {want:g} дн. Формули файла рахують "
            "за файлом, прогнози програми — за settings.json", k=k, v=v, want=want)))

    ctx.step(50, _L("Зведення за кодом ТМЦ"))
    dov = _index_unique(src["dovidnyk"], problems)
    if zay:
        _check_dov_currency(zay, dov, src.get("zayavky") or {}, problems)
    zal = _aggregate_zalyshky(src["zalyshky"], settings, problems)
    # 1.18.0 Ф7: дні в Довіднику рахуються на дату звіту (дата залишків), а не на системну дату — інакше при
    # застарілих залишках кожен рядок давав би хибну розбіжність
    _check_days_consistency(zal, dov, src["dovidnyk"], today, problems)

    if src.get("zayavky"):
        _check_maybe_arrived(zay, zal, src["zayavky"]["label"], settings, problems, Problem)

    # Списано: помісячні суми
    sp_by_code, sp_first, months = {}, {}, set()
    sp_last = None
    sp_label = src["spysano"]["label"]
    for n, rec in enumerate(src["spysano"]["records"]):
        if n % 2000 == 0:
            ctx.check()
        v = rec["v"]
        d = readers.parse_date(v.get("date"))
        if d is None:
            problems.append(Problem("BadDate", sp_label, rec["row"], rec["code"],
                                    _L("дату операції «{p1}» не розпізнано — рядок не враховано", p1=v.get('date')),
                                    field="date"))
            continue
        q, ok = readers.parse_number(v.get("qty"))
        if not ok:
            problems.append(Problem("NotNumber", sp_label, rec["row"], rec["code"],
                                    _L("Кол-во «{p1}» не є числом — рядок не враховано", p1=v.get('qty')),
                                    field="qty"))
            continue
        sp_first.setdefault(rec["code"], rec)
        sp_last = d if sp_last is None or d > sp_last else sp_last
        if q is None:
            continue
        key = (d.year, d.month)
        months.add(key)
        bucket = sp_by_code.setdefault(rec["code"], {})
        bucket[key] = bucket.get(key, 0) + q

    month_keys = sorted(months)
    if month_keys and settings.get("months_continuous", True):
        (y, m), last = month_keys[0], month_keys[-1]
        month_keys = []
        while (y, m) <= last:
            month_keys.append((y, m))
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    order = list(dov)
    seen = set(order)
    for code in list(zal) + list(sp_first) + list(zay):
        if code not in seen:
            seen.add(code)
            order.append(code)
            if code in zal:
                where, row = src["zalyshky"]["label"], zal[code]["row"]
            elif code in sp_first:
                where, row = sp_label, sp_first[code]["row"]
            else:
                where, row = src["zayavky"]["label"], zay[code][0]["row"]
            problems.append(Problem("NotInDovidnyk", where, row, code,
                                    _L("код відсутній у Довіднику — позицію додано, дані Довідника порожні")))
    if settings.get("only_with_activity"):
        order = [c for c in order if c in zal or c in sp_by_code or c in zay]

    zay_first = {c: {"row": b[0]["row"], "v": {"name": b[0]["name"]}} for c, b in zay.items()}
    by_src = {"dovidnyk": dov, "zalyshky": zal, "spysano": sp_first, "zayavky": zay_first}
    name_checks = {"zalyshky": [0, 0], "spysano": [0, 0]}
    if src.get("zayavky"):
        name_checks["zayavky"] = [0, 0]
    dov_name_to_code = {}
    for code, rec in dov.items():
        nm = readers.norm_header(rec["v"].get("name"))
        if nm:
            dov_name_to_code.setdefault(nm, rec["v"].get("code_raw"))

    items = []
    depth_reported = set()
    outside_reported = set()
    sep = settings["group_separator"]
    root_segs = [x.strip().casefold() for x in (settings.get("group_root") or "").split(sep)
                 if x.strip()]
    for n, code in enumerate(order):
        if n % 2000 == 0:
            ctx.check()
        rv = {}
        group, group_src = None, None
        for sid in settings["group_sources"]:
            rec = by_src[sid].get(code)
            g = readers.norm_text(rec["v"].get("group")) if rec else ""
            if g:
                group, group_src = g, sid
                break
        name = None
        for sid in settings["name_sources"]:
            rec = by_src[sid].get(code)
            if rec and readers.norm_text(rec["v"].get("name")):
                name = rec["v"]["name"]
                break
        if name is None and code in zay:
            name = next((b["name"] for b in zay[code] if readers.norm_text(b["name"])), None)
        code_raw = next((by_src[s][code]["v"]["code_raw"] for s in ("dovidnyk", "zalyshky", "spysano")
                         if code in by_src[s]), zay[code][0]["code_raw"] if code in zay else code)

        if code in dov:
            dn = readers.norm_header(dov[code]["v"].get("name"))
            for sid in name_checks:
                rec = by_src[sid].get(code)
                on = readers.norm_header(rec["v"].get("name")) if rec else ""
                if not rec or not on or not dn:
                    continue
                name_checks[sid][0] += 1
                if on != dn:
                    name_checks[sid][1] += 1
                    hint = dov_name_to_code.get(on)
                    extra = _L("; у Довіднику ця назва має код {hint}", hint=hint) if hint is not None else ""
                    problems.append(Problem(
                        "NameMismatch", src[sid]["label"], rec["row"], code,
                        _L("Довідник: «{p1}» ≠ {p2}: «{p3}»{extra}", p1=readers.norm_text(dov[code]['v'].get('name')), p2=src[sid]['label'], p3=readers.norm_text(rec['v'].get('name')), extra=extra)))
        gz = readers.norm_text(zal[code]["v"].get("group")) if code in zal else ""
        gs = readers.norm_text(sp_first[code]["v"].get("group")) if code in sp_first else ""
        if gz and gs and gz != gs:
            problems.append(Problem("GroupMismatch", sp_label, sp_first[code]["row"], code,
                                    _L("Залишки: «{gz}» ≠ Списано: «{gs}»; використано {group_src}", gz=gz, gs=gs, group_src=group_src)))
        if not group:
            problems.append(Problem("NoGroup", "", None, code,
                                    _L("групу не знайдено в жодному джерелі — позиція в «")
                                    + settings["no_group_label"] + "»"))
        for col in settings["output_columns"]:
            sid = col.get("src")
            if not sid:
                continue
            rec = by_src[sid].get(code) if sid != "spysano" else None
            rv[col["id"]] = rec["v"].get(col["id"]) if rec else None
            if rec and col.get("format") in ("qty", "money", "price", "int"):
                val, ok = readers.parse_number(rv[col["id"]])
                if not ok:
                    problems.append(Problem(
                        "NotNumber", src[sid]["label"], rec["row"], code,
                        _L("{p1}: «{p2}» не є числом — залишено як є, у підсумки не входить", p1=col['id'], p2=rv[col['id']]),
                        field=col["id"]))
                elif isinstance(rv[col["id"]], str):
                    rv[col["id"]] = val
            if col.get("format") == "date" and rv[col["id"]] is not None:
                d = rv[col["id"]]
                rv[col["id"]] = d.date() if isinstance(d, dt.datetime) else d
        rv["group"] = group
        rv["code"] = code_raw
        rv["name"] = name
        rv["months"] = sp_by_code.get(code, {})
        rv["batches"] = zay.get(code, [])
        segs = [s.strip() for s in group.split(sep)] if group else [settings["no_group_label"]]
        segs = [s for s in segs if s] or [settings["no_group_label"]]
        if group and root_segs:
            if [x.casefold() for x in segs[:len(root_segs)]] == root_segs and len(segs) > len(root_segs):
                segs = segs[len(root_segs):]
            elif group not in outside_reported:
                outside_reported.add(group)
                problems.append(Problem("OutsideRoot", "", None, code,
                                        _L("група «{group}» не починається з «{p1}» — показано повним шляхом", group=group, p1=settings['group_root'])))
        maxd = int(settings["max_outline_depth"])
        if len(segs) > maxd and group not in depth_reported:
            depth_reported.add(group)
            problems.append(Problem("DepthLimited", "", None, code,
                                    _L("група має {p1} рівнів, Excel дозволяє {maxd}; останні рівні об'єднано в один: «{group}»", p1=len(segs), maxd=maxd, group=group)))
        if len(segs) > maxd:
            segs = segs[:maxd - 1] + [sep.join(segs[maxd - 1:])]
        rv["_path"] = segs
        rv["_outside"] = bool(group and root_segs and group in outside_reported)
        items.append(rv)

    # Шаблон виключень: позиції виключених папок прибираються повністю (із заявками й прогнозом)
    ex_path = _exceptions_path(settings)
    ex_rules, ex_warn = exceptions.load(ex_path, settings.get("exceptions_sheet", "Виключені групи"))
    if ex_warn:
        s_warn = list(s_warn) + [ex_warn]
        problems.append(Problem("ExceptionsFile", "", None, "", ex_warn))
    excluded = {}
    if ex_rules and not settings.get("apply_exclusions", True):
        ex_rules = []   # 1.21.0: профіль «Лаки» — виключення папок фольги не застосовуються (строки — так)
    if ex_rules:
        kept = []
        for it in items:
            r = exceptions.match(it.get("group"), ex_rules, sep)
            if r:
                excluded[r["group"]] = excluded.get(r["group"], 0) + 1
            else:
                kept.append(it)
        # 1.23.0: виключено понад поріг (типово 50 %) позицій — найімовірніше, правило за назвою папки надто широке
        # («Папір» виключає всю «Материалы - Папір - …»)
        n_all, n_ex = len(items), len(items) - len(kept)
        lim = float(settings.get("excluded_warn_ratio", 0.5))
        if n_all and n_ex / n_all > lim:
            top = sorted(excluded.items(), key=lambda kv: -kv[1])[:5]
            msg = (_L("шаблон виключень прибрав {n_ex} з {n_all} позицій ({p1:.0%} > {lim:.0%}); найбільше — ", n_ex=n_ex, n_all=n_all, p1=n_ex / n_all, lim=lim)
                   + ", ".join(f"«{g}» {n}" for g, n in top)
                   + _L(". Перевірте правила зі способом «назва папки»: назва збігається з будь-яким рівнем "
            "шляху («Папір» = вся «Материалы - Папір - …»)"))
            problems.append(Problem("ExcludedMajority", "", None, "", msg))
            s_warn = list(s_warn) + [terms.serious_warning(msg)]
        items = kept

    items.sort(key=lambda it: (it.get("_outside", False), [_natural_key(s) for s in it["_path"]],
                               _natural_key(it.get("name") or ""),
                               _natural_key(str(it.get("code")))))

    _risk_checks(items, sp_by_code, month_keys, today, settings, problems, Problem, sp_last)
    wo_cov = _writeoff_quality(items, sp_last, today, settings, problems, Problem, sp_label)

    mismatch = {}
    for sid, (total, bad) in name_checks.items():
        mismatch[sid] = (total, bad)
    warnings = list(s_warn)
    ratio_lim = float(settings.get("name_mismatch_warn_ratio", 0.5))
    for sid, (total, bad) in mismatch.items():
        if total and bad / total >= ratio_lim:
            warnings.append(terms.serious_warning(
                _L("для {bad} з {total} кодів назва у «{p1}» не збігається з Довідником. Ймовірно, "
            "колонка «Внутренний код ТМЦ» у файлах зсунута/підмінена — результат зведення за "
            "кодом недостовірний. Див. лист «Проблеми» (NameMismatch).", bad=bad, total=total, p1=src[sid]['label'])))

    ctx.step(70, _L("Формування Excel"))
    stamp = dt.datetime.now()
    out_name = settings["output_name"].replace("{date}", stamp.strftime("%Y-%m-%d_%H%M%S"))
    _pf = (settings.get("profiles") or {}).get(settings.get("profile") or "foil") or {}
    if _pf.get("file_suffix"):
        _b, _e = os.path.splitext(out_name)
        out_name = _b + _pf["file_suffix"] + _e   # 1.21.0: результат лаків — окремо (result_…_Лаки.xlsx)
    out_path = os.path.join(out_dir, out_name)
    base_, ext_ = os.path.splitext(out_path)
    n_ = 2
    while os.path.exists(out_path):  # кілька запусків за одну секунду — не перезаписувати попередній результат
        out_path = f"{base_}_{n_}{ext_}"
        n_ += 1
    if os.path.normcase(os.path.abspath(out_path)) in in_paths:
        raise ProcessingError(_L("Шлях результату збігається з вхідним файлом — запис скасовано"))

    meta = {
        "version": VERSION, "started": stamp, "settings": settings, "settings_path": s_path,
        "sources": {k: _source_metadata(k, v, settings)
                    for k, v in src.items() if v is not None and not v.get("empty")},
        "warnings": warnings, "mismatch": mismatch,
        "zal_aggregated": sum(1 for r in zal.values() if r.get("n", 1) > 1),
        "month_keys": month_keys,
        "month_titles": [_month_label(settings, y, m) for (y, m) in month_keys],
        "excluded": {"rules": [r["group"] + (_L(" (повний шлях)") if r["mode"] == "path" else "") for r in ex_rules],
                     "counts": excluded, "file": ex_path if ex_rules or ex_warn else ""},
        "zayavky": ({"today": today, "today_src": today_src,
                     "batches": sum(len(b) for b in zay.values()),
                     "multi": sum(1 for b in zay.values() if len(b) > 1),
                     "arrived": sum(1 for p in problems if p.kind == "ZArrived"),
                     "codes": len(zay),
                     # 1.31.0: кількість контейнерів (різні «№ контейнера» / рядки з «Сума контейнера»)
                     "containers": len({pm.get("group") for bs in zay.values() for b in bs
                                        for pm in (b.get("payments") or []) if pm.get("group")}),
                     "currencies": zayavky.currencies_of(zay, settings)} if src.get("zayavky") else None),
        "lead_rules": lead_rules,
        "markup": {"default": mk_default, "rules": mk_rules, "enabled": mk_on},
        "markup_of": markup_of,
    }
    fc = None
    if src.get("zayavky") is not None or settings.get("purchase_forecast", {}).get("enabled", True):
        if settings.get("purchase_forecast", {}).get("enabled", True):
            fc = forecast.build(items, settings, today, settings["month_names"], price_log,
                                suppliers if src.get("zayavky") else {}, month_keys, lead_rules=lead_rules)
    if fc is not None:
        for p_ in fc.get("payments") or []:
            pct_, _src = markup_of(p_.get("code"))
            p_["markup"] = round((p_.get("sum") or 0) * pct_ / 100, 2)
            p_["markup_pct"] = pct_
        for r_ in fc.get("rows") or []:
            pct_, _src = markup_of(r_.get("code"))
            r_["markup"] = round(r_["amount"] * pct_ / 100, 2) if r_.get("amount") is not None else None
    meta["forecast"] = fc
    if fc is not None:
        # 1.17.0 етап 4: проблеми прогнозу (запасний метод, коротка історія, обрізані тиражі)
        from . import demand as _dm
        for kind, code, text in _dm.code_issues(fc["traj"], fc["demand"]):
            problems.append(Problem(kind, src["spysano"]["label"], None, code, text))
        for g_ in fc.get("spec_price_gaps") or []:   # 1.18.0 Ф6
            problems.append(Problem(
                "SpecPartialPrice", src["spysano"]["label"], None, g_["codes"][0],
                _L("специфікація {p1}: у заявці беруть участь коди {p2}, але для {p3} немає ціни — суми "
            "цих рядків і підсумок групи неповні", p1=g_['spec'], p2=', '.join(g_['with_rows']), p3=', '.join(g_['codes']))))
    meta["price_log"] = price_log
    meta["today"] = today
    meta["today_src"] = today_src
    meta["dates"] = dates_info
    meta["writeoff_coverage"] = wo_cov
    meta["avg"] = forecast.avg_map(items, settings, today)
    # 1.17.0 етап 3: помісячний прогноз списання по коду (SSOT — engine/demand.py) для днів запасу, статусу,
    # приховування рядків; «avg» лишається для колонки «Днів (за середнім, 1.16)» і режиму history
    from . import demand as _demand
    meta["demand"] = _demand.code_map(items, settings, today, month_keys)
    days_ahead = int(settings["zayavky"].get("payment_plan", {}).get("default_days", 7))
    meta["kpi"] = _kpi(items, fc, today, days_ahead)
    stats = write_result(out_path, items, problems, meta, settings, ctx)
    # 1.23.0: окремий підсумковий план оплат (фольга + лаки) — з цього результату й останнього іншого профілю
    summary = None
    if src.get("zayavky") and (settings.get("payment_summary") or {}).get("enabled", True):
        ctx.step(97, _L("План оплат: фольга + лаки"))
        try:
            from . import payplan_summary
            summary = payplan_summary.build(out_dir, out_path, settings.get("profile") or "foil",
                                            stale_days=int((settings.get("payment_summary") or {})
                                                           .get("stale_days", 7)))
            warnings = list(warnings) + summary["warnings"]
        except Exception as exc:  # noqa: BLE001 — основний звіт уже записано; підсумок не повинен його зривати
            warnings = list(warnings) + [_L("План оплат (фольга + лаки) не сформовано: {p1}: {exc}", p1=type(exc).__name__, exc=exc)]
    # 0.8.0 (фаза 7): копії звіту без Excel — HTML (один файл) і CSV; з уже записаної книги (ті самі значення)
    exports_res = None
    fmts_ = exports.settings_formats(settings)
    if fmts_:
        ctx.step(98, _L("Копії звіту: HTML / CSV"))
        try:
            exports_res = exports.export_report(out_path, fmts_, delimiter=(settings.get("exports") or {}).get("csv_delimiter", ";"))
        except Exception as exc:  # noqa: BLE001 — основний звіт уже записано
            logging.getLogger("foilcast").exception("exports")
            warnings = list(warnings) + [_L("Копії звіту HTML / CSV не створено: {p1}: {exc}", p1=type(exc).__name__, exc=exc)]
    ctx.step(100, _L("Готово"))
    from . import problem_info
    # 1.20.0: у вікні програми — лише попередження, увімкнені для програми (problems_visibility.*.app)
    papp = problem_info.filter_visible(problems, settings, "app")
    counts = {}
    for p in papp:
        counts[p.kind] = counts.get(p.kind, 0) + 1
    hidden = {}
    for p in problems:
        if not problem_info.visible(p.kind, settings, "app"):
            hidden[p.kind] = hidden.get(p.kind, 0) + 1
    kpi = meta["kpi"]
    sev = problem_info.counts(papp)
    return {"output_path": out_path, "items": len(items), "months": meta["month_titles"], "kpi": kpi,
            "payplan_summary": summary["path"] if summary else None, "exports": exports_res,
            "problems": counts, "problems_hidden": hidden, "severity": sev, "warnings": warnings, "stats": stats,
            "seconds": round(time.time() - t0, 2),
            "zayavky": meta["zayavky"], "today": today, "today_src": today_src, "dates": dates_info,
            "sources": {k: v["rows"] for k, v in meta["sources"].items()}}
