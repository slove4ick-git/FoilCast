"""D1/D2: дата звіту і свіжість вхідних файлів.

D1 — «сьогодні» для станів партій, прогнозів і плиток = дата залишків із заголовка «Остаток на ДД.ММ.РРРР».
     Пріоритет: zayavky.today (settings / --today) → дата залишків (report_date.source = "stock") → системна.
D2 — попередження StaleFiles, якщо дати файлів розходяться більше ніж на report_date.max_gap_days:
     залишки (з заголовка), списання (остання «Дата операции»), заявки (дата збереження файла / остання введена
     дата), а також дата залишків vs системна дата (звіт по застарілих залишках).
"""
import datetime as dt
import os
import re

from . import readers, terms
from foilcast.i18n import _L

_DATE_RE = re.compile(r"(\d{1,2})[./](\d{1,2})[./](\d{4})")


def stock_date_info(zal_src):
    """-> (дата|None, звідки: 'header' | 'column' | None). Спершу дата в заголовку колонки («Остаток на 10.11.2026»),
    далі — колонка `as_of` (нейтральний формат: дата залишків у кожному рядку; береться найпізніша)."""
    if not zal_src:
        return None, None
    for fid in ("ost_qty", "ost_sum", "ost_price"):
        lab = (zal_src.get("labels") or {}).get(fid)
        if not lab:
            continue
        m = _DATE_RE.search(readers.norm_text(lab[0]))
        if m:
            try:
                return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1))), "header"
            except ValueError:
                return None, None
    if "as_of" in (zal_src.get("has") or ()):
        ds = [readers.parse_date(r["v"].get("as_of")) for r in zal_src.get("records", [])]
        ds = [d for d in ds if d]
        if ds:
            return max(ds), "column"
    return None, None


def stock_date(zal_src):
    """Дата залишків (з заголовка «Остаток на 10.11.2026» або з колонки as_of) або None."""
    return stock_date_info(zal_src)[0]


def last_writeoff(sp_src):
    if not sp_src:
        return None
    ds = [readers.parse_date(r["v"].get("date")) for r in sp_src["records"]]
    ds = [d for d in ds if d]
    return max(ds) if ds else None


def zayavky_date(z_src, settings):
    """Дата актуальності файла заявок: остання введена дата (заявка/фактичні оплати), але не пізніше дати
    збереження файла. Повертає (дата, пояснення)."""
    if not z_src:
        return None, ""
    entered = []
    for r in z_src["records"]:
        for f in ("date_req", "adv1_date", "adv2_date", "rest_paid_date"):
            d = readers.parse_date(r["v"].get(f))
            if d and 1901 <= d.year <= 2100:
                entered.append(d)
    try:
        saved = dt.date.fromtimestamp(os.path.getmtime(z_src["path"]))
    except OSError:
        saved = None
    if saved:
        return saved, _L("дата збереження файла")
    if entered:
        return max(entered), _L("остання введена дата")
    return None, ""


def system_today():
    """1.18.0 Ф7: системна дата комп'ютера — єдина точка (SSOT) для порівнянь «звіт застарів»; тести підміняють її."""
    return dt.date.today()


def staleness(today, settings):
    """1.18.0 Ф7: на скільки днів системна дата пізніша за дату звіту -> (днів, застарілий?).
    Застарілий — понад report_date.max_gap_days (той самий допуск, що в StaleFiles)."""
    gap = int(settings.get("report_date", {}).get("max_gap_days", 7))
    days = (system_today() - today).days if today else 0
    return days, days > gap


def source_data_date(source_id, src, settings):
    """Повертає найкращу доступну дату даних джерела та зрозуміле пояснення."""
    if source_id == "zalyshky":
        date = stock_date(src)
        return date, (_L("дата залишків із заголовка") if stock_date_info(src)[1] != "column" else _L("дата залишків із колонки as_of")) \
            if date else _L("дату даних не знайдено")
    if source_id == "spysano":
        date = last_writeoff(src)
        return date, _L("остання операція списання") if date else _L("дату операції не знайдено")
    if source_id == "zayavky":
        return zayavky_date(src, settings)
    return None, _L("дата даних у файлі не визначається")


def resolve_today(settings, zal_src, problems, Problem):
    """-> (today, пояснення). Пріоритет: zayavky.today → дата залишків → системна."""
    raw = (settings["zayavky"].get("today") or "").strip()
    if raw:
        d = readers.parse_date(raw)
        if d is None:
            raise ValueError(_L("zayavky.today='{raw}' — невірна дата (потрібно РРРР-ММ-ДД)", raw=raw))
        return d, terms.TodaySrc(_L("з налаштувань (zayavky.today / --today)"), "settings")
    rd = settings.get("report_date", {})
    if rd.get("source", "stock") == "stock":
        sd, how = stock_date_info(zal_src)
        if sd:
            return sd, terms.TodaySrc(terms.label("today.src_stock" if how == "header" else "today.src_stock_column"), "stock")
        problems.append(Problem("StaleFiles", terms.label("source.zalyshky"), None, "", sid="zalyshky", text=
                                _L("дату залишків у заголовку «Остаток на …» не знайдено — дата звіту = системна")))
    return system_today(), terms.TodaySrc(terms.label("today.src_system"), "system")


def check(settings, src, today, problems, Problem):
    """D2: розбіжності дат файлів. Повертає dict дат для «Умови_обробки» / перевірки."""
    gap = int(settings.get("report_date", {}).get("max_gap_days", 7))
    sd = stock_date(src.get("zalyshky"))
    lw = last_writeoff(src.get("spysano"))
    zd, zwhy = zayavky_date(src.get("zayavky"), settings)
    sysd = system_today()
    info = {"stock": sd, "writeoff": lw, "zayavky": zd, "zayavky_why": zwhy, "system": sysd, "gap": gap}
    if sd is None:
        return info
    pairs = [("spysano", _L("остання операція"), lw), ("zayavky", zwhy, zd), ("system_date", _L("сьогодні"), sysd)]
    for sid, what, d in pairs:
        name = terms.label("source." + sid)
        if d is None:
            continue
        diff = (d - sd).days
        if abs(diff) > gap:
            later = _L("пізніша") if diff > 0 else _L("раніша")
            hint = (_L("залишки застарілі — вивантажте свіжі з @@ERP@@") if diff > 0
                    else _L("файл застарілий — оновіть його"))
            if sid == "system_date":
                hint = _L("звіт формується по залишках, яким уже понад ") + str(diff) + _L(" дн.; вивантажте свіжі")
            problems.append(Problem("StaleFiles", name, None, "",
                                    _L("{name} ({what}): {d:%d.%m.%Y} — на {p1} дн. {later} за дату залишків {sd:%d.%m.%Y} "
            "(допуск {gap} дн.); {hint}", name=name, what=what, d=d, p1=abs(diff), later=later, sd=sd, gap=gap, hint=hint), sid=sid))
    return info
