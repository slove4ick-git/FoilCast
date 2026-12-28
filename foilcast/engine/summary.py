"""1.31.0: короткий підсумок після формування («Готово: 12 заявок, 3 контейнери, …») — один текст для вікна й журналу."""

from foilcast import i18n as _i18n
from foilcast.i18n import _L, _LN


def summary_line(res, label=""):
    """res — результат run_processing. -> «Готово: 12 заявок, 3 контейнери, до оплати 7 днів — 45 000 €,
    прострочено — 2. Попереджень: 1»."""
    from .analytics import money_text
    z = res.get("zayavky") or {}
    k = res.get("kpi") or {}
    parts = []
    if z:
        n = z.get("batches", 0)
        parts.append(_LN("plural.orders", n))
        c = z.get("containers", 0)
        if c:
            parts.append(_LN("plural.containers", c))
        if k:
            parts.append(_L("до оплати {p1} днів — {p2}", p1=k.get('days_ahead', 7), p2=money_text(k['soon_by_cur']) if k.get('soon_by_cur') else _L("немає")))
            od = k.get("overdue_n", 0)
            parts.append(_L("прострочено — {od}", od=od) + (f" ({money_text(k.get('overdue_by_cur') or {})})" if od else ""))
    else:
        parts.append(_LN("plural.items", res.get("items", 0)))
    warn = sum((res.get("problems") or {}).values())
    head = _L("Готово{p1}: ", p1=(' (' + label + ')') if label else '')
    return head + _i18n.list_sep().join(parts) + _L(". Попереджень: {warn}", warn=warn)
