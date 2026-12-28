"""Перевірки імпорту над канонічним Dataset (фаза 3): дублікати, різні написання, сумнівні значення.

Принцип: НІЧОГО не виправляється мовчки — повертаються знахідки з поясненням ВПЛИВУ на результат. Знахідка:
(kind, entity, row, code, text). Створення Problem і відображення — `foilcast.engine.importing`.
Усі перевірки лише читають Dataset; пороги — параметри (типові безпечні)."""
import datetime as dt
import re
from collections import defaultdict, namedtuple

from . import values as V
from foilcast import i18n as _i18n
from foilcast.i18n import _L

Finding = namedtuple("Finding", "kind entity row code text")


def _norm_group(g, sep):
    s = V.clean_text(g).casefold()
    if sep and sep.strip():
        s = re.sub(r"\s*" + re.escape(sep.strip()) + r"\s*", sep.strip(), s)
    return s


def _norm_name(n):
    s = V.clean_text(n).casefold()
    return re.sub(r"[\s\-_.,;:/\\()\[\]«»\"']+", " ", s).strip()


def _code_key(c):
    s = V.clean_text(c).casefold()
    return s.lstrip("0") or "0" if s.isdigit() else s


def _example_rows(ds, n):
    """Приклади з шаблону (коди EX-001…) лишилися в даних: звіт буде про синтетичні дані — критичне попередження."""
    from . import schema
    ex = set(schema.EXAMPLE_CODES)
    hit = {}
    for ent in ("items", "stock", "consumption", "orders"):
        k = sum(1 for r in getattr(ds, ent) if r.item_code in ex)
        if k:
            hit[ent] = k
    if not hit:
        return []
    where = ", ".join(f"{e}: {k}" for e, k in sorted(hit.items()))
    return [Finding("ImportExampleData", None, None, sorted(ex)[0],
                    _L("у даних лишилися рядки-приклади з шаблону (коди {p1}; {where}). Звіт буде "
            "побудовано на СИНТЕТИЧНИХ даних: видаліть приклади й додайте свої", p1=', '.join(sorted(ex)), where=where))]


def check_dataset(ds, group_sep=" - ", report_date=None, amount_tol_rel=0.02, amount_tol_abs=1.0, max_examples=5):
    out = _example_rows(ds, max_examples)
    out += _code_variants(ds, max_examples)
    out += _group_spelling(ds, group_sep, max_examples)
    out += _similar_names(ds, max_examples)
    out += _duplicate_rows(ds, max_examples)
    out += _amount_mismatch(ds, amount_tol_rel, amount_tol_abs, max_examples)
    out += _suspicious(ds, report_date, max_examples)
    return out


def _fmt_examples(items, n):
    return "; ".join(items[:n]) + (_L(" … (усього {p1})", p1=len(items)) if len(items) > n else "")


def _code_variants(ds, n):
    by_key = defaultdict(set)
    for ent in ("items", "stock", "consumption", "orders"):
        for r in getattr(ds, ent):
            if r.item_code:
                by_key[_code_key(r.item_code)].add(r.item_code)
    groups = [sorted(v) for v in by_key.values() if len(v) > 1]
    if not groups:
        return []
    ex = [" / ".join(f"«{c}»" for c in g) for g in sorted(groups)]
    return [Finding("ImportCodeVariants", None, None, groups[0][0],
                    _L("{p1} груп кодів, що відрізняються лише початковими нулями, регістром чи пробілами: "
            "{p2}. Програма вважає їх РІЗНИМИ позиціями: залишки, списання й заявки таких кодів "
            "не об'єднуються", p1=len(groups), p2=_fmt_examples(ex, n)))]


def _group_spelling(ds, sep, n):
    by_key = defaultdict(set)
    for ent in ("items", "stock", "consumption"):
        for r in getattr(ds, ent):
            g = V.clean_text(r.group_path)
            if g:
                by_key[_norm_group(g, sep)].add(g)
    groups = [sorted(v) for v in by_key.values() if len(v) > 1]
    if not groups:
        return []
    ex = [" ≠ ".join(f"«{g}»" for g in grp[:3]) for grp in sorted(groups)]
    return [Finding("ImportGroupSpelling", None, None, "",
                    _L("{p1} груп (папок) відрізняються лише регістром/пробілами: {p2}. У звіті це окремі "
            "папки зі своїми підсумками", p1=len(groups), p2=_fmt_examples(ex, n)))]


def _similar_names(ds, n):
    by_name = defaultdict(set)
    for r in ds.items:
        nm = _norm_name(r.name)
        if nm and r.item_code:
            by_name[nm].add(r.item_code)
    dup = {k: sorted(v) for k, v in by_name.items() if len(v) > 1}
    if not dup:
        return []
    ex = [f"«{k}»: {', '.join(v[:4])}" for k, v in sorted(dup.items())]
    return [Finding("ImportSimilarNames", "items", None, next(iter(dup.values()))[0],
                    _L("{p1} назв повторюються в різних кодів довідника: {p2}. Якщо це одна позиція з двома "
            "кодами — залишки й списання рахуються окремо", p1=len(dup), p2=_fmt_examples(ex, n)))]


def _row_key(r, fields):
    return tuple(getattr(r, f) for f in fields)


def _duplicate_rows(ds, n):
    out = []
    specs = (("stock", ("item_code", "qty", "amount", "unit_price", "reserved_qty", "last_move_date", "last_receipt_date",
                        "warehouse"), _L("Залишки"), _L("залишок за кодом буде завищено (рядки підсумовуються)")),
             ("consumption", ("item_code", "date", "qty"), _L("Списання"),
              _L("списання завищено; якщо це два справжні однакові списання — нічого робити не треба")))
    for ent, fields, label, impact in specs:
        seen, dups = {}, []
        for r in getattr(ds, ent):
            k = _row_key(r, fields)
            if all(x is None for x in k[1:]):
                continue
            if k in seen:
                dups.append((r, seen[k]))
            else:
                seen[k] = r
        if dups:
            qty = sum((d.qty or 0) for d, _f in dups if isinstance(d.qty, (int, float)))
            ex = [_L("рядок {d_row} = рядок {f_row} (код {d_item_code})", d_row=d.row, f_row=f.row, d_item_code=d.item_code) for d, f in dups]
            out.append(Finding("ImportDuplicateRows", ent, dups[0][0].row, dups[0][0].item_code,
                               _L("{label}: {p1} рядків повністю збігаються з попередніми: {p2}. Кількість у дублях: "
            "{qty:,.3f}; {impact}", label=label, p1=len(dups), p2=_fmt_examples(ex, n), qty=qty, impact=impact).replace(*_i18n.thousands_sep())))
    return out


def _amount_mismatch(ds, rel, ab, n):
    bad = []
    for r in ds.stock:
        q, p, a = r.qty, r.unit_price, r.amount
        if all(isinstance(x, (int, float)) for x in (q, p, a)) and q and p:
            diff = abs(q * p - a)
            if diff > max(ab, rel * abs(a)):
                bad.append((r, q * p, a))
    if not bad:
        return []
    ex = [_L("рядок {r_row}, код {r_item_code}: {r_qty:g} × {r_unit_price:g} = {calc:,.2f}, у "
            "файлі {a:,.2f}", r_row=r.row, r_item_code=r.item_code, r_qty=r.qty, r_unit_price=r.unit_price, calc=calc, a=a).replace(*_i18n.thousands_sep())
          for r, calc, a in bad]
    return [Finding("ImportAmountMismatch", "stock", bad[0][0].row, bad[0][0].item_code,
                    _L("Залишки: у {p1} рядках кількість × ціна ≠ вартості (допуск {rel:.0%} або {ab:g}): "
            "{p2}. Середня ціна в звіті = вартість / кількість; перевірте кількість, ціну й "
            "вартість (можливо, зсунуті колонки або різні одиниці)", p1=len(bad), rel=rel, ab=ab, p2=_fmt_examples(ex, n)))]


def _suspicious(ds, report_date, n):
    out = []
    neg = [r for r in ds.stock if isinstance(r.qty, (int, float)) and r.qty < 0]
    if neg:
        out.append(Finding("ImportSuspicious", "stock", neg[0].row, neg[0].item_code,
                           _L("Залишки: від'ємна кількість у {p1} рядках (", p1=len(neg))
                           + _fmt_examples([_L("рядок {r_row}: {r_qty:g}", r_row=r.row, r_qty=r.qty) for r in neg], n)
                           + _L("). Від'ємний залишок зменшує «Всього» і запас у днях")))
    zero_amt = [r for r in ds.stock if r.qty == 0 and isinstance(r.amount, (int, float)) and r.amount]
    if zero_amt:
        out.append(Finding("ImportSuspicious", "stock", zero_amt[0].row, zero_amt[0].item_code,
                           _L("Залишки: нульова кількість із ненульовою вартістю в {p1} рядках (", p1=len(zero_amt))
                           + _fmt_examples([_L("рядок {r_row}", r_row=r.row) for r in zero_amt], n) + ")"))
    if report_date is not None:
        rd = report_date if isinstance(report_date, dt.date) and not isinstance(report_date, dt.datetime) \
            else getattr(report_date, "date", lambda: report_date)()
        fut = [r for r in ds.consumption if r.date is not None and r.date.date() > rd + dt.timedelta(days=1)]
        if fut:
            out.append(Finding("ImportSuspicious", "consumption", fut[0].row, fut[0].item_code,
                               _L("Списання: {p1} рядків із датою пізніше за дату звіту {rd:%d.%m.%Y} (", p1=len(fut), rd=rd)
                               + _fmt_examples([_L("рядок {r_row}: {r_date:%d.%m.%Y}", r_row=r.row, r_date=r.date) for r in fut], n)
                               + _L("). Можлива помилка формату дати (ДД/ММ ↔ ММ/ДД)")))
    old = [r for r in ds.consumption if r.date is not None and r.date.year < 1990]
    if old:
        out.append(Finding("ImportSuspicious", "consumption", old[0].row, old[0].item_code,
                           _L("Списання: {p1} рядків із датою до 1990 р. (", p1=len(old))
                           + _fmt_examples([_L("рядок {r_row}: {r_date:%d.%m.%Y}", r_row=r.row, r_date=r.date) for r in old], n) + ")"))
    return out
