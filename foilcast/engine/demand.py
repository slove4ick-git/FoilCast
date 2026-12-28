"""Прогноз місячного списання (SSOT для «Прогнозу закупівель»; з етапу 3 — і для днів запасу / статусу).

Методи (settings.purchase_forecast.method):
- avg       — середнє за avg_months повних місяців перед місяцем звіту; якщо ВЛАСНА історія коду (від першого
              ненульового списання) ≥ seasonality.min_months, середнє очищується від сезонності й множиться на
              індекс календарного місяця (C6; виправлено в 1.17.0);
- ly_month  — списання того самого місяця минулого року × коефіцієнт тренду;
- ly_season — зважене середнє вікна «місяць минулого року ± season_window» × коефіцієнт тренду.

Для ly_*: ly_years = auto — два минулі роки, якщо історії вистачає (≥ 24 + season_window + 1 міс.), інакше один;
тренд = Σ останніх trend.months повних місяців / середнє Σ тих самих місяців за тими роками, що й база
(1.18.0: один рік або середнє двох, як у ly_years), обмежений [min; max]
(бази немає або вона 0 — тренд 1); outlier_cap (вимкнено типово) обмежує місяць минулого року значенням
factor × медіана ненульових місяців коду за останні 12 міс. Методи ly_* ніколи не множаться на індекс C6.

Запасний метод (fallback, типово avg):
- для всього звіту — історія < min_history_months;
- для коду — код почали списувати менше ніж 12 міс. тому, або база минулого року на всьому горизонті = 0 при
  ненульовому середньому за останні місяці (середнє БЕЗ C6: індекс C6 для такого коду занижує прогноз);
- для окремого місяця — місяця минулого року немає в історії (горизонт довший за 12 міс.).
Модуль не імпортує GUI і не пише Excel.
"""
import calendar

from . import readers
from foilcast import i18n as _i18n
from foilcast.i18n import _L
from foilcast.i18n import lazy

METHODS = ("avg", "ly_month", "ly_season")
LY_METHODS = ("ly_month", "ly_season")
METHOD_TITLES = lazy({"avg": "середнє за останні місяці", "ly_month": "той самий місяць минулого року",
                 "ly_season": "сезон минулого року (місяць ± вікно)"}, "report")
# Підписи для вікна «Налаштування» і звіту — простими словами (SSOT, GUI лише показує)
METHOD_LABELS = lazy({"avg": "Середнє за останні місяці",
                 "ly_month": "Як цей місяць минулого року",
                 "ly_season": "Як сезон минулого року (рекомендовано)"}, "report")
METHOD_HELP = lazy({
    "avg": "Беремо, скільки в середньому списували за останні кілька повних місяців (поле «Середнє списання за»), "
           "і вважаємо, що наступні місяці будуть такими самими. Якщо в коду є щонайменше 12 місяців власної "
           "історії, програма додатково враховує сезонність (C6). Просто й стабільно, але пізно реагує на сезон: "
           "перед піком прогноз занижений, після піку — завищений.",
    "ly_month": "Прогноз на місяць = скільки списали в той самий місяць минулого року, помножене на коефіцієнт "
                "тренду (на скільки зараз списуємо більше чи менше, ніж рік тому). Добре передає сезон, але "
                "один великий разовий тираж минулого року потрапить у прогноз повністю.",
    "ly_season": "Як «місяць минулого року», але береться не один місяць, а він разом із сусідніми (вікно ± N "
                 "місяців); сам місяць має найбільшу вагу. Сезон зберігається, а випадкові піки й провали "
                 "згладжуються. Рекомендований метод для фольги, коли є ≥ 13 місяців історії.",
}, "report")
REASONS = lazy({"short_history": "історія списань коротша за потрібну",
           "new_code": "код почали списувати менше ніж 12 міс. тому",
           "ly_zero": "минулого року в ці місяці списань не було",
           "no_ly_month": "місяця минулого року немає в історії"}, "report")


def _num(v):
    n, ok = readers.parse_number(v)
    return n if ok and n is not None else 0


def month_qty(v):
    """1.18.0 Ф1: списання місяця для прогнозу — не менше 0. Від'ємна сума місяця (сторно / повернення більше за
    списання) у прогноз іде як 0; у колонках місяців «Зведення» лишається фактичне значення (NegativeWriteoff)."""
    return max(0, _num(v))


def add_months(ym, k):
    m0 = ym[1] - 1 + k
    return ym[0] + m0 // 12, m0 % 12 + 1


def seasonal_index(it, span, settings):
    """C6: індекс сезонності за календарним місяцем.

    1.17.0: рахується лише за власною історією коду — від першого місяця з ненульовим списанням до кінця span;
    потрібно ≥ seasonality.min_months таких місяців, інакше None. 1.18.0: береться останні 12 × k повних місяців
    (k = len(історія) // 12) — кожен календарний місяць рівно k разів. (1.16.0 брав увесь період файла «Списано»,
    тож місяці до початку списань коду ставали «сезонним спадом» і новий код отримував занижений прогноз.)"""
    ss = settings.get("seasonality", {})
    if not ss.get("enabled", True):
        return None
    months = it.get("months") or {}
    first = next((i for i, k in enumerate(span) if month_qty(months.get(k)) > 0), None)
    if first is None:
        return None
    own = span[first:]
    if len(own) < int(ss.get("min_months", 12)):
        return None
    # 1.18.0 Ф8: індекс — за останніми повними 12 × k місяцями власної історії (k = кількість повних років);
    # неповний рік на початку відкидається, інакше при 13–23 міс. одні календарні місяці входили двічі, інші раз
    k_years = len(own) // 12
    if k_years >= 1:
        own = own[len(own) - 12 * k_years:]
    vals = [month_qty(months.get(k)) for k in own]
    mean = sum(vals) / len(vals)
    if mean <= 0:
        return None
    by_m = {}
    for k, v in zip(own, vals):
        by_m.setdefault(k[1], []).append(v)
    lo, hi = float(ss.get("min_index", 0.2)), float(ss.get("max_index", 3.0))
    return {m: min(hi, max(lo, (sum(v) / len(v)) / mean)) for m, v in by_m.items()}


def _median(vals):
    s = sorted(vals)
    n = len(s)
    if not n:
        return None
    return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2


class Demand:
    """Прогноз списання для одного запуску: однакові параметри для всіх кодів (effective settings)."""

    def __init__(self, settings, today, month_keys):
        pf = settings.get("purchase_forecast", {})
        self.settings = settings
        self.today = today
        self.today_ym = (today.year, today.month)
        self.names = settings.get("month_names") or [str(i) for i in range(1, 13)]
        # історія — лише повні місяці перед місяцем звіту
        self.span = [k for k in (month_keys or []) if k < self.today_ym]
        self.span_set = set(self.span)
        self.n_avg = max(1, int(pf.get("avg_months", 3)))
        self.avg_keys = [add_months(self.today_ym, -k) for k in range(self.n_avg, 0, -1)]
        method = pf.get("method", "avg")
        self.requested = method if method in METHODS else "avg"
        fb = pf.get("fallback", "avg")
        self.fallback = fb if fb in METHODS and fb not in LY_METHODS else "avg"
        self.window = max(0, int(pf.get("season_window", 1))) if self.requested == "ly_season" else 0
        weights = pf.get("season_weights")
        n_w = 2 * self.window + 1
        self.weights_note = ""
        if self.window == 0:
            self.weights = [1.0]
        elif isinstance(weights, (list, tuple)) and len(weights) == n_w and all(
                isinstance(x, (int, float)) and x >= 0 for x in weights) and sum(weights) > 0:
            self.weights = [float(x) for x in weights]
        else:
            # ваги не задано або не під це вікно — трикутні: центр найважчий, краї легші (±1 → 1/2/1)
            self.weights = [float(self.window + 1 - abs(d)) for d in range(-self.window, self.window + 1)]
            if weights:
                self.weights_note = (_L("season_weights не відповідає вікну ±{self_window} — використано ваги ", self_window=self.window)
                                     + " / ".join(f"{w:g}" for w in self.weights))
        ly_years = pf.get("ly_years", "auto")
        need_two = 24 + self.window + 1
        if ly_years == "auto":
            self.years = 2 if len(self.span) >= need_two else 1
        else:
            self.years = 2 if int(ly_years or 1) >= 2 and len(self.span) >= need_two else 1
        self.years_note = (_L("історія {p1} міс. — використано {self_years} {p2} (для двох потрібно ≥ {need_two} міс.)", p1=len(self.span), self_years=self.years, p2=_L("рік") if self.years == 1 else _L("роки"), need_two=need_two))
        tr = pf.get("trend") or {}
        self.trend_on = bool(tr.get("enabled", True))
        self.trend_n = max(1, int(tr.get("months", 3)))
        self.trend_lo, self.trend_hi = float(tr.get("min", 0.5)), float(tr.get("max", 2.0))
        self.trend_need = 12 + self.trend_n
        self.trend_active = self.trend_on and len(self.span) >= self.trend_need
        oc = pf.get("outlier_cap") or {}
        self.cap_on = bool(oc.get("enabled", False))
        self.cap_factor = float(oc.get("factor", 3))
        self.min_history = max(13, int(pf.get("min_history_months", 13)))
        self.short = self.requested in LY_METHODS and len(self.span) < self.min_history
        self.method = self.fallback if self.short else self.requested
        self.stats = {"codes": 0, "fallback": {}, "capped": 0, "months_fallback": 0}

    # ----------------------------------------------------------------- підписи
    def label(self, ym):
        return _i18n.month_label(self.names, ym[0], ym[1])

    def base_label(self, target, years_used):
        centers = [add_months(target, -12 * y) for y in years_used]
        txt = " + ".join(self.label(c) for c in centers)
        return txt + (f" ±{self.window}" if self.window else "")

    # ----------------------------------------------------------------- avg (1.16.0)
    def _avg_parts(self, it):
        months = it.get("months") or {}
        idx = seasonal_index(it, self.span, self.settings)
        if idx:
            base = sum(month_qty(months.get(k)) / (idx.get(k[1]) or 1) for k in self.avg_keys) / self.n_avg
        else:
            base = sum(month_qty(months.get(k)) for k in self.avg_keys) / self.n_avg
        avg = sum(month_qty(months.get(k)) for k in self.avg_keys) / self.n_avg
        return base, avg, idx

    # ----------------------------------------------------------------- ly
    def _cap(self, it):
        if not self.cap_on:
            return None
        months = it.get("months") or {}
        nz = [month_qty(months.get(k)) for k in self.span[-12:] if month_qty(months.get(k)) > 0]
        med = _median(nz)
        return med * self.cap_factor if med else None

    def _trend(self, it):
        if not self.trend_active:
            return 1.0, False
        months = it.get("months") or {}
        recent = self.span[-self.trend_n:]
        # 1.18.0 Ф8: знаменник — середнє тих самих місяців за тими роками, що й база (self.years: 1 або 2), щоб
        # тренд і база були з одного рівня; року, місяців якого немає в історії, у знаменнику немає
        ys = [y for y in range(1, self.years + 1) if all(add_months(k, -12 * y) in self.span_set for k in recent)]
        if 1 not in ys:
            return 1.0, False
        s_r = sum(month_qty(months.get(k)) for k in recent)
        s_l = sum(sum(month_qty(months.get(add_months(k, -12 * y))) for k in recent) for y in ys) / len(ys)
        if s_l <= 0:
            return 1.0, False
        return min(self.trend_hi, max(self.trend_lo, s_r / s_l)), True

    def _ly_value(self, it, target, cap):
        """-> (значення минулого року | None, використані роки, чи обмежено разовий тираж)."""
        months = it.get("months") or {}
        vals, used, capped = [], [], []
        for y in range(1, self.years + 1):
            center = add_months(target, -12 * y)
            if center not in self.span_set:
                continue
            acc = wsum = 0.0
            for d, w in zip(range(-self.window, self.window + 1), self.weights):
                k = add_months(center, d)
                if k not in self.span_set:
                    continue
                v = month_qty(months.get(k))
                if cap is not None and v > cap:
                    capped.append((k, v, cap))
                    v = cap
                acc += w * v
                wsum += w
            if wsum > 0:
                vals.append(acc / wsum)
                used.append(y)
        if not vals:
            return None, [], []
        return sum(vals) / len(vals), used, capped

    def _code_fallback(self, it, avg):
        """Причина перевести код на запасний метод або None."""
        if avg <= 0:
            return None
        months = it.get("months") or {}
        first = next((k for k in self.span if month_qty(months.get(k)) > 0), None)
        if first is not None and len(self.span) >= 12 and first > self.span[-12]:
            return "new_code"
        return None

    # ----------------------------------------------------------------- публічне
    def series(self, it, keys):
        """Прогноз списання по місяцях keys для позиції it.

        -> {"months": [{"month", "kg", "method", "base", "ly_kg", "trend", "capped", "fallback"}],
            "method": фактичний метод коду, "fallback": причина | None, "base": база avg, "avg": середнє,
            "idx": індекс C6 | None, "trend": коефіцієнт | None}
        """
        base, avg, idx = self._avg_parts(it)
        self.stats["codes"] += 1

        def avg_row(ym, reason=None, plain=False):
            # plain — середнє без C6: для нового коду / коду без бази минулого року індекс C6 рахує місяці
            # до початку списань як «сезонний спад» і занижує прогноз (дефект C6 1.16.0, див. CURRENT_STATE)
            kg = avg if plain else base * (idx.get(ym[1], 1) if idx else 1)
            return {"month": ym, "kg": kg, "method": "avg",
                    "base": _L("середнє: ") + ", ".join(self.label(k) for k in self.avg_keys)
                            + (_L(" (без сезонності C6)") if plain and idx else ""), "ly_kg": None,
                    "trend": None, "capped": False, "fallback": reason}

        out = {"base": base, "avg": avg, "idx": idx, "trend": None, "method": self.method,
               "fallback": "short_history" if self.short else None}
        if self.method == "avg":
            out["months"] = [avg_row(ym, out["fallback"]) for ym in keys]
            if out["fallback"]:
                self._count(out["fallback"])
            return out
        reason = self._code_fallback(it, avg)
        cap = self._cap(it)
        trend, has_trend = self._trend(it)
        rows, any_ly = [], False
        for ym in keys:
            ly, used, capped = self._ly_value(it, ym, cap)
            if ly is None:
                rows.append(avg_row(ym, "no_ly_month"))
                continue
            if ly > 0:
                any_ly = True
            rows.append({"month": ym, "kg": ly * trend, "method": self.method, "base": self.base_label(ym, used),
                         "ly_kg": ly, "trend": trend if has_trend else None, "capped": bool(capped),
                         "capped_info": capped, "fallback": None})
        if reason is None and not any_ly and avg > 0:
            reason = "ly_zero"
        if reason:
            out.update(method="avg", fallback=reason, idx=None, base=avg,
                       months=[avg_row(ym, reason, plain=True) for ym in keys])
            self._count(reason)
            return out
        n_fb = sum(1 for r in rows if r["fallback"])
        self.stats["months_fallback"] += n_fb
        self.stats["capped"] += 1 if any(r["capped"] for r in rows) else 0
        out.update(months=rows, trend=trend if has_trend else None)
        return out

    def _count(self, reason):
        self.stats["fallback"][reason] = self.stats["fallback"].get(reason, 0) + 1

    def summary(self):
        """Параметри методу для листа прогнозу й «Умови_обробки» (згенеровано з тих самих налаштувань)."""
        s = {"requested": self.requested, "method": self.method, "title": METHOD_TITLES[self.method],
             "history": len(self.span), "min_history": self.min_history, "short": self.short,
             "fallback": self.fallback, "stats": dict(self.stats, fallback=dict(self.stats["fallback"]))}
        if self.requested in LY_METHODS:
            s.update(window=self.window, weights=list(self.weights), years=self.years, years_note=self.years_note,
                     trend_on=self.trend_on, trend_active=self.trend_active, trend_months=self.trend_n,
                     trend_bounds=(self.trend_lo, self.trend_hi), trend_need=self.trend_need,
                     cap_on=self.cap_on, cap_factor=self.cap_factor, weights_note=self.weights_note)
        return s

    def describe(self):
        """Один рядок людською мовою."""
        s = self.summary()
        if self.requested == "avg":
            return (_L("{p1} ({self_n_avg} міс.; сезонність C6 — якщо власна історія коду ≥ 12 міс., індекс "
            "за останніми 12 × k повними місяцями)", p1=METHOD_TITLES['avg'], self_n_avg=self.n_avg))
        if s["short"]:
            return (_L("обрано «{p1}», але історія {p2} міс. < {p3} — для всіх кодів використано «{p4}»", p1=METHOD_TITLES[self.requested], p2=s['history'], p3=s['min_history'], p4=METHOD_TITLES[self.fallback]))
        parts = [METHOD_TITLES[self.requested]]
        if self.window:
            parts.append(_L("вікно ±{self_window}, ваги {p1}", self_window=self.window, p1=' / '.join(f'{w:g}' for w in self.weights)))
        parts.append(self.years_note)
        if self.trend_on:
            parts.append(_L("тренд {self_trend_n} міс. проти {p1} у межах {self_trend_lo:g}–{self_trend_hi:g}", self_trend_n=self.trend_n, p1=_L("минулого року") if self.years == 1 else _L("середнього двох минулих років"), self_trend_lo=self.trend_lo, self_trend_hi=self.trend_hi)
                         if self.trend_active else
                         _L("тренд не застосовано: історія {p1} міс. < {self_trend_need}", p1=len(self.span), self_trend_need=self.trend_need))
        else:
            parts.append(_L("тренд вимкнено"))
        parts.append(_L("обмеження разових тиражів: {self_cap_factor:g} × медіана", self_cap_factor=self.cap_factor) if self.cap_on
                     else _L("обмеження разових тиражів вимкнено"))
        fb = sum(self.stats["fallback"].values())
        if fb:
            parts.append(_L("на запасному методі «{p1}»: {fb} код(ів)", p1=METHOD_TITLES[self.fallback], fb=fb))
        return "; ".join(parts)


# ----------------------------------------------------------------- етап 3: дні запасу прогнозом уперед
STOCK_DAYS_BASES = ("forecast", "history")
SAFETY_BASES = ("avg", "forecast")


def horizon_keys(today, settings):
    """Місяці горизонту прогнозу: поточний (неповний) + наступні (як у forecast.build)."""
    h = max(1, int(settings.get("purchase_forecast", {}).get("horizon_months", 6)))
    return [add_months((today.year, today.month), k) for k in range(h)]


def horizon_days(today, keys):
    """Скільки днів від сьогодні (включно) до кінця горизонту."""
    last = keys[-1]
    return sum(calendar.monthrange(*ym)[1] for ym in keys) - today.day + 1 if keys else 0


def batch_arrivals(it):
    """1.18.0 Ф4: надходження відкритих партій коду за місяцем приходу {(рік, місяць): кг} — SSOT для «Прогнозу
    закупівель» (forecast.prep) і «Запасу вистачить, днів». Дата приходу партії — zayavky._arrival (не раніше дати
    звіту); партії без кількості або дати приходу не враховуються."""
    out = {}
    for b in it.get("batches") or []:
        q = b.get("qty")
        if not isinstance(q, (int, float)) or isinstance(q, bool) or q <= 0 or not b.get("arrival"):
            continue
        key = (b["arrival"].year, b["arrival"].month)
        out[key] = out.get(key, 0) + q
    return out


def forward_days(total, series, today, keys, arrivals=None):
    """На скільки днів вистачить запасу при помісячному прогнозі списання series (кг/міс) уперед від today.

    total — запас на початок (1.18.0 Ф4: залишок на складі); arrivals — {(рік, місяць): кг} відкритих партій:
    додаються на початку місяця приходу, як у «Графіку запасу» (рекомендовані заявки НЕ враховуються). Без arrivals —
    як 1.17.1 (total = «Всього»). Поточний місяць — з сьогоднішнього дня; усередині місяця списання рівномірне.
    -> (днів, за_горизонтом). Запасу вистачає довше за горизонт (або прогноз = 0) — (днів горизонту, True).
    Запас на початок місяця ≤ 0 — дні до цього місяця (у поточному — 0).
    """
    arrivals = arrivals or {}
    left = float(total or 0) + sum(q for k, q in arrivals.items() if keys and k < keys[0])
    days = 0.0
    for i, ym in enumerate(keys):
        dim = calendar.monthrange(*ym)[1]
        nd = dim - today.day + 1 if i == 0 else dim
        left += arrivals.get(ym, 0)
        if left <= 0:
            return int(round(days)), False
        rate = (series[i] if i < len(series) else 0) / dim
        cons = rate * nd
        if rate > 0 and cons >= left:
            return int(round(days + left / rate)), False
        left -= cons
        days += nd
    return int(days), True


def safety_level(series, i, safety_months, basis):
    """Страховий запас на кінець місяця i горизонту.

    avg (як у 1.16.0): safety_months × прогноз цього ж місяця.
    forecast: прогноз на safety_months наступних місяців (місяць потреби й далі; за горизонтом — останній місяць).
    """
    if basis != "forecast":
        return safety_months * series[i]
    out, left, j = 0.0, float(safety_months), i + 1
    while left > 1e-9:
        v = series[j] if j < len(series) else series[-1]
        part = min(1.0, left)
        out += v * part
        left -= part
        j += 1
    return out


def code_map(items, settings, today, month_keys):
    """Прогноз списання по кожному коду (ключ — str(code)) на місяці горизонту — для днів запасу, статусу,
    приховування рядків. Той самий Demand і ті самі effective settings, що й у forecast.build (SSOT)."""
    model = Demand(settings, today, month_keys)
    keys = horizon_keys(today, settings)
    out = {}
    for it in items:
        ser = model.series(it, keys)
        arr = batch_arrivals(it)
        out[str(it.get("code"))] = {"series": [m["kg"] for m in ser["months"]], "method": ser["method"],
                                    "arrivals": arr,
                                    "later": sum(q for k, q in arr.items() if keys and k > keys[-1])}
    return {"keys": keys, "codes": out, "horizon_days": horizon_days(today, keys)}


# ----------------------------------------------------------------- етап 4: опис методу (SSOT для листа й «Умови_обробки»)
BASIS_TEXT = lazy({"stock_days_basis": {"forecast": "прогнозом уперед по місяцях", "history": "Всього / середнє (як 1.16)"},
              "safety_basis": {"avg": "прогноз того самого місяця (як 1.16)",
                               "forecast": "прогноз наступних місяців (місяць потреби й далі)"}}, "report")


def method_label(method, fallback=None):
    """«Метод (факт.)» для рядка: назва методу і, якщо запасний, — чому."""
    t = METHOD_TITLES.get(method, method)
    return _L("{t} (запасний: {p1})", t=t, p1=REASONS.get(fallback, fallback)) if fallback else t


def describe_rows(summary, settings):
    """Параметри методу прогнозу рядками (назва, значення). Те саме для листа «Прогноз закупівель» і «Умови_обробки».
    summary — Demand.summary() того самого запуску; settings — ті самі effective settings."""
    pf = settings.get("purchase_forecast", {})
    req, act = summary["requested"], summary["method"]
    rows = [(_L("Метод прогнозу (обрано)"), METHOD_TITLES[req])]
    if summary["short"]:
        rows.append((_L("Метод прогнозу (фактично)"),
                     _L("{p1} для всіх кодів: історія {p2} міс. < {p3} (потрібно для методів минулого року)", p1=METHOD_TITLES[act], p2=summary['history'], p3=summary['min_history'])))
    else:
        rows.append((_L("Метод прогнозу (фактично)"), METHOD_TITLES[act] + _L("; історія списань {p1} міс.", p1=summary['history'])))
    if req in LY_METHODS and not summary["short"]:
        if req == "ly_season":
            rows.append((_L("Вікно сезону"), _L("±{p1} міс., ваги ", p1=summary['window'])
                         + " / ".join(f"{w:g}" for w in summary["weights"])
                         + (f" ({summary['weights_note']})" if summary.get("weights_note") else "")))
        rows.append((_L("Роки минулого року (фактично)"), summary["years_note"]))
        lo, hi = summary["trend_bounds"]
        if not summary["trend_on"]:
            tr = _L("вимкнено")
        elif summary["trend_active"]:
            tr = (_L("{p1} міс. проти тих самих місяців ", p1=summary['trend_months'])
                  + (_L("минулого року") if summary["years"] == 1 else _L("середнього двох минулих років"))
                  + _L(" (як база), межі {lo:g}–{hi:g}", lo=lo, hi=hi))
        else:
            tr = _L("не застосовано: історія {p1} міс. < {p2} (межі {lo:g}–{hi:g})", p1=summary['history'], p2=summary['trend_need'], lo=lo, hi=hi)
        rows.append((_L("Коефіцієнт тренду"), tr))
        st = summary["stats"]
        rows.append((_L("Обмеження разових тиражів"),
                     (_L("{p1:g} × медіана ненульових місяців коду за 12 міс.; спрацювало для {p2} код(ів)", p1=summary['cap_factor'], p2=st['capped'])) if summary["cap_on"] else _L("вимкнено")))
    fb = summary["stats"]["fallback"]
    n_fb = sum(fb.values())
    rows.append((_L("Кодів на запасному методі"),
                 (f"{n_fb}: " + "; ".join(f"{REASONS.get(k, k)} — {v}" for k, v in sorted(fb.items()))
                  + _L(" (запасний метод — {p1})", p1=METHOD_TITLES[summary['fallback']])) if n_fb else "0"))
    if summary["stats"].get("months_fallback"):
        rows.append((_L("Місяців без бази минулого року"), _L("{p1} (прогноз — середнє)", p1=summary['stats']['months_fallback'])))
    lv = summary.get("level") or {}
    if lv.get("mode") == "spec":
        rows.append((_L("Рівень прогнозу"),
                     _L("специфікація «товщина × ширина»: груп {p1} ({p2} кодів) — попит і запас сумою, "
            "заявка ділиться за часткою списання за 12 міс. (без списань — порівну); окремо: без "
            "розпізнаної специфікації {p3}, єдиний код специфікації {p4}", p1=lv.get('groups', 0), p2=lv.get('codes_in_groups', 0), p3=lv.get('no_spec', 0), p4=lv.get('single', 0))))
    else:
        rows.append((_L("Рівень прогнозу"), _L("кожен код окремо")))
    rows.append((_L("Заявка покриває"), _L("{p1} міс. від приходу (запізнілі місяці з тим самим приходом — в одній заявці)", p1=int(pf.get('review_months', 2)))))
    rows.append((_L("Основа страхового запасу"), _L("{p1:g} міс. × ", p1=float(pf.get('safety_months', 1)))
                 + BASIS_TEXT["safety_basis"].get(pf.get("safety_basis", "avg"), "")))
    rows.append((_L("Основа «Запасу вистачить, днів»"),
                 BASIS_TEXT["stock_days_basis"].get(pf.get("stock_days_basis", "forecast"), "")))
    return rows


def code_issues(traj, summary):
    """Проблеми прогнозу по кодах -> [(kind, code, text)]. traj — forecast.build()["traj"]."""
    out = []
    if summary["short"]:
        out.append(("ForecastShortHistory", "",
                    _L("обрано «{p1}», а історія списань {p2} міс. < {p3} — для всіх кодів використано «{p4}»", p1=METHOD_TITLES[summary['requested']], p2=summary['history'], p3=summary['min_history'], p4=METHOD_TITLES[summary['fallback']])))
        return out
    flat = []
    for t in traj.values():
        flat.extend(t["members"] if t.get("members") else [t])
    for t in flat:
        code = t.get("code")
        if t.get("fallback") and t["fallback"] != "short_history":
            out.append(("ForecastFallback", code,
                        _L("«{p1}»: {p2} — прогноз за методом «{p3}» замість «{p4}»", p1=t.get('name'), p2=REASONS.get(t['fallback'], t['fallback']), p3=METHOD_TITLES[summary['fallback']], p4=METHOD_TITLES[summary['requested']])))
        nly = t.get("no_ly_months") or []
        if nly:
            out.append(("ForecastFallback", code,
                        _L("«{p1}»: для {p2} місяця минулого року немає в історії — прогноз цих місяців за середнім", p1=t.get('name'), p2=', '.join(nly))))
        for (ym, orig, cap) in t.get("capped") or []:
            out.append(("ForecastOutlierCapped", code,
                        _L("«{p1}»: списання {ym} — {orig:,.0f} @@UNIT@@, у прогноз узято {cap:,.0f} @@UNIT@@ (межа {p2:g} "
            "× звичайний місяць)", p1=t.get('name'), ym=ym, orig=orig, cap=cap, p2=summary.get('cap_factor', 0)).replace(*_i18n.thousands_sep())))
    return out


# ----------------------------------------------------------------- етап 6: перевірка точності методів (WAPE)
NO_SPEC = "(без специфікації)"


def backtest_need(settings):
    """Скільки повних місяців історії потрібно: мінімум для методів минулого року + місяці перевірки
    (кожен перевірочний місяць має мати повну історію для «минулого року»). Типово 13 + 3 = 16."""
    pf = settings.get("purchase_forecast", {})
    bt = pf.get("backtest") or {}
    return max(13, int(pf.get("min_history_months", 13))) + max(1, int(bt.get("months", 3)))


def wape(abs_err, actual):
    """WAPE = Σ|факт − прогноз| ÷ Σ факт; Σ факт = 0 — не визначено (None)."""
    return abs_err / actual if actual > 0 else None


def backtest(items, settings, today, month_keys, spec_of=None, is_kg=None):
    """Для останніх backtest.months повних місяців кожен метод прогнозує місяць T так, ніби прогноз складали
    напередодні (історія — лише місяці до T, ті самі effective settings, змінено тільки method), і прогноз
    порівнюється з фактом T. Рівень — як у прогнозі закупівель: level=spec — помилка суми специфікації за місяць,
    інакше — кожного коду. Метод автоматично не перемикається.
    -> {"status": "ok" | "short" | "off", "text", "targets", "methods": {m: {"wape", "actual", "abs"}},
        "best", "current", "specs": [{"spec", "codes", "actual", "wape": {m: x}, "best"}], ...}"""
    import copy
    import datetime as dt
    pf = settings.get("purchase_forecast", {})
    bt = pf.get("backtest") or {}
    n = max(1, int(bt.get("months", 3)))
    need = backtest_need(settings)
    today_ym = (today.year, today.month)
    span = [k for k in (month_keys or []) if k < today_ym]
    current = pf.get("method", "avg") if pf.get("method", "avg") in METHODS else "avg"
    level = pf.get("level", "code")
    res = {"status": "ok", "months": n, "need": need, "history": len(span), "current": current, "level": level,
           "targets": [], "methods": {}, "best": None, "specs": [], "text": ""}
    if not bt.get("enabled", True):
        res.update(status="off", text=_L("вимкнено (settings.json → purchase_forecast.backtest.enabled)"))
        return res
    if len(span) < need:
        res.update(status="short", text=_L("недостатньо історії (потрібно ≥{need} міс.; є {p1} міс.)", need=need, p1=len(span)))
        return res
    targets = span[-n:]
    res["targets"] = targets
    spec_of = spec_of or (lambda it: None)
    is_kg = is_kg or (lambda it: True)
    # групи — як у forecast.build: level=spec — коди однієї специфікації (кг) разом, інакше кожен код окремо
    groups, order = {}, []
    for it in items:
        sp = spec_of(it)
        key = ("spec", sp) if level == "spec" and sp and is_kg(it) else ("code", str(it.get("code")))
        if key not in groups:
            groups[key] = {"spec": sp or NO_SPEC, "items": []}
            order.append(key)
        groups[key]["items"].append(it)
    acc = {m: {"abs": 0.0, "actual": 0.0} for m in METHODS}
    by_spec = {}
    for m in METHODS:
        s = copy.deepcopy(settings)
        s["purchase_forecast"]["method"] = m
        for t in targets:
            model = Demand(s, dt.date(t[0], t[1], 1), [k for k in month_keys if k < t])
            for key in order:
                g = groups[key]
                fact = sum(month_qty((it.get("months") or {}).get(t)) for it in g["items"])
                if key[0] == "spec":
                    fc = sum(model.series(it, [t])["months"][0]["kg"] for it in g["items"])
                    err = abs(fact - fc)
                else:
                    it = g["items"][0]
                    err = abs(fact - model.series(it, [t])["months"][0]["kg"])
                acc[m]["abs"] += err
                acc[m]["actual"] += fact
                sp = by_spec.setdefault(g["spec"], {"codes": set(), "actual": 0.0,
                                                    "abs": {mm: 0.0 for mm in METHODS}})
                sp["codes"].update(str(it.get("code")) for it in g["items"])
                sp["abs"][m] += err
                if m == METHODS[0]:
                    sp["actual"] += fact
    rank = lambda m, w: (w is None, w if w is not None else 0, m != current, METHODS.index(m))
    for m in METHODS:
        res["methods"][m] = {"wape": wape(acc[m]["abs"], acc[m]["actual"]), "actual": acc[m]["actual"],
                             "abs": acc[m]["abs"]}
    ok = [m for m in METHODS if res["methods"][m]["wape"] is not None]
    res["best"] = min(ok, key=lambda m: rank(m, res["methods"][m]["wape"])) if ok else None
    if not ok:
        res["text"] = _L("фактичного списання в місяцях перевірки немає — WAPE не визначено")
    for name in sorted(by_spec, key=lambda x: (x == NO_SPEC, x)):
        sp = by_spec[name]
        w = {m: wape(sp["abs"][m], sp["actual"]) for m in METHODS}
        okm = [m for m in METHODS if w[m] is not None]
        res["specs"].append({"spec": name, "codes": len(sp["codes"]), "actual": sp["actual"], "wape": w,
                             "best": min(okm, key=lambda m: rank(m, w[m])) if okm else None})
    return res


def pct(x):
    return "—" if x is None else f"{x * 100:.1f} %"


def backtest_rows(bt, names):
    """Підсумок перевірки точності рядками (назва, значення) — для «Умови_обробки» і листа прогнозу (SSOT)."""
    if not bt:
        return []
    if bt["status"] != "ok":
        return [(_L("Точність методів (WAPE)"), bt["text"])]
    lab = lambda ym: _i18n.month_label(names, ym[0], ym[1])
    rows = [(_L("Точність методів: місяці перевірки"),
             ", ".join(lab(t) for t in bt["targets"]) + _L(" — кожен місяць спрогнозовано так, ніби прогноз складали напередодні (історія лише "
            "до попереднього місяця); рівень — ")
             + (_L("специфікація (сума кодів)") if bt["level"] == "spec" else _L("код")))]
    rows.append((_L("Точність методів: WAPE загалом"),
                 "; ".join(f"{METHOD_TITLES[m]} — {pct(bt['methods'][m]['wape'])}" for m in METHODS)))
    if bt["best"]:
        cur = bt["current"]
        rows.append((_L("Точність методів: рекомендація"),
                     f"«{METHOD_TITLES[bt['best']]}» (WAPE {pct(bt['methods'][bt['best']]['wape'])})"
                     + ("" if bt["best"] == cur else
                        _L("; зараз обрано «{p1}» ({p2})", p1=METHOD_TITLES[cur], p2=pct(bt['methods'][cur]['wape'])))
                     + _L(". Метод автоматично не змінюється — «Налаштування» → «Метод прогнозу».")))
    elif bt.get("text"):
        rows.append((_L("Точність методів: рекомендація"), bt["text"]))
    return rows
