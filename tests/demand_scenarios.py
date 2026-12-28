"""СИНТЕТИЧНІ сценарії для перевірки прогнозу списання (engine/demand.py) і регресії forecast.build.

Вигадані коди 93xxx, назви й кількості. Корпоративних даних немає.
"""
import copy
import datetime as dt

from foilcast.engine.settings import DEFAULTS

TODAY = dt.date(2026, 11, 13)
G = "Материалы - Папір - Фольга - Фольга закупівельна - Тест"


def month_range(start, end):
    """[(y, m), ...] від start до end включно."""
    out, (y, m) = [], start
    while (y, m) <= end:
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def item(code, months, stock=0.0, name=None, batches=None):
    return {"code": code, "name": name or f"Фольга 20 AL 650 мм тест {code}", "group": G, "unit": "кг",
            "ost_qty": stock, "months": dict(months), "batches": list(batches or [])}


def settings(**pf):
    s = copy.deepcopy(DEFAULTS)
    s["purchase_forecast"].update(pf)
    return s


def history(start, end, base=400, peaks=None, zero_before=None):
    """Рівне списання base; peaks — {календарний місяць: кількість}; zero_before — код почали списувати пізніше."""
    out = {}
    for ym in month_range(start, end):
        v = (peaks or {}).get(ym[1], base)
        if zero_before and ym < zero_before:
            v = 0
        if v:
            out[ym] = v
    return out


def scenarios():
    """name -> (items, settings, today, month_keys). Settings — типові (як у 1.16.0)."""
    sc = {}
    keys3 = month_range((2026, 8), (2026, 10))
    sc["short_3m"] = ([item(93001, {(2026, 8): 300, (2026, 9): 300, (2026, 10): 300}, stock=100),
                       item(93002, {(2026, 9): 50, (2026, 10): 70}, stock=5000)], settings(), TODAY, keys3)
    keys14 = month_range((2025, 9), (2026, 10))
    sc["season_14m"] = ([item(93003, history((2025, 9), (2026, 10), 400, {12: 800}), stock=100),
                         item(93004, history((2025, 9), (2026, 10), 200), stock=3000)], settings(), TODAY, keys14)
    keys26 = month_range((2024, 9), (2026, 10))
    sc["season_26m"] = ([item(93005, history((2024, 9), (2026, 10), 300, {12: 900, 1: 600}), stock=200),
                         item(93006, history((2024, 9), (2026, 10), 500, zero_before=(2026, 6)), stock=0)],
                        settings(), TODAY, keys26)
    return sc


def strip(fc):
    """Порівнюваний зріз результату forecast.build (дати → ISO, float → 6 знаків)."""
    def norm(v):
        if isinstance(v, (dt.date, dt.datetime)):
            return v.isoformat()
        if isinstance(v, float):
            return round(v, 6)
        if isinstance(v, (list, tuple)):
            return [norm(x) for x in v]
        if isinstance(v, dict):
            return {str(k): norm(x) for k, x in sorted(v.items())}
        return v
    rows = [{k: r[k] for k in ("code", "avg", "stock", "incoming", "month", "level_before", "need_date", "order_date",
                               "arrival", "qty", "late", "seasonal", "p")} for r in fc["rows"]]
    traj = {c: {"avg": t["avg"], "rows": t["rows"], "deficit": t["deficit"]} for c, t in fc["traj"].items()}
    return norm({"rows": rows, "traj": traj, "avg_months": fc["avg_months"], "horizon": fc["horizon"],
                 "seasonality": fc["seasonality"]})
