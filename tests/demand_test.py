"""Етап 1 (1.17.0): engine/demand.py і його використання в forecast.build. СИНТЕТИЧНІ дані.

Запуск: python tests/demand_test.py
"""
import calendar
import datetime as dt
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SETTINGS_FULL = os.path.join(ROOT, "tests", "fixtures", "settings_full.json")     # 6.0: повний зліпок налаштувань для перевірок (settings.json пакета — мінімальний)
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

from foilcast.engine import demand, forecast  # noqa: E402
from foilcast.engine.settings import load_effective  # noqa: E402
from tests import demand_scenarios as ds  # noqa: E402

RESULTS = []


def check(name, cond, info=""):
    RESULTS.append((name, bool(cond)))
    print(("PASS " if cond else "FAIL ") + name + (f" — {info}" if info and not cond else ""))


def near(a, b, eps=1e-6):
    return a is not None and b is not None and abs(a - b) <= eps


def by_month(ser):
    return {m["month"]: m for m in ser["months"]}


def build(items, s, today, mk):
    return forecast.build(items, s, today, s["month_names"], [], {}, mk)


def main():
    sc = ds.scenarios()
    today = ds.TODAY
    H6 = [demand.add_months((2026, 11), k) for k in range(6)]

    # 1. Регресія: типові налаштування (method=avg) == 1.16.0
    with open(os.path.join(ROOT, "tests", "fixtures", "forecast_baseline_1.16.0.json"), encoding="utf-8") as fh:
        base = json.load(fh)
    PHYS = ("start", "new", "end_with")   # 1.18.0 Ф2: фізичний запас — рекомендоване в місяці приходу

    def mask_phys(d):
        """Регресія з 1.16.0 без фізичних полів траєкторії (змінені у Ф2 задумано; рядки рекомендацій — без змін)."""
        d = json.loads(json.dumps(d, ensure_ascii=False))
        for t in d["traj"].values():
            for r_ in t["rows"]:
                for k in PHYS:
                    r_.pop(k, None)
        return d

    for name, (items, s, td, mk) in sc.items():
        # 1.18.0 Ф3: регресія з 1.16.0 — при review_months = 1 вчасні заявки ті самі (±1 кг округлення після
        # об'єднання запізнілих), запізнілі заявки одного приходу — одна заявка на ту саму сумарну кількість
        s1 = json.loads(json.dumps(s))
        s1["purchase_forecast"]["review_months"] = 1
        got_full = json.loads(json.dumps(ds.strip(build(items, s1, td, mk)), ensure_ascii=False))
        b_rows = [r_ for r_ in base[name]["rows"] if r_["code"] != 93006]
        g_rows = [r_ for r_ in got_full["rows"] if r_["code"] != 93006]
        key = lambda r_: (r_["code"], r_["month"], r_["need_date"], r_["order_date"], r_["arrival"])
        bt = sorted((r_ for r_ in b_rows if not r_["late"]), key=key)
        gt = sorted((r_ for r_ in g_rows if not r_["late"]), key=key)
        check(f"Ф3: {name}, review_months=1 — вчасні заявки ті самі (місяць, дати; кількість і запас ±1 кг)",
              [key(x) for x in bt] == [key(x) for x in gt]
              and all(abs(x["qty"] - y["qty"]) <= 1 and abs(x["level_before"] - y["level_before"]) <= 1
                      for x, y in zip(bt, gt)), str(([key(x) for x in bt], [key(x) for x in gt])))
        codes_l = {r_["code"] for r_ in b_rows if r_["late"]}
        ok_l = True
        for c_ in codes_l:
            bl = [r_ for r_ in b_rows if r_["late"] and r_["code"] == c_]
            gl = [r_ for r_ in g_rows if r_["late"] and r_["code"] == c_]
            ok_l &= len(gl) == 1 and abs(gl[0]["qty"] - sum(x["qty"] for x in bl)) <= len(bl)
        check(f"Ф3: {name}, review_months=1 — запізнілі заявки коду (той самий прихід) об'єднано в одну, сума = 1.16.0 "
              f"(±1 кг на кожну об'єднану)", codes_l and ok_l)
        got = mask_phys(got_full)
        base_m = mask_phys(base[name])
        got.pop("rows")
        base_m.pop("rows")
        # 1.18.0 Ф8: C6 за останніми 12 × k міс. змінює лише «avg» траєкторії (база без сезонності, діагностичне
        # поле): помісячний прогноз сезонного коду = база × індекс лишається тим самим (800 у грудні тощо)
        def no_avg(d):
            d = json.loads(json.dumps(d, ensure_ascii=False))
            for t_ in d["traj"].values():
                t_.pop("avg", None)
            return d
        if name != "season_26m":
            check(f"регресія 1.16.0: {name} (method=avg) — траєкторія (списання, страховий, запас без нових), "
                  f"горизонт, сезонність не змінились (крім «avg» бази без сезонності — Ф8)",
                  no_avg(got) == no_avg(base_m))
            if name == "season_14m":
                check("Ф8: season_14m — база 93003 без сезонності: 12 міс. (433,33) замість 14 міс. (428,57)",
                      near(got["traj"]["93003"]["avg"], 433.333333, 1e-3) and near(base_m["traj"]["93003"]["avg"], 428.571429, 1e-3),
                      str(got["traj"]["93003"]["avg"]))
            continue
        # 1.17.0: виправлення C6 змінює лише новий код 93006 (5 власних місяців < 12 — без індексу)
        old = base_m
        check("регресія 1.16.0: season_26m — код 93005 (повна історія): помісячний прогноз без змін; база без "
              "сезонності за 24 міс. (375) замість 26 (369,23) — Ф8",
              no_avg(got)["traj"]["93005"] == no_avg(old)["traj"]["93005"]
              and near(got["traj"]["93005"]["avg"], 375, 1e-3) and near(old["traj"]["93005"]["avg"], 369.230769, 1e-3),
              str(got["traj"]["93005"]["avg"]))
        t6 = got["traj"]["93006"]
        check("C6 виправлено: новий код 93006 — 500 кг/міс (1.16.0 давав 51,3), індекс не застосовано",
              near(t6["avg"], 500) and all(near(r["consumption"], 500, 1e-3) for r in t6["rows"][1:])
              and got["seasonality"]["codes"] == 1 and old["seasonality"]["codes"] == 2,
              str((t6["avg"], got["seasonality"])))

    k14 = ds.month_range((2025, 9), (2026, 10))
    k26 = ds.month_range((2024, 9), (2026, 10))
    peak14 = ds.item(93003, ds.history((2025, 9), (2026, 10), 400, {12: 800}), stock=100)

    # 2. ly_month: той самий місяць минулого року
    m = demand.Demand(ds.settings(method="ly_month"), today, k14)
    r = by_month(m.series(peak14, H6))
    check("ly_month: грудень 2026 = грудень 2025 = 800", near(r[(2026, 12)]["kg"], 800), str(r[(2026, 12)]))
    check("ly_month: січень 2027 = 400", near(r[(2027, 1)]["kg"], 400))
    check("ly_month: історія 14 міс. < 15 — тренд не застосовано (1)", r[(2026, 12)]["trend"] is None
          and not m.trend_active)
    check("ly_month: база «Грудень 2025»", r[(2026, 12)]["base"] == "Грудень 2025", r[(2026, 12)]["base"])

    # 3. ly_season: зважене вікно ±1 (0,25 / 0,5 / 0,25)
    m = demand.Demand(ds.settings(method="ly_season"), today, k14)
    r = by_month(m.series(peak14, H6))
    check("ly_season: грудень = 0,25×400 + 0,5×800 + 0,25×400 = 600", near(r[(2026, 12)]["kg"], 600))
    check("ly_season: листопад = 0,25×400 + 0,5×400 + 0,25×800 = 500", near(r[(2026, 11)]["kg"], 500))
    check("ly_season: база «Грудень 2025 ±1»", r[(2026, 12)]["base"] == "Грудень 2025 ±1")
    m_eq = demand.Demand(ds.settings(method="ly_season", season_weights=[1, 1, 1]), today, k14)
    check("ly_season: рівні ваги [1,1,1] — грудень ≈ 533,33",
          near(by_month(m_eq.series(peak14, H6))[(2026, 12)]["kg"], 1600 / 3))
    m_bad = demand.Demand(ds.settings(method="ly_season", season_weights=[1, 2]), today, k14)
    check("ly_season: ваги не під вікно — трикутні 1/2/1 (= 0,25/0,5/0,25), грудень 600, пояснення",
          m_bad.weights == [1.0, 2.0, 1.0] and "1 / 2 / 1" in m_bad.weights_note
          and near(by_month(m_bad.series(peak14, H6))[(2026, 12)]["kg"], 600))
    m_w2 = demand.Demand(ds.settings(method="ly_season", season_window=2), today, k14)
    check("ly_season: вікно ±2 — трикутні ваги 1/2/3/2/1", m_w2.weights == [1.0, 2.0, 3.0, 2.0, 1.0])

    # 4. ly_years = auto
    check("ly_years auto: 14 міс. — 1 рік", demand.Demand(ds.settings(method="ly_season"), today, k14).years == 1)
    m26 = demand.Demand(ds.settings(method="ly_season"), today, k26)
    p26 = ds.item(93005, ds.history((2024, 9), (2026, 10), 300, {12: 900, 1: 600}))
    r = by_month(m26.series(p26, H6))
    check("ly_years auto: 26 міс. — 2 роки, база «Грудень 2025 + Грудень 2024 ±1»", m26.years == 2
          and r[(2026, 12)]["base"] == "Грудень 2025 + Грудень 2024 ±1", r[(2026, 12)]["base"])
    # обидва роки однакові: 0,25×300 + 0,5×900 + 0,25×600 = 675; тренд = 1 (рівне списання)
    check("ly_years: грудень = середнє двох років = 675", near(r[(2026, 12)]["kg"], 675), str(r[(2026, 12)]))
    check("ly_years: «1» примусово — 1 рік", demand.Demand(ds.settings(method="ly_season", ly_years="1"), today,
                                                           k26).years == 1)
    k25 = ds.month_range((2024, 10), (2026, 10))
    check("ly_years auto: 25 міс. < 26 — 1 рік", demand.Demand(ds.settings(method="ly_season"), today, k25).years == 1)

    # 5. Тренд і межі
    k16 = ds.month_range((2025, 7), (2026, 10))
    grow = ds.item(93010, {**{k: 100 for k in k16}, (2026, 8): 300, (2026, 9): 300, (2026, 10): 300})
    m = demand.Demand(ds.settings(method="ly_month"), today, k16)
    r = by_month(m.series(grow, H6))
    check("тренд: 900 / 300 = 3 → обмежено 2,0; грудень = 100 × 2 = 200",
          m.trend_active and near(r[(2026, 12)]["trend"], 2.0) and near(r[(2026, 12)]["kg"], 200), str(r[(2026, 12)]))
    fall = ds.item(93011, {**{k: 1000 for k in k16}, (2026, 8): 100, (2026, 9): 100, (2026, 10): 100})
    r = by_month(m.series(fall, H6))
    check("тренд: 300 / 3000 = 0,1 → обмежено 0,5", near(r[(2026, 12)]["trend"], 0.5))
    nob = ds.item(93012, {k: 100 for k in k16 if k not in ((2025, 8), (2025, 9), (2025, 10))})
    r = by_month(m.series(nob, H6))
    check("тренд: база минулого року = 0 — тренд не застосовано (1)", r[(2026, 12)]["trend"] is None
          and near(r[(2026, 12)]["kg"], 100))
    m_off = demand.Demand(ds.settings(method="ly_month", trend={"enabled": False}), today, k16)
    check("тренд вимкнено — грудень = 100", near(by_month(m_off.series(grow, H6))[(2026, 12)]["kg"], 100))

    # 6. Новий код → запасний метод, прогноз не нульовий
    newc = ds.item(93006, ds.history((2024, 9), (2026, 10), 500, zero_before=(2026, 6)))
    ser = m26.series(newc, H6)
    check("новий код: запасний метод avg, причина new_code, прогноз 500/міс",
          ser["method"] == "avg" and ser["fallback"] == "new_code" and all(near(x["kg"], 500) for x in ser["months"]),
          str((ser["method"], ser["fallback"], [x["kg"] for x in ser["months"]])))
    check("новий код: лічильник запасного методу", m26.stats["fallback"].get("new_code") == 1)

    # 7. Минулого року в ці місяці списань не було
    lyz = ds.item(93013, {(2025, 9): 50, (2026, 8): 200, (2026, 9): 200, (2026, 10): 200})
    m = demand.Demand(ds.settings(method="ly_season"), today, k14)
    ser = m.series(lyz, H6)
    check("база минулого року = 0 при ненульовому середньому — запасний метод (ly_zero)",
          ser["fallback"] == "ly_zero" and near(ser["months"][1]["kg"], 200), str(ser["fallback"]))

    # 8. Коротка історія — весь звіт на запасному методі
    k3 = ds.month_range((2026, 8), (2026, 10))
    m = demand.Demand(ds.settings(method="ly_season"), today, k3)
    ser = m.series(ds.item(93001, {k: 300 for k in k3}), H6)
    check("історія 3 міс. — для всього звіту avg (short_history), прогноз 300", m.short and ser["method"] == "avg"
          and ser["fallback"] == "short_history" and near(ser["months"][1]["kg"], 300))
    check("історія 3 міс. — опис пояснює заміну методу", "історія 3 міс." in m.describe())

    # 9. Обмеження разового тиражу
    spike = ds.item(93014, {**{k: 400 for k in k14}, (2025, 12): 4000})
    m = demand.Demand(ds.settings(method="ly_month", outlier_cap={"enabled": True, "factor": 3}), today, k14)
    r = by_month(m.series(spike, H6))
    check("outlier_cap: грудень 4000 → 3 × медіана 400 = 1200, позначено", near(r[(2026, 12)]["kg"], 1200)
          and r[(2026, 12)]["capped"] and m.stats["capped"] == 1, str(r[(2026, 12)]))
    m = demand.Demand(ds.settings(method="ly_month"), today, k14)
    check("outlier_cap вимкнено (типово) — грудень 4000", near(by_month(m.series(spike, H6))[(2026, 12)]["kg"], 4000))

    # 10. Горизонт довший за 12 міс. — місяці без бази минулого року на запасному методі
    H14 = [demand.add_months((2026, 11), k) for k in range(14)]
    m = demand.Demand(ds.settings(method="ly_month"), today, k14)
    ser = m.series(peak14, H14)
    tail = ser["months"][-2:]
    check("горизонт 14 міс.: останні місяці (центр = поточний місяць) — no_ly_month, avg",
          all(x["fallback"] == "no_ly_month" and x["method"] == "avg" for x in tail)
          and ser["months"][0]["fallback"] is None, str([(x["month"], x["fallback"]) for x in ser["months"]]))

    # 11. C6 (avg): сезонність не рахується двічі
    items, s, td, mk = sc["season_14m"]
    fc = build(items, s, td, mk)
    dec = next(t for t in fc["traj"]["93003"]["rows"] if t["month"] == "Грудень 2026")
    check("avg + C6: грудень = 800 (база без сезонності 433,33 × індекс 1,846), без подвоєння",
          near(dec["consumption"], 800, 1e-3), str(dec["consumption"]))

    # 11a. C6 рахується від першого ненульового місяця коду
    k26b = ds.month_range((2024, 9), (2026, 10))
    own13 = ds.item(93016, ds.history((2025, 10), (2026, 10), 400, {12: 800}))  # 13 власних місяців
    idx = demand.seasonal_index(own13, k26b, ds.settings())
    check("C6 (Ф8): 13 власних місяців — індекс за останніми 12: середнє 433,33, грудень = 800 / 433,33 ≈ 1,846; "
          "жовтень 2025 (13-й) не входить",
          idx is not None and near(idx[12], 800 / (5200 / 12), 1e-6) and near(idx[10], 400 / (5200 / 12), 1e-6),
          str(idx and idx.get(12)))
    own11 = ds.item(93017, ds.history((2025, 12), (2026, 10), 400))
    check("C6: 11 власних місяців (< 12) — індекс не застосовано",
          demand.seasonal_index(own11, k26b, ds.settings()) is None)
    check("C6: код без списань — індекс None", demand.seasonal_index(ds.item(93018, {}), k26b, ds.settings()) is None)

    # 12. Інтеграція в forecast.build
    s2 = ds.settings(method="ly_season")
    fc = build(items, s2, td, mk)
    dec = next(t for t in fc["traj"]["93003"]["rows"] if t["month"] == "Грудень 2026")
    check("build ly_season: споживання грудня 93003 = 600", near(dec["consumption"], 600, 1e-3), str(dec))
    row = next((x for x in fc["rows"] if x["code"] == 93003), None)
    check("build ly_season: у рядку рекомендації — метод, база, МР, тренд",
          row is not None and row["method"] == "ly_season" and row["base_label"].endswith("±1")
          and row["ly_kg"] is not None and "trend" in row and row["seasonal"] is False, str(row and
                                                                                          {k: row[k] for k in (
                                                                                              "method", "base_label",
                                                                                              "ly_kg")}))
    check("build: підсумок методу в результаті (demand, demand_text)",
          fc["demand"]["method"] == "ly_season" and "сезон минулого року" in fc["demand_text"])
    check("build ly_season: C6 не застосовується (сезонність — з бази минулого року)",
          fc["seasonality"]["codes"] == 0)
    zero_recent = ds.item(93015, {**{k: 300 for k in k14 if k[1] in (12, 1)}})
    fc = build([zero_recent], s2, td, k14)
    check("build ly_season: код без списань за останні 3 міс., але з піком минулої зими — не пропускається",
          "93015" in fc["traj"] and any(t["consumption"] > 0 for t in fc["traj"]["93015"]["rows"]))
    items26, _s, td26, mk26 = sc["season_26m"]
    fc = build(items26, s2, td26, mk26)
    t6 = fc["traj"]["93006"]
    check("build ly_season: новий код 93006 — споживання 500/міс (1.16.0 з C6 давав 51)",
          t6["method"] == "avg" and t6["fallback"] == "new_code" and near(t6["avg"], 500)
          and all(near(t["consumption"], 500, 1e-3) for t in t6["rows"][1:]), str(t6["rows"][:2]))
    fc_avg = build([zero_recent], ds.settings(), td, k14)
    check("build avg: той самий код пропускається, як у 1.16.0", "93015" not in fc_avg["traj"])

    # 13. Налаштування
    eff, warn, _ = load_effective()
    pf = eff["purchase_forecast"]
    check("settings: типово method=avg, вікно 1, ваги 0,25/0,5/0,25, ly_years auto, тренд 3 міс. 0,5–2,0, "
          "cap вимкнено, історія 13", pf["method"] == "avg" and pf["season_window"] == 1
          and pf["season_weights"] == [0.25, 0.5, 0.25] and pf["ly_years"] == "auto"
          and pf["trend"] == {"enabled": True, "months": 3, "min": 0.5, "max": 2.0}
          and pf["outlier_cap"] == {"enabled": False, "factor": 3} and pf["min_history_months"] == 13 and not warn)
    eff, warn, _ = load_effective(SETTINGS_FULL,
                                  {"purchase_forecast": {"method": "magic", "ly_years": "5"}})
    check("settings: невідомі method / ly_years — попередження і типові значення",
          eff["purchase_forecast"]["method"] == "avg" and eff["purchase_forecast"]["ly_years"] == "auto"
          and len(warn) == 2, str(warn))

    # 14. Етап 2: збереження налаштувань методу з вікна (save_user) — у тимчасову копію settings.json
    import shutil
    import tempfile
    from foilcast.engine import settings as S
    tj = os.path.join(tempfile.mkdtemp(prefix="foilcast_dem_"), "settings.json")
    shutil.copy(SETTINGS_FULL, tj)
    S.save_user({("purchase_forecast", "method"): "ly_season", ("purchase_forecast", "ly_years"): "2",
                 ("purchase_forecast", "trend", "enabled"): False, ("purchase_forecast", "trend", "min"): 0.7,
                 ("purchase_forecast", "outlier_cap", "enabled"): True,
                 ("purchase_forecast", "season_window"): 2}, tj)
    e, w, _ = load_effective(tj)
    pf = e["purchase_forecast"]
    check("етап 2: save_user — метод, роки, перемикачі й числа збережено; решта ключів trend/outlier_cap — типові",
          pf["method"] == "ly_season" and pf["ly_years"] == "2" and pf["trend"] == {"enabled": False, "months": 3,
                                                                                   "min": 0.7, "max": 2.0}
          and pf["outlier_cap"] == {"enabled": True, "factor": 3} and pf["season_window"] == 2 and not w, str(pf))
    with open(tj, encoding="utf-8") as fh:
        raw = json.load(fh)["purchase_forecast"]
    check("етап 2: у settings.json записано типи як є (рядок / bool / int / float)",
          raw["method"] == "ly_season" and raw["trend"]["enabled"] is False and raw["season_window"] == 2
          and isinstance(raw["season_window"], int) and raw["trend"]["min"] == 0.7, str(raw))
    for bad, nm in (({("purchase_forecast", "method"): "magic"}, "невідомий метод"),
                    ({("purchase_forecast", "ly_years"): "3"}, "ly_years = 3"),
                    ({("purchase_forecast", "trend", "enabled"): 1}, "перемикач = 1 замість True"),
                    ({("purchase_forecast", "season_window"): 5}, "вікно 5 > 3"),
                    ({("purchase_forecast", "trend", "min"): 1.0, ("purchase_forecast", "trend", "max"): 1.0},
                     "мінімум тренду = максимуму")):
        try:
            S.save_user(bad, tj)
            check(f"етап 2: save_user відхиляє — {nm}", False)
        except ValueError:
            check(f"етап 2: save_user відхиляє — {nm}", True)
    check("етап 2: після відхилених спроб файл не змінено", load_effective(tj)[0]["purchase_forecast"]["method"]
          == "ly_season")
    check("етап 2: підписи й пояснення є для кожного методу", all(demand.METHOD_LABELS.get(m) and
                                                                 len(demand.METHOD_HELP.get(m, "")) > 80
                                                                 for m in demand.METHODS))

    # 15. Етап 3: дні запасу прогнозом уперед, страховий запас, налаштування
    import datetime as dt
    keys = demand.horizon_keys(today, ds.settings())
    hd = demand.horizon_days(today, keys)
    check("етап 3: горизонт 6 міс. від 13.11.2026 = 18 + 31 + 31 + 28 + 31 + 30 = 169 дн.", hd == 169, str(hd))
    legacy = int(round(1000 / (300 * 12 / 365)))
    d, b = demand.forward_days(1000, [300] * 6, today, keys)
    check("етап 3: однаковий прогноз 300/міс — дні уперед ≈ дні за середнім (±1)", not b and abs(d - legacy) <= 1,
          f"{d} vs {legacy}")
    d2, b2 = demand.forward_days(1000, [300, 900, 300, 300, 300, 300], today, keys)
    check("етап 3: піковий грудень 900 у межах запасу — днів менше, ніж за середнім", not b2 and d2 < legacy - 20,
          f"{d2} vs {legacy}")
    check("етап 3: прогноз 0 на весь горизонт — «> горизонту», без ділення на нуль",
          demand.forward_days(500, [0] * 6, today, keys) == (169, True))
    check("етап 3: запасу вистачає довше за горизонт — (169, True)",
          demand.forward_days(100000, [300] * 6, today, keys) == (169, True))
    check("етап 3: «Всього» ≤ 0 — 0 днів", demand.forward_days(0, [300] * 6, today, keys) == (0, False)
          and demand.forward_days(-5, [300] * 6, today, keys) == (0, False))
    d3, _ = demand.forward_days(150, [300] * 6, today, keys)
    check("етап 3: 150 кг при 300 кг/міс (10 кг/день у листопаді) — 15 дн.", d3 == 15, str(d3))
    ser = [100, 200, 300]
    check("етап 3: safety avg (1.16.0) — 1 × прогноз того самого місяця",
          demand.safety_level(ser, 0, 1, "avg") == 100)
    check("етап 3: safety forecast — прогноз наступного місяця; 1,5 міс. = 200 + 0,5 × 300; за горизонтом — "
          "останній місяць", demand.safety_level(ser, 0, 1, "forecast") == 200
          and demand.safety_level(ser, 0, 1.5, "forecast") == 350
          and demand.safety_level(ser, 2, 2, "forecast") == 600)
    items14, s14, td14, mk14 = sc["season_14m"]
    fa = build(items14, s14, td14, mk14)
    ff = build(items14, ds.settings(safety_basis="forecast"), td14, mk14)
    nov_a = fa["traj"]["93003"]["rows"][0]["safety"]
    nov_f = ff["traj"]["93003"]["rows"][0]["safety"]
    check("етап 3: build, safety_basis=forecast — страховий на кінець листопада = прогноз грудня (800), "
          "а не листопада (400)", near(nov_a, 400, 1e-3) and near(nov_f, 800, 1e-3), f"{nov_a} / {nov_f}")
    cm = demand.code_map(items14, ds.settings(method="ly_season"), td14, mk14)
    check("етап 3: code_map — той самий прогноз, що й у forecast.build (SSOT)",
          [round(x, 3) for x in cm["codes"]["93003"]["series"]] ==
          [round(t["consumption"] / ((30 - 13 + 1) / 30) if i == 0 else t["consumption"], 3)
           for i, t in enumerate(build(items14, ds.settings(method="ly_season"), td14, mk14)["traj"]["93003"]["rows"])])
    e, w, _ = load_effective()
    check("етап 3: типово stock_days_basis=forecast, safety_basis=avg, show_legacy_stock_days=true",
          e["purchase_forecast"]["stock_days_basis"] == "forecast" and e["purchase_forecast"]["safety_basis"] == "avg"
          and e["purchase_forecast"]["show_legacy_stock_days"] is True and not w)
    e, w, _ = load_effective(SETTINGS_FULL,
                             {"purchase_forecast": {"stock_days_basis": "x", "safety_basis": "y",
                                                    "show_legacy_stock_days": "так"}})
    check("етап 3: невідомі значення — попередження і типові", len(w) == 3
          and e["purchase_forecast"]["stock_days_basis"] == "forecast" and e["purchase_forecast"]["safety_basis"] == "avg"
          and e["purchase_forecast"]["show_legacy_stock_days"] is True, str(w))
    S.save_user({("purchase_forecast", "stock_days_basis"): "history", ("purchase_forecast", "safety_basis"): "forecast",
                 ("purchase_forecast", "show_legacy_stock_days"): False}, tj)
    raw = json.load(open(tj, encoding="utf-8"))["purchase_forecast"]
    check("етап 3: save_user — основа днів, страхового і колонка 1.16 зберігаються",
          raw["stock_days_basis"] == "history" and raw["safety_basis"] == "forecast"
          and raw["show_legacy_stock_days"] is False)

    # 16. Етап 4: опис методу (SSOT), колонки рядків, проблеми прогнозу
    sx = ds.settings(method="ly_season", outlier_cap={"enabled": True, "factor": 3})
    spike2 = ds.item(93020, {**{k: 400 for k in k26}, (2025, 12): 4000}, stock=100)
    newc2 = ds.item(93021, ds.history((2024, 9), (2026, 10), 500, zero_before=(2026, 6)))
    fc4 = build([spike2, newc2], sx, today, k26)
    rows4 = dict(demand.describe_rows(fc4["demand"], sx))
    check("етап 4: describe_rows — обрано/фактично, вікно, роки, тренд, обмеження, запасний метод, основи",
          rows4["Метод прогнозу (обрано)"].startswith("сезон минулого року")
          and rows4["Вікно сезону"].startswith("±1 міс., ваги 0.25 / 0.5 / 0.25")
          and "використано 2 роки" in rows4["Роки минулого року (фактично)"]
          and "межі 0.5–2" in rows4["Коефіцієнт тренду"]
          and "спрацювало для 1" in rows4["Обмеження разових тиражів"]
          and rows4["Кодів на запасному методі"].startswith("1: код почали списувати")
          and "того самого місяця" in rows4["Основа страхового запасу"]
          and "уперед" in rows4["Основа «Запасу вистачить, днів»"], str(rows4))
    r20 = [r for r in fc4["rows"] if r["code"] == 93020]
    check("етап 4: рядок рекомендації — Метод (факт.), База МР, Списання МР, Обмежено тираж, середнє 1.16",
          r20 and r20[0]["method_label"] == "сезон минулого року (місяць ± вікно)"
          and r20[0]["base_label"].endswith("±1") and r20[0]["ly_kg"] is not None
          and near(r20[0]["avg_hist"], 400) and any(r["capped"] for r in r20), str(r20[:1]))
    r21 = [r for r in fc4["rows"] if r["code"] == 93021]
    check("етап 4: новий код — «Метод (факт.)» з причиною запасного методу",
          r21 and "запасний: код почали списувати" in r21[0]["method_label"], str(r21[:1]))
    iss = demand.code_issues(fc4["traj"], fc4["demand"])
    kinds = sorted(k for k, _c, _t in iss)
    check("етап 4: проблеми — ForecastFallback (93021), ForecastOutlierCapped (93020: грудень 2025, 4 000 → 1 200)",
          kinds == ["ForecastFallback", "ForecastOutlierCapped"]
          and any(k == "ForecastOutlierCapped" and c == 93020 and "Грудень 2025" in t and "4 000" in t
                  and "1 200" in t for k, c, t in iss), str(iss))
    fc_s = build([ds.item(93001, {k: 300 for k in k3})], ds.settings(method="ly_season"), today, k3)
    iss_s = demand.code_issues(fc_s["traj"], fc_s["demand"])
    check("етап 4: історія 3 міс. — одна ForecastShortHistory, без ForecastFallback на кожен код",
          [k for k, _c, _t in iss_s] == ["ForecastShortHistory"], str(iss_s))
    check("етап 4: method=avg — проблем прогнозу немає",
          demand.code_issues(build([spike2], ds.settings(), today, k26)["traj"],
                             build([spike2], ds.settings(), today, k26)["demand"]) == [])
    fc14 = build([peak14], ds.settings(method="ly_month", horizon_months=14), today, k14)
    iss14 = demand.code_issues(fc14["traj"], fc14["demand"])
    check("етап 4: горизонт 14 міс. — ForecastFallback про місяці без бази МР",
          any(k == "ForecastFallback" and "місяця минулого року немає" in t for k, _c, t in iss14), str(iss14))

    # 17. Етап 5: level=spec — попит і баланс за «товщина × ширина», розподіл заявки за часткою списання
    k12 = ds.month_range((2025, 11), (2026, 10))
    a5 = ds.item(93030, {k: 300 for k in k12}, stock=0, name="Фольга 20 AL 650 мм A")
    b5 = ds.item(93031, {k: 100 for k in k12}, stock=1500, name="Фольга 20 АL 650мм B")
    n5 = ds.item(93032, {k: 200 for k in k12}, stock=0, name="Фольга без специфікації")
    fc_code = build([a5, b5, n5], ds.settings(), today, k12)
    fc_spec = build([a5, b5, n5], ds.settings(level="spec"), today, k12)
    q_code = sum(r["qty"] for r in fc_code["rows"] if r["code"] in (93030, 93031))
    q_spec = sum(r["qty"] for r in fc_spec["rows"] if r["code"] in (93030, 93031))
    check("етап 5: level=code — 93031 (запас 1500) без заявок, 93030 замовляє сам", q_code > 0
          and not [r for r in fc_code["rows"] if r["code"] == 93031], str(q_code))
    check("етап 5: level=spec — запас 93031 покриває нестачу 93030: замовлено менше, ніж окремо",
          0 < q_spec < q_code, f"{q_spec} vs {q_code}")
    sp_rows = [r for r in fc_spec["rows"] if r.get("level") == "spec"]
    by_ev = {}
    for r in sp_rows:
        by_ev.setdefault((r["month"], r["order_date"]), []).append(r)
    check("етап 5: у кожному місяці сума кількостей кодів = заявка на специфікацію (без втрат на округленні)",
          by_ev and all(sum(x["qty"] for x in v) == v[0]["spec_need"] for v in by_ev.values()), str(by_ev)[:300])
    check("етап 5: частки за списанням 12 міс.: 300 / 400 = 75 %, 100 / 400 = 25 %",
          all(near(r["share"], 0.75 if r["code"] == 93030 else 0.25) for r in sp_rows)
          and {r["code"] for r in sp_rows} == {93030, 93031}, str([(r["code"], r["share"]) for r in sp_rows]))
    g = fc_spec["traj"].get("spec:20 AL × 650 мм")
    check("етап 5: траєкторія специфікації — сумарний запас 1500 і списання 400/міс, коди в назві",
          g is not None and near(g["rows"][1]["consumption"], 400, 1e-3) and "93030" in g["name"]
          and "93031" in g["name"] and "93030" not in fc_spec["traj"], str(g and g["rows"][:2]))
    check("етап 5: код без розпізнаної специфікації — окремо, як level=code",
          [r for r in fc_spec["rows"] if r["code"] == 93032] == [r for r in fc_code["rows"] if r["code"] == 93032]
          and "93032" in fc_spec["traj"])
    check("етап 5: підсумок рівня — 1 група (2 коди), без специфікації 1",
          fc_spec["level"] == {"mode": "spec", "groups": 1, "codes_in_groups": 2, "no_spec": 1, "single": 0},
          str(fc_spec["level"]))
    rl = dict(demand.describe_rows(fc_spec["demand"], ds.settings(level="spec")))
    check("етап 5: describe_rows — «Рівень прогнозу» з кількістю груп і кодів",
          "груп 1 (2 кодів)" in rl.get("Рівень прогнозу", "") and "без розпізнаної специфікації 1" in rl["Рівень прогнозу"]
          and dict(demand.describe_rows(fc_code["demand"], ds.settings()))["Рівень прогнозу"] == "кожен код окремо")
    check("етап 5: _alloc — без списань порівну, сума збігається, нульова частка = 0",
          forecast._alloc(101, [0, 0, 0]) == [34, 34, 33] and forecast._alloc(10, [3, 1, 0]) == [8, 2, 0]
          and sum(forecast._alloc(997, [1, 2, 3, 4])) == 997)
    pc = ds.item(93033, {k: 100 for k in k12}, stock=0, name="Фольга 20 AL 650 мм рулони")
    pc["unit"] = "рул"
    fc_u = build([a5, b5, pc], ds.settings(level="spec"), today, k12)
    check("етап 5: код специфікації не в кг — рахується окремо", "93033" in fc_u["traj"]
          and all(r.get("level") == "code" for r in fc_u["rows"] if r["code"] == 93033))
    newg = ds.item(93034, ds.history((2024, 9), (2026, 10), 500, zero_before=(2026, 6)), name="Фольга 9 AL 1000 мм N")
    oldg = ds.item(93035, ds.history((2024, 9), (2026, 10), 300), stock=100, name="Фольга 9 AL 1000 мм O")
    fc_i = build([newg, oldg], ds.settings(method="ly_season", level="spec"), today, k26)
    iss5 = demand.code_issues(fc_i["traj"], fc_i["demand"])
    check("етап 5: проблеми прогнозу кодів усередині специфікації не губляться (ForecastFallback 93034)",
          any(k == "ForecastFallback" and c == 93034 for k, c, _t in iss5), str(iss5))
    e, w, _ = load_effective()
    e2, w2, _ = load_effective(SETTINGS_FULL, {"purchase_forecast": {"level": "x"}})
    check("етап 5: типово level=code; невідоме значення — попередження і code",
          e["purchase_forecast"]["level"] == "code" and not w and e2["purchase_forecast"]["level"] == "code"
          and len(w2) == 1, str(w2))
    S.save_user({("purchase_forecast", "level"): "spec"}, tj)
    check("етап 5: save_user — level=spec зберігається",
          json.load(open(tj, encoding="utf-8"))["purchase_forecast"]["level"] == "spec")

    # 18. Етап 6: перевірка точності методів (WAPE)
    check("етап 6: WAPE = Σ|факт − прогноз| ÷ Σ факт; Σ факт = 0 — None",
          near(demand.wape(30, 120), 0.25) and demand.wape(5, 0) is None)
    check("етап 6: потрібно історії = 13 + backtest.months (типово 16)",
          demand.backtest_need(ds.settings()) == 16
          and demand.backtest_need(ds.settings(backtest={"enabled": True, "months": 5})) == 18)
    k16b = ds.month_range((2025, 7), (2026, 10))
    seas = {k: 100 * k[1] for k in k16b}
    seas[(2025, 9)] = 1500                       # разовий тираж минулого вересня
    it6 = ds.item(93040, seas, name="Фольга 9 AL 1000 мм S")
    bt = demand.backtest([it6], ds.settings(method="ly_season"), today, k16b)
    m6 = bt["methods"]
    check("етап 6: 16 міс. — перевірено серпень, вересень, жовтень 2026",
          bt["status"] == "ok" and bt["targets"] == [(2026, 8), (2026, 9), (2026, 10)], str(bt["targets"]))
    # ly_month: серп 800 (0), вер 1500 (600), жовт 1000 × тренд 2400/3000 = 800 (200) → 800 / 2700
    check("етап 6: WAPE «місяць минулого року» = 800 / 2700 ≈ 29,6 %", near(m6["ly_month"]["wape"], 800 / 2700),
          str(m6["ly_month"]))
    # ly_season: серп 0,25×700 + 0,5×800 + 0,25×1500 = 950 (150), вер 1200 (300), жовт 1150 × 0,8 = 920 (80)
    check("етап 6: WAPE «сезон минулого року» = 530 / 2700 ≈ 19,6 % (разовий тираж згладжено)",
          near(m6["ly_season"]["wape"], 530 / 2700), str(m6["ly_season"]))
    check("етап 6: рекомендація — метод із найменшим WAPE; обраний метод не змінено",
          bt["best"] == min(demand.METHODS, key=lambda m: m6[m]["wape"]) and bt["current"] == "ly_season")
    check("етап 6: перевірка не впливає на прогноз — той самий Demand дає той самий результат",
          by_month(demand.Demand(ds.settings(method="ly_season"), today, k16b).series(it6, H6))[(2026, 12)]["kg"]
          == by_month(demand.Demand(ds.settings(method="ly_season"), today, k16b).series(it6, H6))[(2026, 12)]["kg"])
    bt15 = demand.backtest([it6], ds.settings(), today, k16b[1:])
    check("етап 6: 15 міс. — «недостатньо історії (потрібно ≥16 міс.)»",
          bt15["status"] == "short" and "недостатньо історії (потрібно ≥16 міс." in bt15["text"], bt15["text"])
    bto = demand.backtest([it6], ds.settings(backtest={"enabled": False, "months": 3}), today, k16b)
    check("етап 6: backtest.enabled = false — не рахується", bto["status"] == "off")
    # рівень: два коди однієї специфікації з протилежними помилками — для специфікації помилки компенсуються
    ia = ds.item(93041, {k: (100 if k >= (2026, 8) else 150) for k in k16b}, name="Фольга 20 AL 650 мм A")
    ib = ds.item(93042, {k: (100 if k >= (2026, 8) else 50) for k in k16b}, name="Фольга 20 AL 650 мм B")
    inn = ds.item(93043, {k: 10 for k in k16b}, name="Без специфікації")
    spec_of = lambda it: forecast.foil_spec(it.get("name"), ds.settings())[0]
    btc = demand.backtest([ia, ib, inn], ds.settings(method="ly_month"), today, k16b, spec_of=spec_of)
    bts = demand.backtest([ia, ib, inn], ds.settings(method="ly_month", level="spec"), today, k16b,
                          spec_of=spec_of)
    sc_ = {x["spec"]: x for x in btc["specs"]}
    ss_ = {x["spec"]: x for x in bts["specs"]}
    check("етап 6: level=code — помилки кодів сумуються (WAPE специфікації > 0)",
          sc_["20 AL × 650 мм"]["wape"]["ly_month"] > 0.3 and sc_["20 AL × 650 мм"]["codes"] == 2,
          str(sc_["20 AL × 650 мм"]))
    check("етап 6: level=spec — помилка суми специфікації: +50 і −50 компенсуються (WAPE = 0)",
          near(ss_["20 AL × 650 мм"]["wape"]["ly_month"], 0), str(ss_["20 AL × 650 мм"]))
    check("етап 6: коди без специфікації — окремий рядок «(без специфікації)» в кінці",
          btc["specs"][-1]["spec"] == demand.NO_SPEC and btc["specs"][-1]["codes"] == 1)
    rows6 = dict(demand.backtest_rows(bt, ds.settings()["month_names"]))
    check("етап 6: backtest_rows — місяці, WAPE усіх методів, рекомендація без автоперемикання",
          "Серпень 2026, Вересень 2026, Жовтень 2026" in rows6["Точність методів: місяці перевірки"]
          and "сезон минулого року (місяць ± вікно) — 19.6 %" in rows6["Точність методів: WAPE загалом"]
          and "автоматично не змінюється" in rows6["Точність методів: рекомендація"], str(rows6))
    fcb = build([it6], ds.settings(method="ly_season"), today, k16b)
    check("етап 6: forecast.build повертає backtest; method у налаштуваннях і в прогнозі не змінився",
          fcb["backtest"]["status"] == "ok" and fcb["demand"]["method"] == "ly_season")
    e, w, _ = load_effective()
    check("етап 6: типово backtest = {enabled: true, months: 3}",
          e["purchase_forecast"]["backtest"] == {"enabled": True, "months": 3} and not w)
    S.save_user({("purchase_forecast", "backtest", "months"): 5,
                 ("purchase_forecast", "backtest", "enabled"): False}, tj)
    raw = json.load(open(tj, encoding="utf-8"))["purchase_forecast"]["backtest"]
    check("етап 6: save_user — backtest.months і enabled зберігаються", raw == {"months": 5, "enabled": False}, str(raw))
    try:
        S.save_user({("purchase_forecast", "backtest", "months"): 0}, tj)
        check("етап 6: save_user відхиляє backtest.months = 0", False)
    except ValueError:
        check("етап 6: save_user відхиляє backtest.months = 0", True)

    # 19. Етап 7: регресія всієї книги з 1.16.0 і інформаційний рядок ly_years
    from tests import workbook_dump
    with open(os.path.join(ROOT, "tests", "fixtures", "workbook_baseline_1.16.0.json"), encoding="utf-8") as fh:
        wb_base = json.load(fh)
    # 1.19.0: книга проєктується на розкладку 1.18 (без «У дорозі (їде Європою)» / «Планова дата поставки в Європу»)
    wb_now = workbook_dump.project_118(json.loads(json.dumps(workbook_dump.dump(
        {"purchase_forecast": {"method": "avg", "stock_days_basis": "history"}}), ensure_ascii=False)))
    # 1.18.0 Ф2: у «Запас_дані» коду із запізнілою заявкою (synth_fc: 90001) змінюються лише «Запас на початок»,
    # «Рекомендовані заявки», «Запас із рекомендованими» (колонки E, G, J) — рекомендоване в місяці приходу
    late_wb = {"synth_fc": ("90001",)}
    mask = lambda rows, codes: [[None if (k in (4, 6, 9) and r_ and str(r_[0]).split(" — ")[0] in codes) else v
                                 for k, v in enumerate(r_)] for r_ in rows]
    for ds_name in wb_base:
        for sheet in wb_base[ds_name]:
            now_s, base_s = wb_now.get(ds_name, {}).get(sheet), wb_base[ds_name][sheet]
            codes = late_wb.get(ds_name, ()) if sheet == "Запас_дані" else ()
            # 1.18.0 Ф3: 90001 (synth_fc) — дефіцит до приходу партії 23.01 нова заявка не покриє: рекомендації немає,
            # «Статус» «Замовити зараз» → «Замовлено» (рядок 11 «Зведення», колонка 27)
            st_cell = (10, 26) if (ds_name, sheet) == ("synth_fc", "Зведення") else None
            m_now, m_base = mask(now_s or [], codes), mask(base_s, codes)
            if st_cell and now_s:
                check("Ф3: synth_fc — 90001 «Статус» = «Замовлено» (1.16: «Замовити зараз»)",
                      m_now[st_cell[0]][st_cell[1]] == "Замовлено" and m_base[st_cell[0]][st_cell[1]] == "Замовити зараз")
                m_now[st_cell[0]][st_cell[1]] = m_base[st_cell[0]][st_cell[1]] = None
            check(f"етап 7 / тест 1: method=avg + stock_days_basis=history — «{sheet}» ({ds_name}) = 1.16.0 "
                  f"клітинка в клітинку" + (" (крім фізичного запасу Ф2/Ф3 і статусу 90001)" if codes or st_cell else ""),
                  now_s is not None and m_now == m_base)
    # 1.18.0 Ф9: еталон книги 1.18.0 (типові налаштування) — клітинка в клітинку; не залежить від системної дати
    with open(os.path.join(ROOT, "tests", "fixtures", "workbook_baseline_1.18.0.json"), encoding="utf-8") as fh:
        wb_base18 = json.load(fh)
    from foilcast.engine import freshness as _fr9
    _orig9 = _fr9.system_today
    try:
        for sys_d in (None, dt.date(2027, 6, 1)):
            if sys_d:
                _fr9.system_today = lambda d=sys_d: d
            now18 = workbook_dump.project_118(json.loads(json.dumps(workbook_dump.dump({}), ensure_ascii=False)))
            diff18 = [(ds_, sh_, r_, c_) for ds_ in wb_base18 for sh_ in wb_base18[ds_]
                      for r_, (x_, y_) in enumerate(zip(wb_base18[ds_][sh_], now18.get(ds_, {}).get(sh_, [])))
                      for c_, (u_, v_) in enumerate(zip(x_, y_)) if u_ != v_]
            same_shape = all(len(now18.get(ds_, {}).get(sh_, [])) == len(wb_base18[ds_][sh_])
                             for ds_ in wb_base18 for sh_ in wb_base18[ds_])
            check("Ф9: еталон книги 1.18.0 (типові налаштування; «Зведення», «Графік запасу», «Запас_дані»; synth, "
                  "synth_fc) — клітинка в клітинку" + (f", системна дата {sys_d:%d.%m.%Y}" if sys_d else ""),
                  same_shape and not diff18, str(diff18[:5]))
    finally:
        _fr9.system_today = _orig9
    fc14i = build([peak14, ds.item(93004, ds.history((2025, 9), (2026, 10), 200), stock=3000)],
                  ds.settings(method="ly_season"), today, k14)
    rows14 = demand.describe_rows(fc14i["demand"], ds.settings(method="ly_season"))
    yrs = [b for a, b in rows14 if a == "Роки минулого року (фактично)"]
    check("етап 7 / тест 3: 14 міс. — один інформаційний рядок «використано 1 рік», без записів у «Проблеми» "
          "про роки", len(yrs) == 1 and "використано 1 рік" in yrs[0]
          and not any("рік" in t or "роки" in t for _k, _c, t in demand.code_issues(fc14i["traj"], fc14i["demand"])),
          str(yrs))
    fc26i = build([p26], ds.settings(method="ly_season"), today, k26)
    yrs26 = [b for a, b in demand.describe_rows(fc26i["demand"], ds.settings(method="ly_season"))
             if a == "Роки минулого року (фактично)"]
    check("етап 7 / тест 3: 26 міс. — «використано 2 роки»", yrs26 and "використано 2 роки" in yrs26[0], str(yrs26))

    # 20. 1.18.0 Ф2: запізніла заявка поповнює запас лише в місяці фактичного приходу
    k12b = ds.month_range((2025, 11), (2026, 10))
    it102 = ds.item(93050, {k: 254 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм стиль 102425")
    fcl = build([it102], ds.settings(), today, k12b)
    t50 = fcl["traj"]["93050"]
    rows50 = [r_ for r_ in fcl["rows"] if r_["code"] == 93050]
    byl = {r_["month"]: r_ for r_ in t50["rows"]}
    check("Ф2: запас 0, 254 кг/міс, lead 110 дн. — усі заявки до березня запізнілі, прихід 03.03.2027",
          rows50 and all(r_["late"] and r_["arrival"] == dt.date(2027, 3, 3) for r_ in rows50
                         if r_["need_date"] < dt.date(2027, 3, 1)), str([(r_["month"], r_["arrival"]) for r_ in rows50]))
    check("Ф2: грудень–лютий «з рекомендаціями» нижче страхового (дефіцит до приходу)",
          all(byl[m]["end_with"] < byl[m]["safety"] for m in ("Грудень 2026", "Січень 2027", "Лютий 2027")),
          str([(m, byl[m]["end_with"], byl[m]["safety"]) for m in byl]))
    check("Ф2: рекомендовані заявки до березня — у березні (місяць приходу), не в місяцях дефіциту",
          all(byl[m]["new"] == 0 for m in ("Листопад 2026", "Грудень 2026", "Січень 2027", "Лютий 2027"))
          and byl["Березень 2027"]["new"] == sum(r_["qty"] for r_ in rows50 if r_["arrival"] == dt.date(2027, 3, 3))
          and t50["arrivals_new"].get("Березень 2027") == byl["Березень 2027"]["new"], str(t50["arrivals_new"]))
    check("Ф2: після приходу (березень) запас із рекомендованими ≥ страхового",
          byl["Березень 2027"]["end_with"] >= byl["Березень 2027"]["safety"] - 1e-6, str(byl["Березень 2027"]))
    nov = next(r_ for r_ in rows50 if r_["month"] == "Листопад 2026")
    check("Ф2: «Нестача до приходу» листопадової заявки = найменший запас листопад–лютий (від'ємний)",
          nov["shortfall"] is not None and nov["shortfall"] < 0
          and abs(nov["shortfall"] - min(byl[m]["end_with"] for m in ("Листопад 2026", "Грудень 2026",
                                                                     "Січень 2027", "Лютий 2027"))) < 1e-6,
          str(nov["shortfall"]))
    # вчасна заявка: прихід у місяці потреби — траєкторія як у 1.17.1, нестачі немає
    it_ok = ds.item(93051, {k: 300 for k in k12b}, stock=1500, name="Фольга 9 AL 1000 мм вчасно")
    fco = build([it_ok], ds.settings(review_months=1), today, k12b)
    rok = [r_ for r_ in fco["rows"] if not r_["late"]]
    to = fco["traj"]["93051"]
    check("Ф2: вчасна заявка — прихід = потрібна дата, «Нестача до приходу» порожня, «new» у місяці дефіциту",
          rok and all(r_["arrival"] == r_["need_date"] and r_["shortfall"] is None for r_ in rok)
          and all(next(t_ for t_ in to["rows"] if t_["month"] == r_["month"])["new"] == r_["qty"] for r_ in rok),
          str([(r_["month"], r_["arrival"], r_["need_date"], r_["shortfall"]) for r_ in rok]))
    check("Ф2: вчасна заявка — запас із рекомендованими не нижче страхового",
          all(t_["end_with"] >= t_["safety"] - 1e-6 for t_ in to["rows"]), str(to["rows"]))
    # прихід за горизонтом — у траєкторію горизонту не додається
    fch = build([it102], ds.settings(horizon_months=3), today, k12b)
    th = fch["traj"]["93050"]
    check("Ф2: горизонт 3 міс. (листопад–січень), прихід 03.03.2027 — у траєкторії немає, запас лише падає",
          all(t_["new"] == 0 for t_ in th["rows"]) and not th["arrivals_new"]
          and th["rows"][-1]["end_with"] == th["rows"][-1]["end_no"]
          and all(r_["shortfall"] is not None and r_["shortfall"] < 0 for r_ in fch["rows"]), str(th["rows"]))
    # level=spec — той самий фізичний запас для групи
    a_s = ds.item(93052, {k: 200 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм S1")
    b_s = ds.item(93053, {k: 100 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм S2")
    fcs = build([a_s, b_s], ds.settings(level="spec"), today, k12b)
    gs_ = fcs["traj"]["spec:20 AL × 650 мм"]
    check("Ф2: level=spec — рекомендоване групи в місяці приходу (березень), грудень нижче страхового",
          gs_["arrivals_new"].get("Березень 2027", 0) > 0
          and next(t_ for t_ in gs_["rows"] if t_["month"] == "Грудень 2026")["end_with"] < 0, str(gs_["arrivals_new"]))

    # 21. 1.18.0 Ф3: одна заявка на цикл review_months
    fc3 = build([it102], ds.settings(), today, k12b)
    r3 = [r_ for r_ in fc3["rows"] if r_["code"] == 93050]
    t3 = {t_["month"]: t_ for t_ in fc3["traj"]["93050"]["rows"]}
    check("Ф3: стиль 102425 (review_months=2) — 1 запізніла заявка замість 5, покриває листопад – квітень (6 міс.)",
          len(r3) == 1 and r3[0]["late"] and r3[0]["covers"] == 6
          and r3[0]["month_range"] == "Листопад 2026 – Квітень 2027", str([(x["month_range"], x["qty"]) for x in r3]))
    need3 = t3["Квітень 2027"]["safety"] - t3["Квітень 2027"]["end_no"]
    check("Ф3: кількість ≥ потреби до приходу + 2 міс. (страховий на кінець квітня), надлишок < 1 кг",
          r3 and need3 <= r3[0]["qty"] < need3 + 1 and t3["Квітень 2027"]["end_with"] >= t3["Квітень 2027"]["safety"] - 1e-6,
          f"{r3 and r3[0]['qty']} / {need3}")
    fc3a = build([it102], ds.settings(review_months=1), today, k12b)
    r3a = [r_ for r_ in fc3a["rows"] if r_["code"] == 93050]
    check("Ф3: review_months=1 — запізнілі місяці одного приходу (березень) однією заявкою, квітень — окремо вчасно",
          [x["late"] for x in r3a] == [True, False] and r3a[0]["month_range"] == "Листопад 2026 – Березень 2027"
          and r3a[1]["month"] == "Квітень 2027" and r3a[1]["covers"] == 1, str([(x["month_range"], x["late"]) for x in r3a]))
    fcb3 = build([it102], ds.settings(min_batch_kg=500), today, k12b)
    rb3 = [r_ for r_ in fcb3["rows"] if r_["code"] == 93050]
    raw3 = r3[0]["qty"]
    check("Ф3: min_batch 500 — застосовано один раз до суми циклу: кратне 500, надлишок < 500",
          len(rb3) == 1 and rb3[0]["qty"] % 500 == 0 and 0 <= rb3[0]["qty"] - raw3 < 500, str(rb3[0]["qty"] if rb3 else None))
    it_t = ds.item(93054, {k: 300 for k in k12b}, stock=1800, name="Фольга 9 AL 1000 мм цикл")
    fct = build([it_t], ds.settings(horizon_months=10), today, k12b)
    rt = [r_ for r_ in fct["rows"] if r_["code"] == 93054]
    check("Ф3: вчасні заявки (запас 1800, 300/міс, горизонт 10) — кожна на 2 міс., наступна з місяця після покритого",
          rt and all(not x["late"] and x["covers"] == 2 for x in rt)
          and len(rt) >= 2
          and all((rt[k + 1]["need_date"].year * 12 + rt[k + 1]["need_date"].month)
                  - (rt[k]["need_date"].year * 12 + rt[k]["need_date"].month) >= 2 for k in range(len(rt) - 1))
          and all(t_["end_with"] >= t_["safety"] - 1e-6 for t_ in fct["traj"]["93054"]["rows"]),
          str([(x["month_range"], x["qty"], x["late"]) for x in rt]))
    fcs3 = build([a_s, b_s], ds.settings(level="spec"), today, k12b)
    rs3 = [r_ for r_ in fcs3["rows"] if r_.get("level") == "spec"]
    check("Ф3: level=spec — одна заявка на групу, сума кодів = заявка на специфікацію",
          {r_["code"] for r_ in rs3} == {93052, 93053} and len(rs3) == 2
          and sum(r_["qty"] for r_ in rs3) == rs3[0]["spec_need"], str([(r_["code"], r_["qty"]) for r_ in rs3]))
    e3, w3, _ = load_effective()
    e3b, w3b, _ = load_effective(SETTINGS_FULL, {"purchase_forecast": {"review_months": 9}})
    check("Ф3: settings — типово review_months=2; 9 — попередження і 2",
          e3["purchase_forecast"]["review_months"] == 2 and not w3 and e3b["purchase_forecast"]["review_months"] == 2
          and len(w3b) == 1, str(w3b))
    S.save_user({("purchase_forecast", "review_months"): 3}, tj)
    check("Ф3: save_user — review_months=3 зберігається; 7 відхиляється",
          json.load(open(tj, encoding="utf-8"))["purchase_forecast"]["review_months"] == 3)
    try:
        S.save_user({("purchase_forecast", "review_months"): 7}, tj)
        check("Ф3: save_user відхиляє review_months=7", False)
    except ValueError:
        check("Ф3: save_user відхиляє review_months=7", True)
    rows3 = dict(demand.describe_rows(fc3["demand"], ds.settings()))
    check("Ф3: describe_rows — «Заявка покриває»", rows3.get("Заявка покриває", "").startswith("2 міс."), str(rows3))

    # 22. 1.18.0 Ф4: дні запасу з датами приходу
    keys4 = demand.horizon_keys(today, ds.settings())
    arr90 = {(2027, 2): 1000}   # 13.11 + 90 дн. = 11.02.2027
    d4, b4 = demand.forward_days(0, [300] * 6, today, keys4, arr90)
    check("Ф4: склад 0 + партія 1000 кг через 90 дн., 300 кг/міс — 0 дн. (1.17 від «Всього» 1000 ≈ 100)",
          (d4, b4) == (0, False) and demand.forward_days(1000, [300] * 6, today, keys4)[0] >= 95, str((d4, b4)))
    check("Ф4: без партій — збіг з 1.17.1 (arrivals порожні = без arrivals)",
          all(demand.forward_days(x, [300, 900, 300, 300, 300, 300], today, keys4, {}) ==
              demand.forward_days(x, [300, 900, 300, 300, 300, 300], today, keys4) for x in (0, 150, 1000, 5000)))
    d5, _ = demand.forward_days(500, [300] * 6, today, keys4, {(2026, 12): 1000})
    check("Ф4: партія приходить до закінчення складу — додається: 500 + 1000 у грудні → 18 + 31 + 31 + ~15 дн.",
          d5 == demand.forward_days(1500, [300] * 6, today, keys4)[0], str(d5))
    it4 = ds.item(93060, {k: 300 for k in k12b}, stock=100, name="Фольга 20 AL 650 мм Ф4",
                  batches=[{"qty": 1000, "arrival": dt.date(2027, 2, 11)}])
    fc4b = build([it4], ds.settings(review_months=1), today, k12b)
    tr4 = fc4b["traj"]["93060"]["rows"]
    cm4 = demand.code_map([it4], ds.settings(), today, k12b)
    c4 = cm4["codes"]["93060"]
    d6, b6 = demand.forward_days(100, c4["series"], today, cm4["keys"], c4["arrivals"])
    first_neg = next(k for k, t_ in enumerate(tr4) if t_["end_no"] < 0)
    dim_ = [calendar.monthrange(*ym)[1] for ym in cm4["keys"]]
    before = sum(dim_[:first_neg]) - (today.day - 1) if first_neg else 0
    through = sum(dim_[:first_neg + 1]) - (today.day - 1)
    check("Ф4: дні закінчуються в першому місяці «end_no < 0» траєкторії (запас без нових заявок)",
          not b6 and before <= d6 <= through and c4["arrivals"] == {(2027, 2): 1000}, str((d6, first_neg, before, through)))
    cm4b = demand.code_map([ds.item(93061, {k: 300 for k in k12b}, batches=[{"qty": 700, "arrival": dt.date(2027, 9, 1)}])],
                           ds.settings(), today, k12b)
    check("Ф4: партія за горизонтом — у code_map «later» = 700", cm4b["codes"]["93061"]["later"] == 700)
    check("Ф4: forecast.prep бере надходження з тієї самої функції (incoming у межах горизонту)",
          all(r_["incoming"] == 1000 for r_ in fc4b["rows"]))

    # 23. 1.18.0 Ф5: пороги кольору днів запасу — за строками постачальника
    from foilcast.engine import writer as W5
    plog = [{"code": 93070, "date": dt.date(2026, 10, 1), "row": 1, "supplier": "Швидкий", "price": 5},
            {"code": 93072, "date": dt.date(2026, 10, 1), "row": 2, "supplier": "Швидкий", "price": 5}]
    sups = {"швидкий": {"name": "Швидкий", "shares": [20, 60, 20], "lead": {"production_days": 30, "transit_days": 50},
                        "min_batch": 0}}
    it70 = ds.item(93070, {k: 300 for k in k12b}, stock=900, name="Фольга 9 AL 1000 мм Ф5 швидкий")
    it71 = ds.item(93071, {k: 300 for k in k12b}, stock=900, name="Фольга 12 AL 800 мм Ф5 без постачальника")
    s5 = ds.settings()
    fc5 = forecast.build([it70, it71], s5, today, s5["month_names"], plog, sups, k12b)
    meta5 = {"forecast": fc5}
    check("Ф5: forecast lead_days — 93070 = 80 дн. (Швидкий), 93071 — типові 110 дн. без постачальника",
          fc5["lead_days"]["93070"] == {"days": 80, "supplier": "Швидкий"}
          and fc5["lead_days"]["93071"] == {"days": 110, "supplier": None}
          and fc5["traj"]["93070"]["lead_days"] == 80, str(fc5["lead_days"]))
    t70, t71 = W5.code_thresholds(it70, meta5, s5), W5.code_thresholds(it71, meta5, s5)
    check("Ф5: постачальник 80 дн. → червоний < 80, жовтий < 120; без постачальника → 110 / 150",
          t70 == (80, 120) and t71 == (110, 150) and W5.stock_thresholds(s5) == (110, 150), str((t70, t71)))
    check("Ф5: без «Прогнозу закупівель» (немає файла заявок) — типові пороги",
          W5.code_thresholds(it70, {}, s5) == (110, 150))
    # level=spec: група замовляється одним постачальником — його строк для всіх кодів групи
    it72 = ds.item(93072, {k: 200 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф5 S1")
    it73 = ds.item(93073, {k: 100 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф5 S2")
    s5s = ds.settings(level="spec")
    fc5s = forecast.build([it72, it73], s5s, today, s5s["month_names"], plog, sups, k12b)
    check("Ф5: level=spec — код без власної заявки в групі отримує строк постачальника групи (80 дн.)",
          fc5s["lead_days"]["93073"] == {"days": 80, "supplier": "Швидкий"}, str(fc5s["lead_days"]))

    # 24. 1.18.0 Ф6: level=spec — статус, дні, строки, ціна
    sups6 = {"швидкий": {"name": "Швидкий", "shares": [20, 60, 20], "lead": {"production_days": 30, "transit_days": 50},
                         "min_batch": 0},
             "повільний": {"name": "Повільний", "shares": [20, 60, 20], "lead": {"production_days": 70, "transit_days": 60},
                           "min_batch": 0}}
    s6 = ds.settings(level="spec")
    ia = ds.item(93080, {k: 200 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф6 А")
    ib = ds.item(93081, {}, stock=0, name="Фольга 20 AL 650 мм Ф6 Б без списань")
    plog6 = [{"code": 93080, "date": dt.date(2026, 5, 1), "row": 1, "supplier": "Повільний", "price": 5},
             {"code": 93081, "date": dt.date(2026, 10, 1), "row": 2, "supplier": "Швидкий", "price": 5}]
    fc6 = forecast.build([ia, ib], s6, today, s6["month_names"], plog6, sups6, k12b)
    st6 = {c_: W5._status(it_, {"forecast": fc6, "today": today}, s6) for c_, it_ in (("a", ia), ("b", ib))}
    check("Ф6: група з 2 кодів, один без списань — обидва «Замовити…» (код без списань — «у складі специфікації»)",
          st6["a"] and st6["a"][0].startswith("Замовити") and st6["b"] and "у складі специфікації" in st6["b"][0],
          str(st6))
    gfirst = fc6["spec_groups"]["93081"]["first"]
    check("Ф6: статус кожного коду відповідає першій заявці групи (дата збігається)",
          gfirst is not None and fc6["spec_groups"]["93080"] is fc6["spec_groups"]["93081"]
          and gfirst["order_date"] == min(r_["order_date"] for r_ in fc6["rows"]))
    check("Ф6: строки — від активного коду (Повільний 130 дн.), а не від неактивного зі свіжішою заявкою (Швидкий 80)",
          fc6["lead_days"]["93080"]["days"] == 130 and fc6["lead_days"]["93081"]["days"] == 130
          and fc6["spec_groups"]["93080"]["supplier_code"] == 93080, str(fc6["lead_days"]))
    plog6b = [{"code": 93081, "date": dt.date(2026, 10, 1), "row": 2, "supplier": "Швидкий", "price": 5}]
    fc6b = forecast.build([ia, ib], s6, today, s6["month_names"], plog6b, sups6, k12b)
    check("Ф6: серед активних немає заявок — строки від будь-якого коду з заявкою (Швидкий 80 дн.)",
          fc6b["lead_days"]["93080"]["days"] == 80 and fc6b["spec_groups"]["93080"]["supplier_code"] == 93081,
          str(fc6b["lead_days"]))
    ia2 = ds.item(93082, {k: 200 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф6 А2")
    ib2 = ds.item(93083, {k: 100 for k in k12b}, stock=1500, batches=[{"qty": 500, "arrival": dt.date(2026, 12, 20)}],
                  name="Фольга 20 AL 650 мм Ф6 Б2")
    fc6c = forecast.build([ia2, ib2], s6, today, s6["month_names"], [], {}, k12b)
    cm6 = demand.code_map([ia2, ib2], s6, today, k12b)
    gs6 = [x_ + y_ for x_, y_ in zip(cm6["codes"]["93082"]["series"], cm6["codes"]["93083"]["series"])]
    arr6 = cm6["codes"]["93083"]["arrivals"]
    d_exp = demand.forward_days(1500, gs6, today, cm6["keys"], arr6)
    g6 = fc6c["spec_groups"]["93082"]
    check("Ф6: дні коду = дні групи (склад і прогноз усіх кодів разом, партія 500 кг у грудні): однакові для обох кодів",
          (g6["days"], g6["beyond"]) == d_exp and fc6c["spec_groups"]["93083"]["days"] == g6["days"], str((g6, d_exp)))
    sd6 = W5._stock_info(ib2, 1500, {"forecast": fc6c, "demand": cm6, "today": today, "avg": {}}, s6)
    check("Ф6: _stock_info — дні групи й ознака специфікації",
          sd6["days"] == g6["days"] and sd6["spec"]["spec"] == g6["spec"])
    s6c = ds.settings(level="code")
    fc6d = forecast.build([ia2, ib2], s6c, today, s6c["month_names"], [], {}, k12b)
    check("Ф6: level=code — груп специфікацій немає, статуси й дні як раніше",
          not fc6d["spec_groups"] and W5.spec_group(ia2, {"forecast": fc6d}) is None)
    ic = ds.item(93084, {k: 200 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф6 Ц1")
    id_ = ds.item(93085, {k: 100 for k in k12b}, stock=0, name="Фольга 20 AL 650 мм Ф6 Ц2")
    plog6e = [{"code": 93084, "date": dt.date(2026, 10, 1), "row": 1, "supplier": "Швидкий", "price": 4}]
    fc6e = forecast.build([ic, id_], s6, today, s6["month_names"], plog6e, sups6, k12b)
    check("Ф6: код без ціни — spec_price_gaps (93085), рядки з сумою і без суми",
          fc6e["spec_price_gaps"] and fc6e["spec_price_gaps"][0]["codes"] == ["93085"]
          and {r_["code"]: r_["amount"] is None for r_ in fc6e["rows"]} == {93084: False, 93085: True},
          str(fc6e["spec_price_gaps"]))

    # 25. 1.18.0 Ф8: C6 за останніми 12 × k місяцями; тренд при ly_years=2
    k30 = ds.month_range((2024, 5), (2026, 10))          # 30 місяців
    own25 = ds.item(93090, ds.history((2024, 10), (2026, 10), 300, {12: 900}))   # 25 власних місяців
    idx25 = demand.seasonal_index(own25, k30, ds.settings())
    # k = 25 // 12 = 2 → останні 24 міс. (листопад 2024 – жовтень 2026): кожен календарний місяць рівно 2 рази;
    # грудень 2024 і грудень 2025 = 900 → середнє (22 × 300 + 2 × 900) / 24 = 350, індекс грудня = 900 / 350
    check("Ф8: C6 — 25 власних місяців → 24 (k = 2): грудень = 900 / 350, жовтень 2024 (25-й) відкинуто",
          idx25 and near(idx25[12], 900 / 350, 1e-9) and near(idx25[10], 300 / 350, 1e-9), str(idx25))
    own12 = ds.item(93091, ds.history((2025, 11), (2026, 10), 400, {12: 800}))
    idx12 = demand.seasonal_index(own12, k30, ds.settings())
    check("Ф8: C6 — рівно 12 власних місяців: усі 12 (як 1.17)", idx12 and near(idx12[12], 800 / (4800 / 12 + 400 / 12), 1e-6),
          str(idx12 and idx12.get(12)))
    own23 = ds.item(93092, ds.history((2024, 12), (2026, 10), 300, {1: 900}))    # 23 міс. → 12
    idx23 = demand.seasonal_index(own23, k30, ds.settings())
    mean23 = (11 * 300 + 900) / 12   # листопад 2025 – жовтень 2026: січень 2026 = 900
    check("Ф8: C6 — 23 власних місяці → останні 12 (k = 1), січень = 900 / 400", idx23 and near(idx23[1], 900 / mean23, 1e-9),
          str(idx23 and idx23.get(1)))

    # тренд при ly_years=2: історія 30 міс.; рівні: 2 роки тому 100, торік 150, зараз 200 (останні 3 міс.)
    hist30 = {}
    for ym in k30:
        yrs_back = 0
        if ym >= (2025, 11): hist30[ym] = 200
        elif ym >= (2024, 11): hist30[ym] = 150
        else: hist30[ym] = 100
    it30 = ds.item(93093, hist30, stock=0)
    s30 = ds.settings(method="ly_month", ly_years=2)
    m30 = demand.Demand(s30, today, k30)
    t2, has2 = m30._trend(it30)
    s30a = ds.settings(method="ly_month", ly_years=1)
    m30a = demand.Demand(s30a, today, k30)
    t1, has1 = m30a._trend(it30)
    # recent = авг–жов 2026 (3 × 200 = 600); торік — авг–жов 2025 (3 × 150 = 450); позаторік — авг–жов 2024 (3 × 100 = 300)
    check("Ф8: ly_years=2 — тренд проти середнього двох років: 600 / 375 = 1,6 (1.17: 600 / 450 = 1,333)",
          has2 and near(t2, 1.6, 1e-9) and m30.years == 2, str((t2, m30.years)))
    check("Ф8: ly_years=1 — тренд проти минулого року без змін: 600 / 450", has1 and near(t1, 600 / 450, 1e-9), str(t1))
    ser2 = by_month(m30.series(it30, [(2026, 11)]))[(2026, 11)]
    # база листопада = середнє (лист. 2025 = 200, лист. 2024 = 150) = 175; × 1,6 = 280
    check("Ф8: прогноз ly_month = база (середнє двох років) × тренд = 175 × 1,6 = 280", near(ser2["kg"], 280, 1e-6), str(ser2))
    k26t = ds.month_range((2024, 9), (2026, 10))
    it26t = ds.item(93094, {ym: (200 if ym >= (2025, 11) else 150 if ym >= (2024, 11) else 100) for ym in k26t})
    m26t = demand.Demand(ds.settings(method="ly_month", ly_years=2), today, k26t)
    t26, h26 = m26t._trend(it26t)
    check("Ф8: ly_years=2, історії для другого року в місяцях тренду немає (26 міс.) — тренд лише за торішнім (як 1.17)",
          h26 and near(t26, 600 / 450, 1e-9) and m26t.years == 2, str((t26, m26t.years)))
    rows8 = dict(demand.describe_rows(demand.Demand(s30, today, k30).summary() | {"fallback": "avg"}, s30))
    check("Ф8: describe_rows — «Коефіцієнт тренду»: «середнього двох минулих років (як база)»",
          "середнього двох минулих років (як база)" in rows8.get("Коефіцієнт тренду", ""), str(rows8))

    n_fail = sum(1 for _, ok in RESULTS if not ok)
    print(f"\nРАЗОМ: {len(RESULTS) - n_fail}/{len(RESULTS)} PASS (синтетичні дані)")
    return 1 if n_fail else 0


if __name__ == "__main__":
    sys.exit(main())
