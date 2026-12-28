"""Прогнозний план закупівель (SSOT правил — settings.purchase_forecast і settings.lead_times).

Метод «баланс запасу» по кожному коду ТМЦ:
- споживання/міс = середнє списання за avg_months повних місяців перед місяцем звіту (порожній місяць = 0);
- запас на початок = «Остаток … Кол-во» із Залишків;
- надходження = відкриті партії файла заявок за очікуваною датою приходу (у дорозі / склад постачальника /
  у виробництві / заявка);
- по місяцях горизонту (поточний — пропорційно днях, що лишилися): кінець = початок + надходження − споживання;
- якщо кінець < страховий запас (safety_months × споживання) — рекомендована заявка на нестачу; потрібна дата
  приходу = 1-ше число місяця (поточний — сьогодні); дата заявки (оплата 1-ї частини) = прихід − (виготовлення +
  доставка). Якщо вона вже минула — «Запізно»: заявка сьогодні, прихід пізніше потреби;
- ціна/кг — з останньої заявки цього коду (Загальна вартість / Кількість); немає — «ціну не визначено»;
- оплати: 1-ша частина — дата заявки; 2-га — дата заявки + виготовлення; залишок — дата 2-ї частини + rest_days
  (1.16.0: прогноз від оплати 2-ї частини, а не від приходу).
"""
import calendar
import datetime as dt
import math

from . import demand, readers
from . import terms as _terms      # (у build є локальна функція terms — тому псевдонім)
from foilcast import i18n as _i18n
from foilcast.i18n import _L


def _num(v):
    n, ok = readers.parse_number(v)
    return n if ok and n is not None else 0


def _add_months(y, m, k):
    m0 = m - 1 + k
    return y + m0 // 12, m0 % 12 + 1


def avg_map(items, settings, today):
    """Середнє списання за місяць по кожній позиції (ключ — str(code)) за avg_months повних місяців."""
    n_avg = max(1, int(settings.get("purchase_forecast", {}).get("avg_months", 3)))
    keys = [_add_months(today.year, today.month, -k) for k in range(n_avg, 0, -1)]
    out = {}
    for it in items:
        months = it.get("months") or {}
        out[str(it.get("code"))] = sum(demand.month_qty(months.get(k)) for k in keys) / n_avg
    return out


def foil_spec(name, settings):
    """C5: «товщина AL × ширина» з назви, напр. «Фольга 20 АL 650 мм CN» -> ("20 AL × 650 мм", 20.0, 650.0)."""
    import re
    cs = settings.get("consolidation", {})
    t_re = cs.get("thickness_regex", r"(\d+(?:[.,]\d+)?)\s*(?:мкм|mkm|мк)?\s*[AАaа][LlЛл]")
    w_re = cs.get("width_regex", r"(\d{2,4}(?:[.,]\d+)?)\s*мм")
    txt = readers.norm_text(name)
    mt, mw = re.search(t_re, txt), re.search(w_re, txt)
    if not mt or not mw:
        return None, None, None
    t = float(mt.group(1).replace(",", "."))
    w = float(mw.group(1).replace(",", "."))
    return _L("{t:g} AL × {w:g} мм", t=t, w=w), t, w


def seasonal_index(it, span, settings):
    """C6: індекс сезонності (SSOT — engine/demand.py; залишено для сумісності)."""
    return demand.seasonal_index(it, span, settings)


def pick_lead(members, active):
    """1.18.0 Ф6: код специфікації, чий постачальник (строки, мін. партія) береться для всієї групи — код зі свіжішою
    заявкою СЕРЕД АКТИВНИХ (не skip); немає таких — будь-який код групи із заявкою; немає заявок — перший активний."""
    def key(c):
        lo = c["lo"]
        return ((lo or {}).get("date") or dt.date.min, (lo or {}).get("row") or 0)
    for pool in (active, members):
        with_lo = [c for c in pool if c["lo"]]
        if with_lo:
            return max(with_lo, key=key)
    return active[0] if active else members[0]


def _new_by(tr):
    """1.18.0 Ф2: рекомендовані заявки за місяцем фактичного приходу {«Місяць РРРР»: кг} (лише в межах горизонту)."""
    return {t["month"]: t["new"] for t in tr if t["new"]}


def _alloc(total, shares):
    """Ціле total кг -> частки за shares (найбільші залишки; сума = total)."""
    tot = sum(shares)
    if tot <= 0:
        shares, tot = [1.0] * len(shares), float(len(shares))
    raw = [total * x / tot for x in shares]
    out = [math.floor(x) for x in raw]
    rest = int(round(total - sum(out)))
    for j in sorted(range(len(raw)), key=lambda j: (-(raw[j] - out[j]), j))[:max(0, rest)]:
        out[j] += 1
    return out


def build(items, settings, today, month_names, price_log=None, suppliers=None, month_keys=None, lead_rules=None):
    pf = settings.get("purchase_forecast", {})
    lt0 = settings.get("lead_times", {})
    n_avg = max(1, int(pf.get("avg_months", 3)))
    safety_m = float(pf.get("safety_months", 1))
    safety_basis = pf.get("safety_basis", "avg")
    horizon = max(1, int(pf.get("horizon_months", 6)))
    min_batch0 = float(pf.get("min_batch_kg", 0) or 0)
    review_m = max(1, min(6, int(pf.get("review_months", 2) or 1)))
    level_mode = pf.get("level", "code")
    s1, s2, s3 = (list(pf.get("shares", [20, 60, 20])) + [0, 0, 0])[:3]
    kg_units = {readers.norm_header(u) for u in settings.get("unit_kg", ["@@UNIT@@", "kg", ""])}
    suppliers = suppliers or {}
    # 1.17.0: прогноз списання по місяцях — engine/demand.py (метод, тренд, запасний метод)
    model = demand.Demand(settings, today, month_keys)
    span = model.span  # останні повні місяці: без поточного (неповного) місяця

    avg_keys = [_add_months(today.year, today.month, -k) for k in range(n_avg, 0, -1)]
    horizon_keys = [_add_months(today.year, today.month, k) for k in range(horizon)]
    share_keys = [_add_months(today.year, today.month, -k) for k in range(12, 0, -1)]
    label = lambda ym: _i18n.month_label(month_names, ym[0], ym[1])
    last_order = {}
    for rec in sorted(price_log or [], key=lambda r: (r.get("date") or dt.date.min, r.get("row") or 0)):
        last_order[str(rec["code"])] = rec

    def prep(it):
        """Дані коду: прогноз списання, запас, надходження, постачальник, ціна. skip — код не прогнозується."""
        dem = model.series(it, horizon_keys)
        m_series = [m["kg"] for m in dem["months"]]
        if dem["method"] == "avg":
            skip = dem["base"] <= 0 and dem["avg"] <= 0
        else:
            skip = dem["avg"] <= 0 and not any(x > 0 for x in m_series)
        unit = readers.norm_header(it.get("unit"))
        batches = it.get("batches") or []
        lo = last_order.get(str(it.get("code")))
        sup_name = (lo or {}).get("supplier")
        sup = suppliers.get(sup_name.casefold()) if sup_name else None
        arrivals = demand.batch_arrivals(it)   # 1.18.0 Ф4: SSOT з «Запасу вистачить, днів»
        incoming_total = sum(q for k, q in arrivals.items() if k <= horizon_keys[-1])
        cur = "USD"
        if lo:
            price = lo["price"]
            cur = lo.get("currency") or "USD"
        else:
            priced = sorted([b for b in batches if b.get("price")], key=lambda b: (b.get("date_req") or dt.date.min))
            price = priced[-1]["price"] if priced else None
            cur = (priced[-1].get("currency") if priced else None) or "USD"
        status_price = ""
        if price is None:
            status_price = _L("ціну не визначено")
        elif unit not in kg_units:
            status_price = _L("од. виміру «{p1}» не @@UNIT@@ — суму не пораховано", p1=it.get('unit'))
            price = None
        months = it.get("months") or {}
        return {"it": it, "dem": dem, "m_series": m_series, "skip": skip, "unit_kg": unit in kg_units,
                "stock": _num(it.get("ost_qty")), "arrivals": arrivals, "incoming": incoming_total,
                "lo": lo, "sup_name": sup_name, "sup": sup, "price": price, "status_price": status_price,
                "cur": cur, "flt": folder_lt(it),
                "spec": foil_spec(it.get("name"), settings),
                "w12": sum(demand.month_qty(months.get(k)) for k in share_keys)}

    from . import exceptions as _ex

    def folder_lt(it):
        r = _ex.match_lead(it.get("group"), lead_rules, settings.get("group_separator", " - "),
                           it.get("code")) if lead_rules else None
        return {k: r[k] for k in ("production_days", "transit_days") if r and r.get(k)}

    def terms(sup, flt=None):
        # 1.21.0: пріоритет строків — шаблон виключень (код → папка) → постачальник → типові (50 + 60)
        lt = dict(lt0)
        if sup:
            lt.update(sup.get("lead") or {})
        lt.update(flt or {})
        prod_d, transit_d, rest_d = (int(lt.get("production_days", 50)), int(lt.get("transit_days", 60)),
                                     int(lt.get("rest_days", 60)))
        return prod_d, transit_d, rest_d, float((sup or {}).get("min_batch") or min_batch0 or 0)

    def balance(stock, arrivals, m_series, prod_d, transit_d, min_batch):
        """Баланс фізичного запасу по місяцях -> (траєкторія, заявки).

        1.18.0 Ф3: одна заявка покриває цикл review_months місяців.
        - Прохід по фізичному запасу (Ф2): існуючі партії — у місяці свого приходу, рекомендовані — теж.
        - Перший місяць i, де запас на кінець < страхового, — момент дефіциту. Дата заявки = потрібна дата − строк;
          минула — «Запізно», заявка сьогодні, прихід = сьогодні + строк (місяць j ≥ i).
        - Заявка покриває місяці i … last, last = max(i, j) + review_months − 1: місяці до приходу (запізніла заявка —
          усі місяці дефіциту з тим самим приходом об'єднано) + review_months місяців від приходу.
        - Кількість = max(страховий − прогнозний запас без цієї заявки) по місяцях від приходу до last (для рівного
          списання — на кінець last: Σ списання i…last + страховий − запас на початок i − надходження), округлення
          вгору, потім кратність min_batch (один раз). ≤ 0 — дефіцит покриє вже замовлена партія, заявки немає.
        - Наступна перевірка — з місяця last + 1. Місяці за горизонтом — прогнозом останнього місяця горизонту.
        """
        lead = dt.timedelta(days=prod_d + transit_d)
        H = len(horizon_keys)
        idx = {ym: i for i, ym in enumerate(horizon_keys)}
        level0 = stock + sum(q for k, q in arrivals.items() if k < horizon_keys[0])
        tail = [m_series[-1] if m_series else 0] * (review_m + 36)
        ext_series = list(m_series) + tail
        ext_keys = [_add_months(horizon_keys[0][0], horizon_keys[0][1], k) for k in range(len(ext_series))]
        ext_idx = {ym: i for i, ym in enumerate(ext_keys)}
        cons_l, safety_l = [], []
        for i, ym in enumerate(ext_keys):
            dim = calendar.monthrange(*ym)[1]
            cons_l.append(ext_series[i] * ((dim - today.day + 1) / dim if i == 0 else 1))
            safety_l.append(demand.safety_level(ext_series, i, safety_m, safety_basis))
        arr_l = [arrivals.get(ym, 0) for ym in ext_keys]
        new_l = [0] * len(ext_keys)

        def ends():
            out, lv = [], level0
            for k in range(len(ext_keys)):
                lv = lv + arr_l[k] + new_l[k] - cons_l[k]
                out.append(lv)
            return out

        events, i = [], 0
        while i < H:
            e = ends()
            if e[i] >= safety_l[i]:
                i += 1
                continue
            ym = horizon_keys[i]
            need_date = today if i == 0 else dt.date(ym[0], ym[1], 1)
            order = need_date - lead
            late = order < today
            if late:
                order = today
            arrival = order + lead
            a_ym = (arrival.year, arrival.month)
            j = ext_idx.get(a_ym, len(ext_keys) - 1)
            last = min(max(i, j) + review_m - 1, len(ext_keys) - 1)
            # мінімум, щоб від приходу до кінця циклу запас не опускався нижче страхового
            need = max(safety_l[k] - e[k] for k in range(j, last + 1)) if j <= last else 0
            if need <= 0:
                # нова заявка прийде пізніше, ніж закінчиться дефіцит (його покриє вже замовлена партія): заявка
                # не допоможе — дефіцит до приходу видно в «Графіку запасу» (запас нижче страхового)
                i = last + 1
                continue
            need = math.ceil(round(need, 9))
            if min_batch > 0:
                need = math.ceil(need / min_batch) * min_batch
            need = max(int(need), 0)
            start = (e[i - 1] if i else level0) + 0
            new_l[j] += need
            events.append({"i": i, "ym": ym, "need": need, "need_date": need_date, "order": order,
                           "arrival": arrival, "arrival_ym": a_ym, "late": late, "start": start,
                           "last": last, "last_ym": ext_keys[last], "covers": last - i + 1})
            i = last + 1
        # траєкторія горизонту: «без нових» — лише існуючі партії; «з рекомендованими» — плюс рекомендовані
        # у місяці приходу (прихід за горизонтом не показано)
        tr, phys, no = [], level0, level0
        phys_end = []
        for k, ym in enumerate(horizon_keys):
            start = phys
            phys = phys + arr_l[k] + new_l[k] - cons_l[k]
            no = no + arr_l[k] - cons_l[k]
            phys_end.append(phys)
            tr.append({"month": label(ym), "start": round(start, 3), "arrivals": round(arr_l[k], 3),
                       "consumption": round(cons_l[k], 3), "new": new_l[k], "end_no": round(no, 3),
                       "end_with": round(phys, 3), "safety": round(safety_l[k], 3)})
        for ev in events:
            # мінімальний фізичний запас на кінець місяців від місяця потреби до місяця перед приходом;
            # прихід у місяці потреби — нестачі немає (None)
            j_end = idx.get(ev["arrival_ym"], H)
            win = phys_end[ev["i"]:j_end]
            ev["shortfall"] = round(min(win), 3) if win else None
            ev["beyond"] = ev["arrival_ym"] not in idx
        return tr, events

    def make_row(c, ev, qty, prod_d, rest_d, sup_name, extra=None):
        it, dem, i = c["it"], c["dem"], ev["i"]
        dm = dem["months"][i]
        price = c["price"]
        amount = round(qty * price, 2) if price is not None else None
        order = ev["order"]
        pays = [(_L("Аванс {s1:g}%", s1=s1), order, s1), (_L("Аванс {s2:g}%", s2=s2), order + dt.timedelta(days=prod_d), s2),
                (_L("Залишок {s3:g}%", s3=s3), order + dt.timedelta(days=prod_d + rest_d), s3)]
        row = {
            "code": it.get("code"), "name": it.get("name"), "group": it.get("group"), "unit": it.get("unit"),
            "avg": round(c["m_series"][i], 3), "stock": c["stock"], "incoming": c["incoming"],
            "month": label(ev["ym"]),
            "month_range": label(ev["ym"]) + (f" – {label(ev['last_ym'])}" if ev["covers"] > 1 else ""),
            "covers": ev["covers"], "level_before": round(ev["start"], 3), "need_date": ev["need_date"],
            "order_date": order, "arrival": ev["arrival"], "shortfall": ev.get("shortfall"), "qty": qty, "price": price, "amount": amount,
            "currency": c.get("cur") or "USD",
            "status": (_L("Запізно — заявку потрібно було подати раніше") if ev["late"] else _L("Вчасно"))
                      + (f"; {c['status_price']}" if c["status_price"] else ""),
            "late": ev["late"], "supplier": sup_name, "spec": c["spec"][0],
            "seasonal": bool(dem["idx"]) and dm["method"] == "avg",
            "method": dm["method"], "base_label": dm["base"], "ly_kg": dm["ly_kg"],
            "trend": dm["trend"], "capped": dm["capped"], "fallback": dm["fallback"] or dem["fallback"],
            "avg_hist": round(dem["avg"], 3),
            "method_label": demand.method_label(dm["method"], dm["fallback"] or dem["fallback"]),
            "level": "code",
            "p": [(t, d, round(amount * sh / 100, 2) if amount is not None else None) for t, d, sh in pays],
        }
        row.update(extra or {})
        rows.append(row)
        if amount is not None:
            # 1.21.0: без 3-ї частини (напр. 50/50) 2-га частина — завершальна оплата
            # 1.23.0: нейтральні назви видів; фактичні частки — у «Частка, %» (примітка в «Оплати_список»)
            type_ids = ["adv1", "rest" if not s3 else "adv2", "rest"]
            for (t, d, a), type_id_, sh_ in zip(row["p"], type_ids, (s1, s2, s3)):
                base_title = _terms.label("part." + type_id_)
                if a:
                    payments.append({"share": sh_, "shares": f"{s1:g} / {s2:g} / {s3:g}",
                                     "share_src": _L("прогноз (типові / постачальник)"), "type": base_title, "type_id": type_id_, "plan": d, "code": row["code"], "name": row["name"],
                                     "qty": qty, "sum": a, "state": _terms.S_FORECAST, "date_req": order,
                                     "row": None, "forecast": _L("так"), "source": _terms.SRC_FORECAST,
                                     "supplier": sup_name or _L("(прогноз)"), "currency": row["currency"]})

    def code_info(c):
        dem = c["dem"]
        capped, seen_c = [], set()
        for m in dem["months"]:
            for (k, orig, cap_v) in m.get("capped_info") or []:
                if k not in seen_c:
                    seen_c.add(k)
                    capped.append((label(k), orig, cap_v))
        return {"code": c["it"].get("code"), "name": c["it"].get("name"), "method": dem["method"],
                "fallback": dem["fallback"], "capped": capped,
                "no_ly_months": [label(m["month"]) for m in dem["months"] if m["fallback"] == "no_ly_month"]}

    rows, payments, traj, seasonal_codes = [], [], {}, 0
    prepared = [prep(it) for it in items]
    # 1.17.0 етап 5: level=spec — коди з однаковою специфікацією «товщина × ширина» (кг) рахуються разом
    groups, order_keys = {}, []
    for c in prepared:
        key = None
        if level_mode == "spec" and c["spec"][0] and c["unit_kg"]:
            key = ("spec", c["spec"][0])
        else:
            key = ("code", id(c))
        if key not in groups:
            groups[key] = []
            order_keys.append(key)
        groups[key].append(c)
    lvl = {"mode": level_mode, "groups": 0, "codes_in_groups": 0, "no_spec": 0, "single": 0}
    # 1.18.0 Ф5: повний цикл закупівлі (виготовлення + доставка) кожного коду — для порогів кольору днів запасу.
    # Строки постачальника (останньої заявки коду), без постачальника — типові lead_times.
    lead_map = {}
    spec_groups, spec_price_gaps = {}, []   # 1.18.0 Ф6: група специфікації -> статус / дні / повнота ціни

    def put_lead(c, sup, sup_name):
        p_, t_, _r, _b = terms(sup, c.get("flt"))
        lead_map[str(c["it"].get("code"))] = {"days": p_ + t_, "supplier": sup_name if sup else None}

    for c in prepared:
        put_lead(c, c["sup"], c["sup_name"])
    for key in order_keys:
        members = groups[key]
        active = [c for c in members if not c["skip"]]
        if not active:
            continue
        if key[0] == "code" or len(members) == 1:
            c = members[0]
            if level_mode == "spec":
                if key[0] == "code":
                    lvl["no_spec"] += 1
                else:
                    lvl["single"] += 1
            dem, m_series = c["dem"], c["m_series"]
            if dem["method"] == "avg" and dem["idx"]:
                seasonal_codes += 1
            prod_d, transit_d, rest_d, min_batch = terms(c["sup"], c.get("flt"))
            tr, events = balance(c["stock"], c["arrivals"], m_series, prod_d, transit_d, min_batch)
            for ev in events:
                make_row(c, ev, ev["need"], prod_d, rest_d, c["sup_name"])
            traj_avg = dem["base"] if dem["method"] == "avg" else sum(m_series) / len(m_series)
            traj[str(c["it"].get("code"))] = dict(code_info(c), avg=traj_avg, rows=tr, arrivals_new=_new_by(tr),
                                                  lead_days=prod_d + transit_d,
                                                  deficit=any(t["end_no"] < t["safety"] for t in tr))
            continue
        # специфікація з кількох кодів: попит і баланс — сумою; заявка ділиться за часткою списання за 12 міс.
        spec = key[1]
        lvl["groups"] += 1
        lvl["codes_in_groups"] += len(members)
        for c in active:
            if c["dem"]["method"] == "avg" and c["dem"]["idx"]:
                seasonal_codes += 1
        g_series = [sum(c["m_series"][i] for c in active) for i in range(len(horizon_keys))]
        g_stock = sum(c["stock"] for c in members)
        g_arr = {}
        for c in members:
            for k, q in c["arrivals"].items():
                g_arr[k] = g_arr.get(k, 0) + q
        g_incoming = sum(c["incoming"] for c in members)
        lead_c = pick_lead(members, active)
        sup_name = lead_c["sup_name"]
        prod_d, transit_d, rest_d, min_batch = terms(lead_c["sup"], lead_c.get("flt"))
        for c in members:   # специфікація замовляється одним постачальником — його строк для всіх кодів групи
            put_lead(c, lead_c["sup"], sup_name)
        tr, events = balance(g_stock, g_arr, g_series, prod_d, transit_d, min_batch)
        # 1.18.0 Ф6: група — одна на всіх кодів: перша заявка (статус) і дні запасу за траєкторією групи
        first_ev = events[0] if events else None
        g_days, g_beyond = demand.forward_days(g_stock, g_series, today, horizon_keys, g_arr)
        ginfo = {"spec": spec, "codes": [str(c["it"].get("code")) for c in members],
                 "supplier_code": lead_c["it"].get("code"), "days": g_days, "beyond": g_beyond,
                 "first": ({"order_date": first_ev["order"], "month_range": label(first_ev["ym"]), "late": first_ev["late"],
                            "need": first_ev["need"]} if first_ev else None)}
        for c in members:
            spec_groups[str(c["it"].get("code"))] = ginfo
        shares = [c["w12"] for c in members]
        eq = sum(shares) <= 0
        tot = sum(shares) or len(members)
        codes_txt = ", ".join(str(c["it"].get("code")) for c in members)
        for ev in events:
            for c, q, sh in zip(members, _alloc(ev["need"], shares), (shares if not eq else [1] * len(members))):
                if q <= 0:
                    continue
                make_row(c, ev, q, prod_d, rest_d, sup_name,
                         {"level": "spec", "stock": g_stock, "incoming": g_incoming,
                          "share": sh / tot, "share_equal": eq, "spec_need": ev["need"], "spec_codes": codes_txt,
                          "spec_supplier_code": lead_c["it"].get("code")})
        got = {r_["code"] for r_ in rows if r_.get("spec_codes") == codes_txt}
        nop = [str(c["it"].get("code")) for c in members if c["it"].get("code") in got and c["price"] is None]
        if nop:
            spec_price_gaps.append({"spec": spec, "codes": nop, "with_rows": sorted(str(x) for x in got)})
        traj["spec:" + spec] = {"code": spec, "name": _L("специфікація: {codes_txt}", codes_txt=codes_txt),
                                "avg": sum(g_series) / len(g_series), "rows": tr, "method": None,
                                "arrivals_new": _new_by(tr), "lead_days": prod_d + transit_d,
                                "fallback": None, "capped": [], "no_ly_months": [],
                                "members": [code_info(c) for c in active],
                                "deficit": any(t["end_no"] < t["safety"] for t in tr)}
    rows.sort(key=lambda r: (r["order_date"], str(r["code"])))
    ss = settings.get("seasonality", {})
    summary = model.summary()
    summary["level"] = lvl
    return {"rows": rows, "payments": payments, "avg_months": [label(k) for k in avg_keys],
            "horizon": [label(k) for k in horizon_keys], "traj": traj, "lead_days": lead_map,
            "spec_groups": spec_groups, "spec_price_gaps": spec_price_gaps,
            "demand": summary, "demand_text": model.describe(), "level": lvl,
            # 1.17.0 етап 6: точність методів на історії (WAPE) — лише рекомендація, метод не перемикається
            "backtest": demand.backtest(items, settings, today, month_keys,
                                        spec_of=lambda it: foil_spec(it.get("name"), settings)[0],
                                        is_kg=lambda it: readers.norm_header(it.get("unit")) in kg_units),
            "seasonality": {"active": seasonal_codes > 0, "codes": seasonal_codes, "history": len(span),
                            "min_months": int(ss.get("min_months", 12)), "enabled": ss.get("enabled", True)},
            "params": {
                "avg_months": n_avg, "safety_months": safety_m, "safety_basis": safety_basis,
                "horizon_months": horizon, "min_batch_kg": min_batch0, "level": level_mode,
                "review_months": review_m,
                "shares": (s1, s2, s3), "production_days": int(lt0.get("production_days", 50)),
                "transit_days": int(lt0.get("transit_days", 60)), "rest_days": int(lt0.get("rest_days", 60))}}


def _write_backtest(ws, bt, r, settings, font, bold, hdr_fill, center, border):
    """1.17.0 етап 6: блок «Точність методів» (WAPE на історії). Повертає наступний вільний рядок."""
    from openpyxl.styles import Font, PatternFill
    from . import notes
    if not bt:
        return r
    c0 = ws.cell(r, 1, _L("Точність методів"))
    c0.font = Font(name="Arial", size=10, bold=True, color="1F3864")
    notes.put(c0, notes.FORECAST["backtest"], height=170)
    if bt["status"] != "ok":
        ws.cell(r, 2, bt["text"]).font = font
        return r + 2
    rows = demand.backtest_rows(bt, settings["month_names"])
    for i, (a, b) in enumerate(rows, start=r + 1):
        ws.cell(i, 1, a).font = bold
        ws.cell(i, 2, b).font = font
    r = r + len(rows) + 1
    good = PatternFill("solid", start_color="C6EFCE")
    head = [_L("Метод"), _L("WAPE загалом"), _L("Факт, @@UNIT@@"), _L("Σ |факт − прогноз|, @@UNIT@@"), _L("Примітка")]
    for k, t in enumerate(head, 1):
        c = ws.cell(r, k, t)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, border
    for m in demand.METHODS:
        r += 1
        x = bt["methods"][m]
        note = ", ".join(t for t, on in ((_L("рекомендовано"), m == bt["best"]), (_L("обрано зараз"), m == bt["current"]))
                         if on)
        for k, v in enumerate([demand.METHOD_TITLES[m], x["wape"], x["actual"], x["abs"], note], 1):
            c = ws.cell(r, k, v)
            c.font, c.border = font, border
        ws.cell(r, 2).number_format = "0.0%"
        ws.cell(r, 3).number_format = ws.cell(r, 4).number_format = "#,##0"
        if m == bt["best"]:
            for k in range(1, len(head) + 1):
                ws.cell(r, k).fill = good
    r += 2
    ws.cell(r, 1, _L("Точність за специфікаціями")).font = bold
    r += 1
    head = [_L("Специфікація"), _L("Кодів"), _L("Факт, @@UNIT@@")] + [f"WAPE: {demand.METHOD_TITLES[m]}" for m in demand.METHODS] \
        + [_L("Найкращий метод")]
    for k, t in enumerate(head, 1):
        c = ws.cell(r, k, t)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, border
    for sp in bt["specs"]:
        r += 1
        vals = [sp["spec"], sp["codes"], sp["actual"]] + [sp["wape"][m] for m in demand.METHODS] \
            + [demand.METHOD_TITLES[sp["best"]] if sp["best"] else "—"]
        for k, v in enumerate(vals, 1):
            c = ws.cell(r, k, v)
            c.font, c.border = font, border
            if 4 <= k < 4 + len(demand.METHODS):
                c.number_format = "0.0%"
                if sp["best"] and demand.METHODS[k - 4] == sp["best"]:
                    c.fill = good
        ws.cell(r, 3).number_format = "#,##0"
    return r + 2


def write(wb, fc, settings, days_map=None, sys_today=None):
    """Лист «Прогноз закупівель»: параметри, підсумок за місяцями заявок, рекомендовані заявки."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from . import notes
    pf = settings.get("purchase_forecast", {})
    ws = wb.create_sheet(pf.get("sheet", "Прогноз закупівель"))
    font, bold = Font(name="Arial", size=9), Font(name="Arial", size=9, bold=True)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", start_color="F2F2F2")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    p = fc["params"]
    ws.cell(1, 1, _L("ПРОГНОЗ ЗАКУПІВЕЛЬ (рекомендовані заявки на основі списання; змінювати параметри — "
            "settings.json → purchase_forecast / lead_times)")).font = Font(name="Arial", size=11, bold=True)
    params = [
        (_L("Середнє списання за місяці"), ", ".join(fc["avg_months"])),
        (_L("Страховий запас, міс. споживання"),
         f'{p["safety_months"]:g} × ' + (_L("прогноз наступних місяців (місяць потреби й далі)")
                                        if p.get("safety_basis") == "forecast" else _L("прогноз того самого місяця"))),
        (_L("Горизонт, міс."), f'{p["horizon_months"]} ({fc["horizon"][0]} – {fc["horizon"][-1]})'),
        (_L("Строки, дн.: виготовлення / доставка / оплата залишку після 2-ї частини авансу"),
         _L("{p1} / {p2} / {p3} (від заявки до приходу — {p4} дн.)", p1=p["production_days"], p2=p["transit_days"], p3=p["rest_days"], p4=p["production_days"] + p["transit_days"])),
        (_L("Частки авансу для нових заявок, %"), " / ".join(f"{x:g}" for x in p["shares"])),
        (_L("Мінімальна партія, @@UNIT@@"), p["min_batch_kg"] or _L("немає")),
        (_L("Одна заявка — на скільки місяців наперед"), _L("{p1} міс. споживання від приходу партії (запізніла заявка — ще й усі місяці до "
            "приходу); «Налаштування» → «Одна заявка — на скільки місяців наперед»", p1=p.get("review_months", 1))),
        (_L("Умови постачальника"), _L("строки й мінімальна партія — з листа «Постачальники» файла заявок за постачальником "
            "останньої заявки коду; якщо його немає — типові")),
        (_L("Сезонність"), (_L("застосовано для {p1} позицій (історія {p2} міс.)", p1=fc['seasonality']['codes'], p2=fc['seasonality']['history'])) if fc["seasonality"]["active"] else
         (_L("не застосовано: історія списань {p1} міс., потрібно ≥ {p2} (увімкнеться автоматично)", p1=fc['seasonality']['history'], p2=fc['seasonality']['min_months']) if fc["seasonality"]["enabled"]
          else _L("вимкнено в settings.json"))),
    ]
    # 1.17.0 етап 4: параметри методу — з того самого SSOT, що й «Умови_обробки» (demand.describe_rows)
    params += demand.describe_rows(fc["demand"], settings)
    for i, (a, b) in enumerate(params, start=2):
        ws.cell(i, 1, a).font = bold
        ws.cell(i, 2, b).font = font
    r = len(params) + 3
    r = _write_backtest(ws, fc.get("backtest"), r, settings, font, bold, hdr_fill, center, border)
    # Підсумок за місяцем подання заявки
    ws.cell(r, 1, _L("Підсумок за місяцем заявки")).font = bold
    for k, t in enumerate((_L("Місяць заявки"), _L("Заявок"), _L("Кількість, @@UNIT@@"), _L("Сума, $"), _L("З них запізно")), 1):
        c = ws.cell(r + 1, k, t)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, border
    months = {}
    for row in fc["rows"]:
        key = (row["order_date"].year, row["order_date"].month)
        m = months.setdefault(key, [0, 0, {}, 0])
        m[0] += 1
        m[1] += row["qty"]
        cur_ = row.get("currency") or "USD"
        m[2][cur_] = m[2].get(cur_, 0) + (row["amount"] or 0)
        m[3] += 1 if row["late"] else 0
    names = settings["month_names"]
    rr = r + 2
    for key in sorted(months):
        m = months[key]
        from .analytics import money_text
        amt = m[2].get("USD", 0) if set(m[2]) <= {"USD"} else money_text(m[2], 2)
        vals = [_i18n.month_label(names, key[0], key[1]), m[0], m[1], amt, m[3]]
        for k, v in enumerate(vals, 1):
            c = ws.cell(rr, k, v)
            c.font, c.border = font, border
        ws.cell(rr, 3).number_format = "#,##0"
        ws.cell(rr, 4).number_format = "#,##0.00"
        rr += 1
    if not months:
        ws.cell(rr, 1, _L("Рекомендованих заявок немає: запасу й замовленого вистачає на горизонт")).font = font
        rr += 1
    # C5: зведення за товщиною / шириною — одна заявка на кілька схожих кодів
    if settings.get("consolidation", {}).get("enabled", True) and fc["rows"]:
        rr += 1
        c0 = ws.cell(rr, 1, _L("Зведено за товщиною / шириною (одна заявка на схожі коди)"))
        c0.font = bold
        notes.put(c0, _L("Рекомендовані заявки, згруповані за специфікацією з назви (товщина AL × ширина мм) "
            "і місяцем заявки: можна оформити одну заявку постачальнику на кілька кодів "
            "однакової фольги. «не розпізнано» — у назві немає «… AL» або «… мм»."))
        rr += 1
        chead = (_L("Специфікація"), _L("Місяць заявки"), _L("Найраніша дата заявки"), _L("Кодів"), _L("Коди"), _L("Кількість, @@UNIT@@"),
                 _L("Сума, $"), _L("З них запізно"), _L("Примітка"))
        for k, t in enumerate(chead, 1):
            c = ws.cell(rr, k, t)
            c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, border
        groups = {}
        for row in fc["rows"]:
            key = (row.get("spec") or _L("не розпізнано"), row["order_date"].year, row["order_date"].month) + \
                ((() if (row.get("currency") or "USD") == "USD" else (row["currency"],)))
            g = groups.setdefault(key, {"date": row["order_date"], "codes": [], "qty": 0, "amount": 0, "late": 0,
                                        "noprice": []})
            if row["amount"] is None and str(row["code"]) not in g["noprice"]:
                g["noprice"].append(str(row["code"]))
            g["date"] = min(g["date"], row["order_date"])
            if str(row["code"]) not in g["codes"]:
                g["codes"].append(str(row["code"]))
            g["qty"] += row["qty"]
            g["amount"] += row["amount"] or 0
            g["late"] += 1 if row["late"] else 0
        for key_, g in sorted(groups.items(), key=lambda kv: (kv[1]["date"], kv[0][0])):
            spec, y, m = key_[:3]
            if len(key_) > 3:
                spec = f"{spec} ({key_[3]})"
            rr += 1
            # 1.18.0 Ф6: частина кодів без ціни — сума неповна (не нуль і не «все пораховано»)
            partial = bool(g["noprice"]) and len(g["noprice"]) < len(g["codes"])
            vals = [spec, _i18n.month_label(names, y, m), g["date"], len(g["codes"]), ", ".join(g["codes"]), g["qty"],
                    g["amount"], g["late"],
                    (_L("сума неповна: немає ціни для {p1}", p1=', '.join(g['noprice'])) if partial else
                     (_L("суми немає: ціну не визначено") if g["noprice"] else None))]
            for k, v in enumerate(vals, 1):
                c = ws.cell(rr, k, v)
                c.font, c.border = font, border
            ws.cell(rr, 3).number_format = _i18n.xl_date()
            ws.cell(rr, 6).number_format = "#,##0"
            ws.cell(rr, 7).number_format = "#,##0.00"
            if g["noprice"]:
                ws.cell(rr, 7).fill = PatternFill("solid", start_color="FFEB9C")
                ws.cell(rr, 9).font = Font(name=font.name, size=font.size, color="7F6000")
            if len(g["codes"]) > 1:
                ws.cell(rr, 1).fill = PatternFill("solid", start_color="E2EFDA")
        rr += 1
    # Таблиця рекомендацій
    hr = rr + 2
    head = [("code", _L("Внутренний код ТМЦ"), 11), ("name", _L("Наименование"), 40), ("group", _L("Группа ТМЦ"), 30),
            ("unit", _L("Ед."), 6), ("avg_hist", _L("Сер. списання / міс"), 12),
            ("avg", _L("Прогноз списання / міс"), 12), ("method_label", _L("Метод (факт.)"), 24),
            ("base_label", _L("База МР"), 22), ("ly_kg", _L("Списання МР, @@UNIT@@"), 12), ("trend", _L("Коеф. тренду"), 9),
            ("capped", _L("Обмежено тираж"), 10), ("stock", _L("Залишок"), 12),
            ("incoming", _L("Очікується надходжень"), 12), ("month_range", _L("Місяць дефіциту"), 18),
            ("covers", _L("Покриває, міс."), 9),
            ("level_before", _L("Запас на початок місяця"), 12), ("need_date", _L("Потрібна дата приходу"), 12),
            ("order_date", _L("Дата заявки (оплата 1-ї частини)"), 13), ("arrival", _L("Прихід при заявці в цю дату"), 12),
            ("shortfall", _L("Нестача до приходу, @@UNIT@@"), 12),
            ("qty", _L("Кількість до замовлення"), 12), ("price", _L("Ціна / @@UNIT@@, $"), 10), ("amount", _L("Сума (@@INT_SUPPLIER@@), $"), 15),
            ("markup", _L("@@INT_MARKUP@@, $"), 13),
            ("p0d", _L("1-ша частина: дата"), 11), ("p0", _L("1-ша частина, $"), 12), ("p1d", _L("2-га частина: дата"), 11),
            ("p1", _L("2-га частина, $"), 12), ("p2d", _L("Залишок: дата"), 11), ("p2", _L("Залишок, $"), 12),
            ("status", _L("Статус"), 40), ("supplier", _L("Постачальник (остання заявка)"), 22),
            ("spec", _L("Специфікація"), 18)]
    if not bool((settings.get("markup") or {}).get("enabled")):       # 6.0: без посередника — колонки націнки немає
        head = [(k_, (_L("Сума, $") if k_ == "amount" else t_), w_) for k_, t_, w_ in head if k_ != "markup"]
    # 1.20.0: ціна й суми — у валюті останньої заявки коду; кілька валют — колонка «Валюта», без «$» у заголовках
    if any((r.get("currency") or "USD") != "USD" for r in fc.get("rows", [])):
        head = [(k_, t_.replace(", $", ""), w_) for k_, t_, w_ in head]
        head.insert([h[0] for h in head].index("amount") + 1, ("currency", _L("Валюта"), 8))
    # 1.17.0 етап 3: дні запасу (ті самі, що в «Зведенні») і — для порівняння — за середнім, як у 1.16.0
    days_map = days_map or {}
    show_legacy = bool(pf.get("show_legacy_stock_days", True))
    if days_map:
        head.append(("days_now", _L("Запасу вистачить, днів") + (_L(" (прогноз уперед)")
                                                               if pf.get("stock_days_basis", "forecast") == "forecast"
                                                               else ""), 13))
        if show_legacy and pf.get("stock_days_basis", "forecast") == "forecast":
            head.append(("days_legacy", _L("Днів (за середнім, 1.16)"), 13))
    # 1.17.0 етап 5: рівень специфікації — частка коду в заявці на специфікацію
    if pf.get("level", "code") == "spec":
        spec_at = next(i_ for i_, h_ in enumerate(head) if h_[0] == "spec") + 1      # за ідентифікатором колонки
        head[spec_at:spec_at] = [
            ("level_lbl", _L("Рівень"), 13), ("share", _L("Частка коду, %"), 9),
            ("spec_need", _L("Заявка на специфікацію, @@UNIT@@"), 13), ("spec_codes", _L("Коди специфікації"), 22)]
    for k, (key, t, w) in enumerate(head, 1):
        c = ws.cell(hr, k, t)
        c.font, c.fill, c.alignment, c.border = bold, hdr_fill, center, border
        ws.column_dimensions[get_column_letter(k)].width = w
        notes.put(c, notes.FORECAST.get(key if key[0] != "p" or key in ("price",) else "p"))
        if key == "supplier":
            notes.put(c, _L("Постачальник останньої заявки цього коду: його строки й мінімальна партія "
            "використані в розрахунку дати заявки й кількості."))
        if key == "days_now":
            notes.put(c, _L("Та сама цифра, що в «Зведенні»: на скільки днів вистачить «Всього» (склад + "
            "замовлене) за прогнозом списання по місяцях уперед. «> N» — довше за горизонт "
            "прогнозу."))
        if key == "days_legacy":
            notes.put(c, _L("Тимчасово, для порівняння: як рахувала версія 1.16 — «Всього» / середнє списання за "
            "останні місяці. Вимкнути: «Налаштування» → «Колонка днів за середнім (1.16)»."))
        if key == "spec":
            notes.put(c, _L("Товщина × ширина з назви — для об'єднання схожих кодів в одну заявку (див. таблицю "
            "вище)."))
    ws.row_dimensions[hr].height = 40
    late_fill = PatternFill("solid", start_color="FFC7CE")
    for i, row in enumerate(fc["rows"], start=hr + 1):
        vals = dict(row)
        for j, (t, d, a) in enumerate(row["p"]):
            vals[f"p{j}d"], vals[f"p{j}"] = d, a
        dx = days_map.get(str(row["code"]))
        if dx:
            vals["days_now"] = f"> {dx['days']}" if dx.get("beyond") else dx.get("days")
            vals["days_legacy"] = dx.get("legacy")
        vals["capped"] = _L("так") if row.get("capped") else None
        if sys_today and row["order_date"] < sys_today:
            # 1.18.0 Ф7: розрахунок від дати звіту (залишків), а системна дата вже пізніша — дата заявки минула
            vals["status"] = _L("{p1} (дата вже минула)", p1=row['status'])
        vals["level_lbl"] = _L("специфікація") if row.get("level") == "spec" else _L("код")
        if row.get("trend") is None:
            vals["trend"] = None
        for k, (key, _t, _w) in enumerate(head, 1):
            c = ws.cell(i, k, vals.get(key))
            if key == "trend" and vals.get("trend") is not None:
                c.number_format = "0.00"
            c.font, c.border = font, border
            if key in ("need_date", "order_date", "arrival", "p0d", "p1d", "p2d"):
                c.number_format = _i18n.xl_date()
            elif key in ("amount", "p0", "p1", "p2", "price", "markup"):
                c.number_format = "#,##0.00"
            elif key == "share" and vals.get("share") is not None:
                c.number_format = "0.0%"
            elif key in ("avg", "avg_hist", "ly_kg", "stock", "incoming", "level_before", "qty", "spec_need",
                             "shortfall"):
                c.number_format = "#,##0.000"
            if row["late"] and key in ("order_date", "status"):
                c.fill = late_fill
            if key == "shortfall" and isinstance(vals.get("shortfall"), (int, float)) and vals["shortfall"] < 0:
                c.fill = late_fill
    if fc["rows"]:
        ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(head))}{hr + len(fc['rows'])}"
    return {"rows": len(fc["rows"]), "late": sum(1 for x in fc["rows"] if x["late"])}
