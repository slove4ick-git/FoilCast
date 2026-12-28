"""Заявки та оплати (4-й файл): правила обробки партій (SSOT).

Кожен рядок вхідного файла — окрема партія; правила діють лише на свою партію.
Одна партія коду — її дані в рядку позиції. Кілька партій — рядок позиції стає підсумком
(суми видимих значень, дати — найраніші), рядки партій згорнуті під ним.
Правила задаються в settings.json → "zayavky" (columns, state_rules, hide_rules).
"""
import datetime as dt

from . import profile as _profile
from . import readers, terms
from foilcast.i18n import _L
from foilcast.i18n import lazy


PARAMS_SHEET = terms.label_in("sheet.z_params", "uk")          # застарілий файл заявок — фіксована українська
PRICE_JUMP_THRESHOLD = 0.30


def read_params(path):
    """Строки з листа «Параметри» файла заявок: колонка C — ключ (production_days …), B — значення."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None
    try:
        pws = terms.get_sheet(wb, "z_params")
        if pws is None:
            return None
        out = {}
        for row in pws.iter_rows(min_row=1, max_col=3, values_only=True):
            key = readers.norm_text(row[2]) if len(row) > 2 else ""
            if key in ("production_days", "transit_days", "rest_days", "rest_after_port_days", "fx_EUR_USD"):
                n, ok = readers.parse_number(row[1])
                out[key] = n if ok else None
        return out
    finally:
        wb.close()


def load_suppliers(path, problems=None, Problem=None, label=""):
    """Лист «Постачальники» файла заявок -> {назва_casefold: {"name", "shares": [s1,s2,s3], "lead": {...},
    "min_batch"}}. Сума часток ≠ 100 — ZShareSum (якщо передано problems)."""
    from . import zayavky_file
    out = {}
    for d in zayavky_file.read_suppliers(path):
        nums = [readers.parse_number(d.get(k))[0] for k in ("s1", "s2", "s3")]
        lead = {}
        for k, key in (("prod", "production_days"), ("transit", "transit_days"), ("rest", "rest_days"),
                       ("port", "rest_after_port_days")):
            n = readers.parse_number(d.get(k))[0]
            if n and n > 0:
                lead[key] = int(n)
        mb = readers.parse_number(d.get("min_batch"))[0]
        name = readers.norm_text(d.get("name"))
        out[name.casefold()] = {"name": name, "shares": nums, "lead": lead, "min_batch": mb or 0,
                                "country": readers.norm_text(d.get("country")) or None,
                                "contract": readers.norm_text(d.get("contract")) or None,
                                "route": terms.parse_route(d.get("route")),
                                "route_raw": readers.norm_text(d.get("route")),
                                "ship2": readers.parse_number(d.get("ship2"))[0]
                                if d.get("ship2") not in (None, "") else None}
        if problems is not None and all(n is not None for n in nums) and abs(sum(nums) - 100) > 0.01:
            problems.append(Problem("ZShareSum", label, None, "",
                                    _L("«Постачальники»: {name} — частки {p1}, сума ≠ 100", name=name, p1=' / '.join(f'{n:g}' for n in nums))))
    return out


def _container_groups(src, problems, Problem, label, suppliers, settings):
    """1.29.0: контейнери за «№ контейнера» (наскрізна нумерація; рядки будь-де); рядок без № із «Сума контейнера» —
    окремий контейнер. Сума контейнера ділиться за вагою — так само, як формули файла (оновлення файла не потрібне).
    -> {"ship": {рядок: (частка доставки, частка у 2-й %, назва)}, "groups": {назва: [рядки]}}"""
    from . import zayavky_file as zf
    out = {"ship": {}, "groups": {}}
    path = src.get("path")
    if not path or not (settings.get("zayavky") or {}).get("containers", True):   # 0.7.0: прапорець матеріалу (лаки — без контейнерів)
        return out
    try:
        rows = zf.read_source(path)
        ship2_def = zf._read_param(path, "ship_share2")
    except Exception:
        return out
    if rows and (rows[0].get("_format") or {}).get("legacy") and not (rows[0].get("_format") or {}).get("cont_no"):
        problems.append(Problem("ZFileFormatOld", label, None, "",
                                _L("файл заявок старого формату (ID контейнера / групування рядків) — натисніть "
            "«Оновити файл заявок…»: контейнери отримають «№ контейнера»")))
    ship2_def = zf.SHIP2_DEFAULT if ship2_def is None else ship2_def
    groups = zf.groups_from_rows(rows)
    shares = zf.ship_shares(rows, groups)
    by = {}
    for i, g in groups.items():
        by.setdefault(g, []).append(i)
    for g, idx in by.items():
        frs = [rows[i]["_row"] for i in idx]
        name = _L("Контейнер №{p1}", p1=g[1]) if g[0] == "№" else _L("Контейнер: рядок {p1}", p1=frs[0])
        sums = [i for i in idx if _num(rows[i].get("cont_sum"))]
        cost = sum(_num(rows[i].get("cont_sum")) or 0 for i in idx)
        curs = {zf.norm_currency(rows[i].get("cur")) or terms.default_currency() for i in idx}
        sups = {readers.norm_text(rows[i].get("V")).casefold() for i in idx}
        code0 = readers.norm_code(rows[idx[0]].get("B"))
        where = _L("рядки {p1}", p1=', '.join(map(str, frs))) if len(frs) > 1 else _L("рядок {p1}", p1=frs[0])
        if not cost:
            problems.append(Problem("ZContNoSum", label, frs[0], code0,
                                    _L("{name} ({where}): «Сума контейнера» порожня — доставку не додано. Впишіть вартість "
            "доставки в одному рядку контейнера", name=name, where=where), field="cont_sum"))
        if len(sums) > 1:
            problems.append(Problem("ZContDupSum", label, rows[sums[0]]["_row"], code0,
                                    _L("{name}: «Сума контейнера» вписана в {p1} рядках ({p2}) — їх складено: {cost:,.2f}. "
            "Лишіть суму в одному рядку", name=name, p1=len(sums), p2=', '.join(str(rows[i]['_row']) for i in sums), cost=cost), field="cont_sum"))
        if len(curs) > 1 or len(sups) > 1:
            problems.append(Problem("ZContMixed", label, frs[0], code0,
                                    f"{name} ({where}): " + "; ".join(
                                        x for x in (_L("різні валюти {p1}", p1=', '.join(sorted(curs))) if len(curs) > 1 else "",
                                                    _L("різні постачальники") if len(sups) > 1 else "") if x)
                                    + _L(" — перевірте № (доставку поділено як є, без перерахунку)"), field="cont_sum"))
        for i in idx:
            if _num(rows[i].get("F")) is None and cost:
                problems.append(Problem("ZContNoTotal", label, rows[i]["_row"], readers.norm_code(rows[i].get("B")),
                                        _L("{name}: у рядку немає «Сума по замовленню» — його частку доставки не розподілено "
            "(сума контейнера розподілена не повністю)", name=name), field="total"))
            sup = (suppliers or {}).get(readers.norm_text(rows[i].get("V")).casefold()) or {}
            s2 = sup.get("ship2")
            out["ship"][rows[i]["_row"]] = (shares.get(i), s2 if s2 is not None else ship2_def, name)
        out["groups"][name] = frs
    return out


def today_from_settings(zs):
    """Дата «сьогодні»: settings.zayavky.today (РРРР-ММ-ДД) або системна дата комп'ютера."""
    raw = (zs.get("today") or "").strip()
    if raw:
        d = readers.parse_date(raw)
        if d is None:
            raise ValueError(_L("zayavky.today='{raw}' — невірна дата (потрібно РРРР-ММ-ДД)", raw=raw))
        return d, _L("з налаштувань (zayavky.today)")
    return dt.date.today(), _L("системна дата комп'ютера")


def _min_date(zs):
    d = readers.parse_date(zs.get("min_valid_date") or "1901-01-01")
    return d or dt.date(1901, 1, 1)


def _src_title(src, settings, fid):
    lab = src["labels"].get(fid)
    if lab:
        return lab[0]
    spec = settings["sources"]["zayavky"]["fields"].get(fid, fid)
    return spec[0] if isinstance(spec, (list, tuple)) else spec


def _rule_hit(rule, val, today):
    v = val.get(rule["if"])
    if v is None:
        return False
    if rule.get("cond", "filled") == "reached":
        return isinstance(v, dt.date) and v <= today
    return True


def process(src, settings, problems, today, formula_cells, Problem, suppliers=None, price_log=None, folder_of=None,
            all_formula_cells=None, markup_of=None, group_of=None):
    # 1.20.0: суми — у валюті партії (USD / EUR / UAH), без перерахунку; «У дорозі» — «пливе» / «їде Європою»
    # за фактичною датою прибуття в Польщу; строки й маршрут — постачальник → папка «Группа ТМЦ» → типові
    """src (результат _read_source для «zayavky») -> {code: [batch, ...]} у порядку рядків файла.

    batch = {"row": № рядка, "code", "name", "v": {id колонки зведення: значення}, "state": назва стану}
    """
    zs = dict(settings["zayavky"])
    zs["_default_shares"] = (settings.get("purchase_forecast") or {}).get("shares")
    label = src["label"]
    colmap = src.get("colmap", {})
    min_date = _min_date(zs)
    date_fields = set(zs.get("date_fields", []))
    num_fields = set(zs.get("number_fields", []))
    titles = {c["id"]: c["title"] for c in zs["columns"]}
    max_year = int(zs.get("max_valid_year", 2100))
    _check_currency(src, zs, problems, Problem)
    money_fields = list(zs.get("money_fields", ("balance", "total", "adv1", "adv2", "rest_sum")))
    kg_units = {u.casefold() for u in settings.get("unit_kg", terms.unit_kg_values())}
    from . import zayavky_file as _zf
    all_f = set(all_formula_cells or ())
    fcols = {c_ for (_r, c_) in all_f}
    ship_ctx = _container_groups(src, problems, Problem, label, suppliers, settings)
    unk_sup = {}
    out = {}
    for rec in src["records"]:
        raw, row, code = rec["v"], rec["row"], rec["code"]
        val = {}
        for fid, v in raw.items():
            if fid in ("code", "code_raw"):
                continue
            t = _src_title(src, settings, fid)
            c = colmap.get(fid)
            if v is None and c is not None and (row - 1, c) in formula_cells:
                problems.append(Problem("NoFormulaCache", label, row, code,
                                        _L("«{t}»: формула без збереженого результату — значення невідоме (не 0). Відкрийте "
            "файл в Excel і збережіть", t=t), field=fid))
                val[fid] = None
                continue
            if fid in date_fields:
                if v is None or (isinstance(v, str) and not readers.norm_text(v)):
                    val[fid] = None
                    continue
                d = readers.parse_date(v)
                if d is None:
                    problems.append(Problem("ZBadDate", label, row, code,
                                            _L("«{t}»: «{v}» не розпізнано як дату — вважається порожньою", t=t, v=v),
                                            field=fid))
                elif d < min_date or d.year > max_year:
                    problems.append(Problem("ZDateStub", label, row, code,
                                            _L("«{t}»: {d:%d.%m.%Y} — неіснуюча/службова дата (результат формули від порожньої "
            "клітинки); вважається порожньою", t=t, d=d), field=fid))
                    d = None
                val[fid] = d
            elif fid in num_fields:
                n, ok = readers.parse_number(v)
                if not ok:
                    problems.append(Problem("NotNumber", label, row, code,
                                            _L("«{t}»: «{v}» не є числом — не виведено", t=t, v=v), field=fid))
                    n = None
                val[fid] = n
            else:
                val[fid] = v

        # 1.21.0: планові дати, введені вручну замість формули (клітинка без формули в колонці з формулами)
        manual = set()
        for f_ in PLAN_DATE_FIELDS:
            c_ = colmap.get(f_)
            if c_ is not None and val.get(f_) is not None and c_ in fcols and (row - 1, c_) not in all_f:
                manual.add(f_)
        val["_manual"] = manual
        # 1.26.0: суми частин, введені вручну (фактично сплачене) — беруться як є, без ZCalcMismatch
        val["_manual_money"] = {f_ for f_ in MONEY_EDIT_FIELDS
                                if (c_ := colmap.get(f_)) is not None and val.get(f_) is not None and c_ in fcols
                                and (row - 1, c_) not in all_f}
        # 1.20.0: валюта партії (USD / EUR / UAH; порожньо — currency_default). Суми лишаються у валюті партії —
        # у звіті кожна валюта окремою колонкою / окремим планом оплат (без перерахунку за курсом)
        cur_raw = readers.norm_text(val.get("currency"))
        cur = _zf.norm_currency(cur_raw) or str(zs.get("currency_default", "USD")).upper()
        money_orig = {k: _num(val.get(k)) for k in money_fields}
        bad_cur = cur not in terms.currencies()
        if bad_cur:
            problems.append(Problem("ZBadCurrency", label, row, code,
                                    _L("валюта «{cur_raw}» не підтримується (лише {p1}) — суми партії не враховано у "
            "вартості, оплатах і прогнозі", cur_raw=cur_raw, p1=', '.join(terms.currencies())), field="currency"))
            for k in money_fields:
                val[k] = None
        unit_raw = readers.norm_text(val.get("unit"))
        if unit_raw.casefold() not in kg_units:
            problems.append(Problem("ZUnitNotKg", label, row, code,
                                    _L("од. виміру партії «{unit_raw}», а залишки, списання і «Всього» — у @@UNIT@@: кількість "
            "партії додано як є — перевірте одиницю", unit_raw=unit_raw), field="unit"))

        qty_value = _num(val.get("qty"))
        total_value = _num(val.get("total"))
        if not bad_cur and (qty_value is None) != (total_value is None):
            problems.append(Problem("ZMissingQtyOrTotal", label, row, code,
                                    _L("у партії заповнено лише одне з двох полів: «Кількість» або «Загальна вартість» — "
            "перевірте, чи партія повна"), field="qty" if qty_value is None else "total"))
        if qty_value is not None and qty_value <= 0:
            problems.append(Problem("ZInvalidQty", label, row, code,
                                    _L("кількість за заявкою = {qty_value:g} @@UNIT@@; очікується більше нуля — перевірте рядок", qty_value=qty_value), field="qty"))
        if total_value is not None and total_value < 0:
            problems.append(Problem("ZNegativeTotal", label, row, code,
                                    _L("загальна вартість = {total_value:,.2f} {cur}; від'ємна вартість не схожа на "
            "звичайну заявку — перевірте знак і валюту", total_value=total_value, cur=cur), field="total"))
        elif qty_value is not None and qty_value > 0 and total_value == 0:
            problems.append(Problem("ZZeroTotal", label, row, code,
                                    _L("загальна вартість дорівнює 0 при ненульовій кількості — підтвердіть, що це "
            "безкоштовна партія, а не незаповнена сума"), field="total"))

        # C4: історія цін — усі заявки, і ті, що вже прийшли
        sup_name = readers.norm_text(val.get("supplier"))
        if price_log is not None and total_value is not None and total_value > 0 and qty_value is not None \
                and qty_value > 0:
            price_log.append({"code": code, "code_raw": raw.get("code_raw", code), "name": val.get("name"),
                              "date": val.get("date_req"), "qty": val["qty"], "total": val["total"],
                              "price": val["total"] / val["qty"], "supplier": sup_name or None, "row": row,
                              "currency": cur,
                              "arrived": bool(readers.norm_text(val.get("arrived")))})
        # 0. Партія з позначкою «Прихід» у вхідному файлі — уже на складі (у Залишках), у зведення не йде
        if zs.get("skip_arrived", True) and readers.norm_text(val.get("arrived")):
            problems.append(Problem("ZArrived", label, row, code,
                                    _L("«Прихід» = «{p1}» — партія не включена (кількість уже в Залишках)", p1=readers.norm_text(val.get('arrived')))))
            continue

        # 0. Постачальник партії: його умови (частки, строки, мін. партія), якщо в рядку не задано вручну
        sup = None
        if sup_name:
            sup = (suppliers or {}).get(sup_name.casefold())
            # Лист «Постачальники» є лише в книзі Excel: для CSV / JSON / ODS / HTML заявок довідника постачальників немає,
            # тож «постачальника немає на листі» не повідомляється (умови оплат тоді беруться з колонок рядка й типових)
            can_check = bool(suppliers) or (src.get("fmt") in (None, "xlsx", "xls")
                                            and _profile.uses_legacy_orders_workbook(settings.get("input_profile") or _profile.DEFAULT_ID))
            if sup is None and can_check:
                # 1.33.1: одне зауваження на постачальника (а не на кожен рядок) — перелік рядків у тексті
                unk_sup.setdefault(sup_name.casefold(), [sup_name, row, code, []])[3].append(row)
            val["_supplier_shares"] = sup["shares"] if sup else None
        # 1.20.0: маршрут — постачальник (лист «Постачальники») → папка «Группа ТМЦ» (лист «Строки за папками»)
        # → «Море + Європа»
        fl = folder_of(code) if folder_of else None
        if sup and sup.get("route_raw"):
            route, route_src = sup["route"], _L("постачальник")
        elif fl and fl.get("route"):
            route, route_src = terms.parse_route(fl["route"]), _L("папка")
        else:
            route, route_src = terms.parse_route(zs.get("route_default")) if zs.get("route_default") \
                else terms.ROUTE_SEA, _L("типово")
        paid60 = val.get("adv2_date")
        pl, plf, eud = val.get("poland_plan"), val.get("poland_fact"), val.get("eu_dispatch")
        if not terms.route_has_hub(route):             # 0.7.0: маршрут без хабу (етапи — профіль, terms.route_stages)
            for f_, d_ in (("poland_plan", pl), ("poland_fact", plf)):
                if d_ is not None:
                    problems.append(Problem("ZPolandPlanIgnored", label, row, code,
                                            _L("маршрут «{p1}» ({route_src}), а заповнено «{p2}» {d_:%d.%m.%Y} — дату не враховано "
            "(морської ділянки немає)", p1=terms.route_label(route), route_src=route_src, p2=_FT.get(f_, f_), d_=d_), field=f_))
                    val[f_] = None
            pl = plf = None
            in_eu = terms.route_first_leg(route) == "road"     # морем без хабу — «пливе» до приходу
            awaiting = False
        else:
            # 0.7.0: пливе → у хабі (настала планова дата доставки в Польщу або є фактична дата прибуття) — чекає транспорту
            # Європою → їде Європою (є фактична дата відправлення Європою)
            in_eu = eud is not None and eud <= today
            awaiting = not in_eu and ((plf is not None and plf <= today) or (pl is not None and pl <= today))
            if paid60 is not None and not in_eu and not awaiting and not readers.norm_text(val.get("arrived")):
                if pl is None:
                    problems.append(Problem("ZNoPolandPlan", label, row, code,
                                            _L("партія пливе (2-га частина оплачена), але «Планова дата доставки в Польщу» порожня "
            "— немає орієнтира для замовлення фури Європою"),
                                            field="poland_plan"))
            if paid60 is not None and awaiting and plf is None and pl is not None and pl < today \
                    and not readers.norm_text(val.get("arrived")):
                problems.append(Problem("ZPolandArrivalNotConfirmed", label, row, code,
                                        _L("планова дата доставки в Польщу {pl:%d.%m.%Y} минула, а «Фактична дата прибуття в "
            "Польщу» порожня — партія вважається «{p1}» за плановою датою; внесіть фактичну дату прибуття",
                                           pl=pl, p1=terms.label("state.awaiting_eu")), field="poland_fact"))
            if plf is not None and paid60 is not None and plf < paid60:
                problems.append(Problem("ZEuDateOrder", label, row, code,
                                        _L("фактична дата прибуття в Польщу {plf:%d.%m.%Y} раніша за оплату @@P2@@% "
            "{paid60:%d.%m.%Y} — перевірте дати", plf=plf, paid60=paid60), field="poland_fact"))
            if eud is not None and plf is not None and eud < plf:
                problems.append(Problem("ZEuDateOrder", label, row, code,
                                        _L("дата відправлення Європою {eud:%d.%m.%Y} раніша за прибуття в Польщу {plf:%d.%m.%Y} "
            "— перевірте дати", eud=eud, plf=plf), field="eu_dispatch"))
        val["_transit_eu"] = paid60 if paid60 is not None and in_eu else None
        val["_awaiting_eu"] = paid60 if paid60 is not None and awaiting else None
        val["_transit_sea"] = paid60 if paid60 is not None and not in_eu and not awaiting else None
        # 0a. Суми за фактичною кількістю, прогнози, перевірки (лише ця партія)
        # 1.20.0: строки — типові → папка «Группа ТМЦ» → постачальник
        # 1.21.0: пріоритет — типові (50 + 60) → постачальник → шаблон виключень (окремий код → папка)
        lt = dict(settings.get("lead_times", {}))
        # 0.7.0: строки маршруту → правила профілю за групою (папкою) → за постачальником (lead_rules) → лист «Постачальники»
        lt.update(terms.route_lead_times(route))
        lt.update(lead_rule_times(settings, group_of(code) if group_of else None, val.get("supplier")))
        fl_lt = {k: fl[k] for k in ("production_days", "transit_days") if fl and fl.get(k)}
        if sup:
            lt.update(sup["lead"])
        lt.update(fl_lt)
        val["_ship_cost"], val["_ship2"], val["_group"] = ship_ctx["ship"].get(row, (None, None, None))
        _no_advance_start(val, zs, lt, today)
        _apply_folder_dates(val, fl_lt, problems, Problem, label, row, code, settings, fl)
        fc = _money_and_forecast(val, zs, today, problems, Problem, label, row, code, lt)
        _check_dates(val, zs, today, problems, Problem, label, row, code, src, settings)
        if val.get("_manual"):
            problems.append(Problem("ZPlanDateManual", label, row, code,
                                    _L("планові дати задано вручну (замість формули): ")
                                    + ", ".join(f"«{_src_title(src, settings, f_)}» {val[f_]:%d.%m.%Y}"
                                                for f_ in sorted(val["_manual"]) if val.get(f_)),
                                    field=sorted(val["_manual"])[0]))
        if val.get("_manual_money"):
            problems.append(Problem("ZMoneyManual", label, row, code,
                                    _L("суми частин задано вручну (замість формули): ")
                                    + ", ".join(f"«{_src_title(src, settings, f_)}» {val[f_]:,.2f}"
                                                for f_ in MONEY_EDIT_FIELDS if f_ in val["_manual_money"]),
                                    field=[f_ for f_ in MONEY_EDIT_FIELDS if f_ in val["_manual_money"]][0]))
        for f_, d_ in (("adv1", "adv1_date"), ("adv2", "adv2_date"), ("rest_sum", "rest_paid_date")):
            if f_ in val.get("_manual_money", ()) and val.get(d_) is None:
                problems.append(Problem("ZMoneyManualUnpaid", label, row, code,
                                        _L("«{p1}» {p2:,.2f} введено вручну, а «{p3}» порожня — сума вважається плановою (у "
            "плані оплат). Якщо вже сплачено — внесіть дату", p1=_src_title(src, settings, f_), p2=val[f_], p3=_src_title(src, settings, d_)), field=d_))
        if _final_second(val, zs, today):
            if "adv2" in fc:
                fc.add("rest_sum")
            fc.discard("adv2")
            fc.discard("rest_date")

        # 0b. Відкриті (неоплачені) платежі партії — для листа «План оплат»
        payments, overpaid = [], 0
        no_total = _num(val.get("total")) is None and not bad_cur
        if no_total and any(_num(val.get(k)) for k in ("adv1", "adv2", "rest_sum")):
            problems.append(Problem("ZNoTotalPayments", label, row, code,
                                    _L("«Сума по замовленню» порожня, а суми частин заповнено: ")
                                    + ", ".join(f"«{_src_title(src, settings, k)}» {val[k]:,.2f}"
                                                for k in ("adv1", "adv2", "rest_sum") if _num(val.get(k)))
                                    + _L(" — у план оплат не включено. Внесіть суму замовлення (і ціну)"),
                                    field="total"))
        trip = effective_triplet(val, zs)
        trip_txt = " / ".join(f"{x:g}" for x in trip)
        for pt in zs.get("payment_types", []):
            amount = val.get(pt["sum"])
            if no_total:
                continue   # 1.27.0: без суми замовлення суми частин не є платежами (ZNoTotalPayments)
            if val.get(pt["paid_if"]) is not None or not isinstance(amount, (int, float)) or not amount:
                continue
            if amount < 0:
                # Від'ємна сума (факт менший за сплачені аванси) — не платіж, а переплата
                overpaid += -amount
                problems.append(Problem("ZOverpaid", label, row, code,
                                        _L("«{p1}»: {amount:,.2f} {cur} — переплата (фактична кількість менша за оплачену "
            "авансами; 1-ша частина рахується від планової вартості, як у рахунках "
            "постачальника); до повернення / зарахування, у план оплат не включено", p1=pt['title'], amount=amount, cur=cur), field=pt["sum"]))
                continue
            pt = effective_part(pt, zs, val)
            plan_d, has_trg = trigger_date(pt, val)
            if has_trg:
                # 0.7.0: тригер частини з профілю; подія ще не настала (немає дати) — стандартна планова дата як прогноз
                plan_fc = plan_d is None or pt["sum"] in fc
                plan_d = plan_d or val.get(pt["plan"])
                val.setdefault("_trigger_plans", {})[pt["id"]] = plan_d
            else:
                plan_d, plan_fc = val.get(pt["plan"]), pt["sum"] in fc or pt["plan"] in fc
            payments.append({"type": pt["title"], "type_id": pt["id"], "plan": plan_d, "sum": amount,
                             "currency": cur,
                             "forecast": plan_fc,
                             # 1.23.0: фактична частка цього виду для партії (назва виду — нейтральна)
                             "share": _pt_share(pt, trip, val), "shares": trip_txt,
                             "share_src": val.get("_share_src") or "", "group": val.get("_group")})

        # 1. Базові значення колонок зведення
        shown = {c["id"]: (val.get(c["field"]) if c.get("field") else None) for c in zs["columns"]}
        shown["total"] = val.get("_total_fact")
        if val.get("_final_second"):
            shown["adv2_plan"] = None   # 2-га частина — завершальна: її дата в «Дата завершальної оплати»
        shown["_fc"] = {c["id"] for c in zs["columns"] if c.get("field") in fc}
        for pid_, d_ in (val.get("_trigger_plans") or {}).items():       # 0.7.0: планові дати частин за тригерами профілю
            col_ = PLAN_COLUMN_OF.get(pid_)
            if col_ in shown and d_ is not None:
                shown[col_] = d_
        if "_total_fact" in fc:
            shown["_fc"].add("total")

        # 1a. «Неоплачено» = Загальна вартість (за фактичною к-стю, якщо відома) − оплачені частини
        if "unpaid" in shown:
            shown["unpaid"] = _unpaid(val, zs, problems, Problem, label, row, code)

        # 2. Правила приховування (лише ця партія)
        for rule in zs.get("hide_rules", []):
            if val.get(rule["if"]) is not None:
                for cid in rule["hide"]:
                    shown[cid] = None

        # 3. Стан партії: перше правило зі state_rules, що спрацювало, забирає кількість у свою колонку
        qty = val.get("qty_fact") if (zs.get("move_qty_source") == "fact_if_filled"
                                      and val.get("qty_fact") is not None) else val.get("qty")
        shown[zs.get("qty_column", "qty")] = qty  # одна кількість на партію (фактична, якщо є)
        state = terms.S_REQUEST       # ідентифікатор стану; назву (ті самі слова, що й «Статус» у файлі заявок) дає state_label
        for rule in zs.get("state_rules", []):
            if _rule_hit(rule, val, today):
                shown[zs.get("qty_column", "qty")] = None
                shown[rule["column"]] = qty
                state = rule["column"]
                if qty is None:
                    problems.append(Problem("ZNoQty", label, row, code,
                                            _L("партія має стан «{p1}», але кількість порожня", p1=titles.get(state, state)),
                                            field="qty"))
                break

        # 1.22.0: націнка посередника (компанія - посередник) = сума виробнику × % / 100
        mk_pct, mk_src = markup_of(code) if markup_of else (0.0, "")
        for c_ in zs["columns"]:
            base_id = c_.get("markup_of")
            if base_id:
                bv = shown.get(base_id)
                shown[c_["id"]] = round(bv * mk_pct / 100, 2) \
                    if isinstance(bv, (int, float)) and not isinstance(bv, bool) else None
                if base_id in shown["_fc"]:
                    shown["_fc"].add(c_["id"])
        for p_ in payments:
            p_["markup"] = round(p_["sum"] * mk_pct / 100, 2)
            p_["markup_pct"] = mk_pct
        # 1.20.0: грошові колонки — ще й з ключем «id@валюта» (кожна валюта окремою колонкою у «Зведенні»)
        for mid in money_column_ids(settings):
            if mid in shown:
                shown[f"{mid}@{cur}"] = shown[mid]
                if mid in shown["_fc"]:
                    shown["_fc"].add(f"{mid}@{cur}")
        out.setdefault(code, []).append({"row": row, "code": code, "code_raw": raw.get("code_raw", code),
                                         "name": val.get("name"), "v": shown,
                                         "state": state, "qty": qty, "payments": payments,
                                         "delivery_real": val.get("_delivery_real"),
                                         "overpaid": round(overpaid, 2),
                                         "price": val.get("_price"), "date_req": val.get("date_req"),
                                         "arrival": _arrival(val, today, lt),
                                         "supplier": sup_name or None,
                                         "lt": lt, "min_batch": (sup or {}).get("min_batch") or 0,
                                         "qty_plan": val.get("qty"), "total_plan": val.get("total"),
                                         "share_src": val.get("_share_src"),
                                         "markup_pct": mk_pct, "markup_src": mk_src,
                                         "shares_txt": trip_txt, "final_second": bool(val.get("_final_second")),
                                         "currency": cur, "route": route, "route_src": route_src,
                                         "folder": (fl or {}).get("root"),
                                         "poland_fact": val.get("poland_fact"), "eu_dispatch": val.get("eu_dispatch"),
                                         "poland_plan": val.get("poland_plan"),
                                         "total_orig": money_orig.get("total"),
                                         "country": (sup or {}).get("country"), "contract": (sup or {}).get("contract"),
                                         "uktzed": readers.norm_text(val.get("uktzed")) or None,
                                         "order_id1": readers.norm_text(val.get("order_id1")) or None,
                                         "order_id2": readers.norm_text(val.get("order_id2")) or None})
    for code, batches in out.items():
        if len(batches) > 1:
            problems.append(Problem("ZMultiBatch", label, batches[0]["row"], code,
                                    _L("{p1} партій (рядки {p2}) — рядок позиції містить підсумок, партії згорнуті під ним", p1=len(batches), p2=', '.join(str(b['row']) for b in batches))))
        seen = {}
        for batch in batches:
            date_req = batch.get("date_req")
            qty = batch.get("qty_plan")
            total = batch.get("total_plan")
            if date_req is None or not isinstance(qty, (int, float)) or not isinstance(total, (int, float)):
                continue
            signature = (date_req, round(qty, 6), round(total, 2),
                         readers.norm_header(batch.get("supplier")))
            first_row = seen.get(signature)
            if first_row is not None:
                problems.append(Problem(
                    "ZPossibleDuplicateBatch", label, batch["row"], code,
                    _L("можливий дубль рядка {first_row}: та сама дата заявки, кількість, вартість і "
            "постачальник; обидві партії залишено у звіті — перевірте файл заявок", first_row=first_row)))
            else:
                seen[signature] = batch["row"]
    if price_log is not None:
        _check_price_jumps(price_log, problems, Problem, label)
    for _k, (nm, r0, c0, rws) in unk_sup.items():
        rr = ", ".join(str(x) for x in rws[:12]) + ("…" if len(rws) > 12 else "")
        problems.append(Problem("ZUnknownSupplier", label, r0, c0,
                                _L("постачальника «{nm}» немає на листі «Постачальники» (рядки {rr}) — частки і строки "
            "ручні або типові", nm=nm, rr=rr), field="supplier"))
    return out


def _check_price_jumps(price_log, problems, Problem, label, threshold=PRICE_JUMP_THRESHOLD):
    by_code = {}
    for entry in price_log:
        if not isinstance(entry.get("price"), (int, float)) or entry["price"] <= 0 or entry.get("date") is None:
            continue
        by_code.setdefault((str(entry["code"]), entry.get("currency") or terms.default_currency()), []).append(entry)

    for (code, cur), entries in by_code.items():   # 1.20.0: ціни порівнюються лише в одній валюті
        entries.sort(key=lambda entry: (entry["date"], entry.get("row") or 0))
        previous = None
        for entry in entries:
            if previous is not None and entry["date"] != previous["date"]:
                change = (entry["price"] - previous["price"]) / previous["price"]
                if abs(change) >= threshold:
                    problems.append(Problem(
                        "ZPriceJump", label, entry.get("row"), code,
                        _L("ціна {p1:,.2f} {cur}/@@UNIT@@ змінилася на {change:+.0%} від {p2:,.2f} {cur}/@@UNIT@@ у рядку "
            "{p3} ({p4:%d.%m.%Y}); перевірте ціну й валюту", p1=entry['price'], cur=cur, change=change, p2=previous['price'], p3=previous.get('row'), p4=previous['date'])))
            previous = entry


_FT = lazy({"poland_plan": "Планова дата доставки в Польщу", "poland_fact": "Фактична дата прибуття в Польщу",
       "eu_dispatch": "Фактична дата відправлення Європою"}, "report")


def money_column_ids(settings):
    """Id грошових колонок блоку заявок (format = money)."""
    return [c["id"] for c in settings["zayavky"]["columns"] if c.get("format") == "money"]


def currencies_of(zay, settings):
    """Валюти партій у порядку профілю (terms.currencies(); лише наявні)."""
    got = {b.get("currency") or terms.default_currency() for bs in (zay or {}).values() for b in bs}
    return [c for c in terms.currencies() if c in got]


def currency_split(meta):
    """Валюти, на які ділити грошові колонки «Зведення» / план оплат: [] — лише USD (як до 1.20.0)."""
    curs = ((meta or {}).get("zayavky") or {}).get("currencies") or []
    return [] if curs in ([], ["USD"]) else list(curs)


def _apply_folder_dates(val, by_folder, problems, Problem, label, row, code, settings, rule=None):
    """1.20.0: строки за папкою (постачальник їх не задав) — дата виготовлення / поставки від фактичних оплат.
    Формули файла заявок папки не бачать (рахують за типовими) — програма перераховує і повідомляє ZLeadByFolder."""
    for key, base, target, title in (("production_days", "adv1_date", "prod_date", _L("Орієнтовна дата виготовлення")),
                                     ("transit_days", "adv2_date", "delivery_date", _L("Орієнтовна дата поставки"))):
        days = by_folder.get(key)
        d0 = val.get(base)
        if not days or not isinstance(d0, dt.date) or target in val.get("_manual", ()):
            continue   # 1.21.0: дату, задану вручну у файлі заявок, не перераховуємо
        new = d0 + dt.timedelta(days=int(days))
        old = val.get(target)
        if old != new:
            val[target] = new
            problems.append(Problem("ZLeadByFolder", label, row, code,
                                    _L("«{title}»: {new:%d.%m.%Y} — за строком ", title=title, new=new) + (_L("позиції") if (rule or {}).get("kind") == "code" else _L("папки"))
                                    + _L(" з шаблону виключень ({p1} дн.)", p1=int(days))
                                    + (_L(", у файлі заявок {old:%d.%m.%Y} (типові строки)", old=old) if isinstance(old, dt.date)
                                       else ""), field=target))


# 0.7.0: тригери частин оплати (business.payment.parts[i].trigger): подія -> поле дати партії
TRIGGER_EVENTS = {"order": ("date_req",), "advance1_paid": ("adv1_date",), "production": ("prod_date",),
                  "shipment": ("port_date",), "hub_arrival": ("poland_fact", "poland_plan"), "dispatch": ("eu_dispatch",),
                  "delivery": ("delivery_date",)}
PLAN_COLUMN_OF = {"adv1": "adv1_plan", "adv2": "adv2_plan", "rest": "rest_date"}


def effective_part(pt, zs, val):
    """Опис частини з урахуванням схеми без 3-ї частини: тоді 2-га частина — завершальна і платіж іде видом «rest»; тригер,
    назва й тип беруться з 2-ї частини профілю, якщо для 3-ї їх не задано."""
    if pt.get("id") != "rest" or not val.get("_final_second") or pt.get("trigger"):
        return pt
    adv2 = next((p for p in zs.get("payment_types", []) if p.get("id") == "adv2"), None)
    if not adv2 or not adv2.get("trigger"):
        return pt
    out = dict(pt, trigger=adv2["trigger"], kind=adv2.get("kind"))
    if adv2.get("title_i18n") or adv2.get("kind") == "lc":
        out["title"] = adv2["title"]
    return out


def trigger_date(pt, val):
    """Планова дата частини за тригером профілю: дата події + days. -> (дата | None, подію знайдено). Без тригера — (None, False)."""
    trg = pt.get("trigger")
    if not isinstance(trg, dict) or trg.get("event") not in TRIGGER_EVENTS:
        return None, False
    for f in TRIGGER_EVENTS[trg["event"]]:
        d = val.get(f)
        if isinstance(d, (dt.date, dt.datetime)):
            return d + dt.timedelta(days=int(trg.get("days") or 0)), True
    return None, True


_LT_KEYS = ("production_days", "transit_days", "rest_days", "rest_after_port_days")


def lead_rule_times(settings, group, supplier):
    """0.7.0: строки з профілю (settings.lead_rules): {"group": {папка: {…}}, "supplier": {назва: {…}}}. Група — найдовша
    відповідна папка (повна назва, початок шляху або один із рівнів «Группа ТМЦ»); постачальник — точна назва без регістру.
    Пріоритет: група → постачальник (постачальник уточнює групу). -> {ключ: днів}."""
    rules = settings.get("lead_rules") or {}
    out = {}
    g = readers.norm_text(group).casefold()
    if g:
        sep = str(settings.get("group_separator") or " - ").casefold()
        segs = [s.strip() for s in g.split(sep.strip())] if sep.strip() else [g]
        best = None
        for key, val in (rules.get("group") or {}).items():
            k = str(key).strip().casefold()
            if k and (g == k or g.startswith(k + sep) or k in segs) and isinstance(val, dict):
                if best is None or len(k) > len(best[0]):
                    best = (k, val)
        if best:
            out.update({k: v for k, v in best[1].items() if k in _LT_KEYS})
    s = readers.norm_text(supplier).casefold()
    if s:
        for key, val in (rules.get("supplier") or {}).items():
            if str(key).strip().casefold() == s and isinstance(val, dict):
                out.update({k: v for k, v in val.items() if k in _LT_KEYS})
    return out


TRANSIT_IDS = ("in_transit_sea", "awaiting_eu", "in_transit_eu")
PLAN_DATE_FIELDS = ("prod_date", "delivery_date", "rest_date")
MONEY_EDIT_FIELDS = ("adv1", "adv2", "rest_sum")   # 1.26.0: суми частин, які можна ввести вручну


def transit_titles(settings):
    """Назви станів «У дорозі (пливе)» / «У дорозі (їде Європою)» з колонок налаштувань (для показу; логіка — terms.is_transit)."""
    cols = settings["zayavky"]["columns"]
    return {c["title"] for c in cols if c["id"] in TRANSIT_IDS + ("in_transit",)}


def fx_rates(src, zs):
    """Курси валют → USD: settings.zayavky.fx_rates, курс EUR з листа «Параметри» файла заявок має пріоритет.
    Повертає ({валюта: курс|None}, джерело курсу EUR)."""
    rates = {"USD": 1.0}
    for k, v in (zs.get("fx_rates") or {}).items():
        rates[str(k).upper()] = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0 else None
    rates.setdefault("EUR", None)
    srcn = "settings.json (zayavky.fx_rates.EUR)" if rates["EUR"] else _L("немає")
    p = (read_params(src["path"]) or {}) if src.get("path") else {}
    v = p.get("fx_EUR_USD")
    if isinstance(v, (int, float)) and v > 0:
        rates["EUR"] = float(v)
        srcn = _L("лист «Параметри» файла заявок")
    return rates, srcn


def _check_currency(src, settings, problems, Problem):
    if "currency" in src.get("colmap", {}):
        return  # 1.19.0: валюта — у кожному рядку (колонка «Валюта»), суми переводяться в $
    expected = readers.norm_header(settings.get("currency", "$"))
    if not terms.is_report_currency_usd(expected):
        return
    fields = ("balance", "total", "adv1", "adv2", "rest_sum")
    euro_labels = []
    for field in fields:
        labels = src.get("labels", {}).get(field, ())
        title = readers.norm_header(" ".join(str(part) for part in labels if part))
        if terms.title_mentions_currency(title, "EUR"):
            euro_labels.append(" / ".join(str(part) for part in labels if part))
    if euro_labels:
        problems.append(Problem(
            "ZCurrencyMismatch", src["label"], None, "",
            _L("у заголовках указано євро ({labels}), а звіт показує суми у {p1}; перевірте валюту файлу",
               labels=", ".join(f"«{x}»" for x in euro_labels), p1=settings.get('currency', '$'))))


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _arrival(val, today, lt):
    """Очікувана дата приходу партії (для прогнозу закупівель): поставка (факт/прогноз), інакше від дати
    виготовлення, інакше від дати заявки; не раніше сьогодні (партія, що «запізнюється», очікується з сьогодні)."""
    prod, transit = dt.timedelta(days=int(lt.get("production_days", 50))), \
        dt.timedelta(days=int(lt.get("transit_days", 60)))
    d = val.get("delivery_date")
    if d is None and val.get("prod_date"):
        d = max(val["prod_date"], today) + transit
    if d is None:
        d = max(val.get("date_req") or today, today) + prod + transit
    return max(d, today)


def _eff_shares(val, zs):
    """Частки партії (%): для кожної — ручна в рядку → умови постачальника → None (типова). -> (s1, s2, s3, srcs, dflt)."""
    sup = val.get("_supplier_shares")
    if zs.get("_default_shares") and len(zs["_default_shares"]) == 3:
        dflt = tuple(float(x) for x in zs["_default_shares"])
    else:
        dflt = (float(zs.get("adv1_share", 0.2)) * 100, float(zs.get("adv2_share", 0.6)) * 100,
                100 - (float(zs.get("adv1_share", 0.2)) + float(zs.get("adv2_share", 0.6))) * 100)
    eff, srcs = [], []
    for i, k in enumerate(("share1", "share2", "share3")):
        v = _num(val.get(k))
        if v is not None:
            eff.append(v)
            srcs.append("row")
        elif sup is not None and _num(sup[i]) is not None:
            eff.append(_num(sup[i]))
            srcs.append("supplier")
        elif sup is not None:
            eff.append(0)
            srcs.append("supplier")
        else:
            eff.append(None)
            srcs.append("default")
    s1, s2, s3 = eff
    return s1, s2, s3, srcs, dflt


def _pt_share(pt, trip, val):
    """Частка (%) виду оплати pt для партії: 1-ша → s1; 2-га → s2; завершальна → s3, а без 3-ї частини — s2."""
    s1, s2, s3 = trip
    if pt["sum"] == "adv1":
        return s1
    if pt["sum"] == "adv2":
        return s2
    return s2 if val.get("_final_second") else s3


def effective_triplet(val, zs):
    """Фактичні частки (%), типові підставлено: (s1, s2, s3)."""
    s1, s2, s3, _srcs, dflt = _eff_shares(val, zs)
    return tuple(x if x is not None else d for x, d in zip((s1, s2, s3), dflt))


def _no_advance_start(val, zs, lt, today):
    """1.21.0: 1-ша частина = 0 % (лаки — післяоплата 0/100/0): постачальник починає виготовлення з дати заявки.
    Дата заявки вважається «стартом виробництва» (як оплата 1-ї частини), планова дата виготовлення = заявка +
    production_days (лаки — 20), якщо у файлі її немає."""
    s1 = effective_triplet(val, zs)[0]
    if abs(s1 or 0) > 1e-9 or val.get("adv1_date") is not None or val.get("date_req") is None:
        return False
    val["adv1_date"] = val["date_req"]
    val["_virtual_adv1"] = True
    if val.get("prod_date") is None:
        val["prod_date"] = val["date_req"] + dt.timedelta(days=int(lt.get("production_days", 50)))
    return True


def _final_second(val, zs, today):
    """1.21.0: без 3-ї частини (50/50, 40/60/0, лаки 0/100/0) 2-га частина — ЗАВЕРШАЛЬНА оплата: у «Зведенні» і
    «Плані оплат» вона йде як «Завершальна оплата» (колонки rest_*), планова дата — планова дата виготовлення,
    оплачена — дата оплати 2-ї частини (після неї партія «У дорозі»)."""
    s3 = effective_triplet(val, zs)[2]
    if abs(s3 or 0) > 1e-9:
        return False
    a2 = _num(val.get("adv2"))
    val["rest_sum"] = a2
    val["rest_paid_date"] = val.get("adv2_date")
    if "rest_date" not in val.get("_manual", ()):
        val["rest_date"] = val.get("prod_date")
    val["adv2"] = None
    val["_final_second"] = True
    return True


def _money_and_forecast(val, zs, today, problems, Problem, label, row, code, lt=None):
    """Суми за правилом файла: 1-ша частина — від планової вартості; 1.25.0: звичайна 2-га — від ФАКТИЧНОЇ вартості
    (ціна × фактична кількість × частка 2; без факту — прогноз від планової);
    без 3-ї частини 2-га — вартість мінус 1-ша; залишок — від фактичної вартості або, без факту, планової.
    Якщо сума в файлі порожня/0 — розрахунок; без фактичної кількості — прогноз за плановою.
    Порожні дати поставки/залишку — прогноз від дати виготовлення.
    1.15.0: порожня планова дата залишку при заповненій «Дата відправлення з порту» = порт + днів від порту
    (ручні → постачальник → rest_after_port_days; не прогноз). 1.16.0: без дати порту — прогноз від дати оплати
    2-ї частини (фактичної або планової) + rest_days (сірий курсив).
    Повертає множину полів, значення яких є прогнозом."""
    fc = set()
    tol = float(zs.get("calc_tolerance", 1.0))
    for k in ("total", "adv1", "adv2", "rest_sum", "balance"):
        if _num(val.get(k)) is not None:
            val[k] = round(val[k], 2)
    total, qty, qf = _num(val.get("total")), _num(val.get("qty")), _num(val.get("qty_fact"))
    price = total / qty if total is not None and qty else None
    val["_price"] = price
    q_calc = qf if qf else qty
    total_fact = round(price * q_calc, 2) if price is not None and q_calc else total
    # 1.27.0: доставка контейнера — частка рядка за вагою; входить у вартість, 2-гу частину (частка) і залишок
    ship = _num(val.get("_ship_cost")) if total is not None else None
    ship = round(ship, 2) if ship else 0.0
    ship2 = _num(val.get("_ship2"))
    ship2 = 70.0 if ship2 is None else ship2
    goods_fact = total_fact
    if total_fact is not None and ship:
        total_fact = round(total_fact + ship, 2)
    val["_total_fact"] = total_fact
    if price is not None and not qf:
        fc.add("_total_fact")
    # Частки авансу партії (колонки R:S:T файла, у %); якщо колонок немає — типові з settings.json
    # Пріоритет (для кожної частки окремо): ручна в рядку → умови постачальника (лист «Постачальники») → типова
    s1, s2, s3, srcs, dflt = _eff_shares(val, zs)
    val["_share_src"] = _L("ручні") if "row" in srcs else (_L("постачальник") if "supplier" in srcs else _L("типові"))
    has_shares = any(x is not None for x in (s1, s2, s3))
    sh1 = s1 / 100.0 if s1 is not None else dflt[0] / 100.0
    sh2 = s2 / 100.0 if s2 is not None else dflt[1] / 100.0
    if has_shares and abs((s1 or 0) + (s2 or 0) + (s3 or 0) - 100) > 0.01:
        problems.append(Problem("ZShareSum", label, row, code,
                                _L("частки авансу {p1:g} / {p2:g} / {p3:g} % — сума {p4:g} ≠ 100", p1=s1 or 0, p2=s2 or 0, p3=s3 or 0, p4=(s1 or 0) + (s2 or 0) + (s3 or 0)), field="share1"))
    a1 = _num(val.get("adv1"))
    if a1 is None and total is not None:
        val["adv1"] = a1 = round(total * sh1, 2)
    if price is not None:
        # Умови без 3-ї частини (напр. 40/60/0): 2-га частина рахується як залишок — вартість за фактом − 1-ша
        s3_eff = s3 if s3 is not None else dflt[2]
        no_third = abs(s3_eff) < 1e-9
        # 1.25.0: 2-га частина (60%) — від фактичної кількості: ціна × факт × частка 2 (без факту — від планової, прогноз)
        a2_calc = round(total_fact - (a1 or 0), 2) if no_third else round(goods_fact * sh2 + ship * ship2 / 100, 2)
        a2 = _num(val.get("adv2"))
        if a2:
            # 1.25.0: оплачена 2-га частина — фактично сплачена сума (могла рахуватись за старим правилом від
            # планової кількості); розбіжність із розрахунком від факту не є помилкою — залишок рахується від неї
            if qf and abs(a2 - a2_calc) > tol and val.get("adv2_date") is None \
                    and "adv2" not in val.get("_manual_money", ()):
                basis = (_L("за фактичною вартістю {total_fact:,.2f} − 1-ша частина", total_fact=total_fact)
                         if no_third else _L("за фактичною вартістю {total_fact:,.2f} × {p1:g}%", total_fact=total_fact, p1=sh2 * 100))
                problems.append(Problem("ZCalcMismatch", label, row, code,
                                        _L("2-га частина: у файлі {a2:,.2f}, {basis} — {a2_calc:,.2f} (використано значення файла)", a2=a2, basis=basis, a2_calc=a2_calc), field="adv2"))
        else:
            # 1.24.1: 2-га частина оплачена, а суми у файлі немає (файл лаків без колонки суми) — рахуємо за умовами,
            # інакше «Неоплачено» порожнє й ZUnpaidUnknown; оплачену суму в звіті ховають правила партії
            val["adv2"] = a2 = a2_calc
        if not qf and val.get("adv2_date") is None and a2 is not None:
            fc.add("adv2")
        # 1.27.0: факт внесли після оплати 2-ї частини — сума 2-ї зафіксована, різниця переходить у залишок
        if (qf or ship) and val.get("adv2_date") is not None and not no_third and a2 is not None \
                and abs(a2 - a2_calc) > tol:
            problems.append(Problem("ZFactAfterPaid2", label, row, code,
                                    _L("2-гу частину сплачено {a2:,.2f}, а за поточним розрахунком (фактична кількість", a2=a2)
                                    + (_L(", доставка контейнера") if ship else "") + _L(") вона була б {a2_calc:,.2f}: різниця {p1:+,.2f} перенесена в залишкову суму", a2_calc=a2_calc, p1=a2_calc - a2),
                                    field="qty_fact"))
        rest_calc = round(total_fact - (a1 or 0) - (a2 or 0), 2)
        r = _num(val.get("rest_sum"))
        if r:
            # 1.26.0: сплачена або введена вручну залишкова сума — факт, не помилка
            if qf and abs(r - rest_calc) > tol and val.get("rest_paid_date") is None \
                    and "rest_sum" not in val.get("_manual_money", ()):
                problems.append(Problem("ZCalcMismatch", label, row, code,
                                        _L("Залишкова сума: у файлі {r:,.2f}, розрахунок (факт {qf:g} @@UNIT@@ × ціна − аванси) "
            "{rest_calc:,.2f} (використано значення файла)", r=r, qf=qf, rest_calc=rest_calc), field="rest_sum"))
        elif val.get("rest_paid_date") is None and abs(rest_calc) >= 0.005:
            val["rest_sum"] = rest_calc  # від'ємне — переплата (ZOverpaid), у план оплат не йде
        if not qf and val.get("rest_paid_date") is None and _num(val.get("rest_sum")) is not None:
            fc.add("rest_sum")
    f = zs.get("forecast", {})
    lt = lt or {}
    val["_delivery_real"] = val.get("delivery_date")
    if f.get("enabled", True):
        if val.get("delivery_date") is None and val.get("adv2_date") is None and val.get("prod_date"):
            # 60% ще не оплачено: відвантаження не раніше оплати, а оплата не раніше сьогодні
            val["delivery_date"] = max(val["prod_date"], today) + dt.timedelta(days=int(lt.get("transit_days", 60)))
            fc.add("delivery_date")
    if val.get("rest_date") is None and val.get("rest_paid_date") is None and val.get("port_date"):
        # Правило 1.15.0/1.16.0: оплата залишку — від фактичної дати відправлення з порту (як формула файла заявок);
        # днів: ручні в рядку (port_days) → постачальник → типові (rest_after_port_days)
        pd_ = _num(val.get("port_days"))
        days = int(pd_) if pd_ is not None and pd_ >= 0 else int(lt.get("rest_after_port_days", 20))
        val["rest_date"] = val["port_date"] + dt.timedelta(days=days)
    elif f.get("enabled", True) and val.get("rest_date") is None and val.get("rest_paid_date") is None:
        # 1.16.0: лише прогноз — від дати оплати 2-ї частини авансу (фактичної; якщо не оплачено — планової:
        # пізніша з (дата виготовлення, сьогодні)) + rest_days
        base = val.get("adv2_date") or (max(val["prod_date"], today) if val.get("prod_date") else None)
        if base is not None:
            val["rest_date"] = base + dt.timedelta(days=int(lt.get("rest_days", 60)))
            fc.add("rest_date")
    return fc


def _check_dates(val, zs, today, problems, Problem, label, row, code, src, settings):
    """Послідовність дат (заявка ≤ 20% ≤ виготовлення ≤ 60% ≤ поставка ≤ оплата залишку) і заявка без авансу."""
    seq = [(f, val.get(f)) for f in zs.get("date_order", []) if val.get(f) is not None
           and not (f == "delivery_date" and val.get("_delivery_real") is None)]
    for (f1, d1), (f2, d2) in zip(seq, seq[1:]):
        if d2 < d1:
            problems.append(Problem("ZDateOrder", label, row, code,
                                    _L("«{p1}» {d2:%d.%m.%Y} раніше за «{p2}» {d1:%d.%m.%Y} — перевірте дати", p1=_src_title(src, settings, f2), d2=d2, p2=_src_title(src, settings, f1), d1=d1),
                                    field=f2))
    n = int(zs.get("no_advance_warn_days", 30))
    dr = val.get("date_req")
    if dr and val.get("adv1_date") is None and (today - dr).days > n:
        problems.append(Problem("ZNoAdvance", label, row, code,
                                _L("заявка від {dr:%d.%m.%Y} ({p1} дн.) без оплати 1-ї частини — постачальник не взяв "
            "її в роботу", dr=dr, p1=(today - dr).days), field="adv1_date"))


def _unpaid(val, zs, problems, Problem, label, row, code):
    """Загальна вартість − суми частин, дата оплати яких заповнена. None, якщо даних бракує."""
    total = val.get("_total_fact", val.get("total"))
    if total is None:
        return None
    paid = 0
    for part in zs.get("unpaid_parts", []):
        if val.get(part["paid_if"]) is None:
            continue
        if val.get("_final_second") and part["sum"] == "adv2":
            continue   # 1.21.0: 2-га частина перенесена в «Завершальну оплату» (rest_sum) — не рахувати двічі
        v = val.get(part["sum"])
        if v is None:
            problems.append(Problem("ZUnpaidUnknown", label, row, code,
                                    _L("частину «{p1}» оплачено, але її сума порожня — «Неоплачено» не обчислено", p1=part['sum']), field=part["sum"]))
            return None
        paid += v
    rest = round(total - paid, 2)
    return 0 if abs(rest) < 0.005 else rest


def aggregate(batches, settings):
    """Підсумок кількох партій для рядка позиції: числа — сума видимих значень, дати — найраніша."""
    zs = settings["zayavky"]
    agg = {}
    agg["_fc"] = set()
    for c in zs["columns"]:
        vals = [b["v"].get(c["id"]) for b in batches if b["v"].get(c["id"]) is not None]
        if any(c["id"] in b["v"].get("_fc", ()) for b in batches):
            agg["_fc"].add(c["id"])
        if not vals:
            agg[c["id"]] = None
        elif c.get("format") == "date":
            ds = [v for v in vals if isinstance(v, dt.date)]
            agg[c["id"]] = (min(ds) if zs.get("multi_batch_dates", "earliest") == "earliest" else max(ds)) \
                if ds else None
        elif c.get("format") in ("qty", "money"):
            nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            agg[c["id"]] = round(sum(nums), 6) if nums else None
        else:
            agg[c["id"]] = vals[0]
    # 1.20.0: грошові колонки за валютами («id@валюта»)
    for b in batches:
        for k, v in b["v"].items():
            if isinstance(k, str) and "@" in k and isinstance(v, (int, float)) and not isinstance(v, bool):
                agg[k] = round((agg.get(k) or 0) + v, 6)
            if isinstance(k, str) and "@" in k and k in b["v"].get("_fc", ()):
                agg["_fc"].add(k)
    return agg


def output_columns(settings):
    """Колонки блоку «Заявки та оплати» для writer (той самий формат, що й _columns)."""
    zs = settings["zayavky"]
    return [{"id": ("z", c["id"]), "top": zs.get("block_title", "Заявки та оплати"), "sub": c["title"],
             "format": c.get("format", "text"), "subtotal": bool(c.get("subtotal"))}
            for c in zs["columns"]]


def describe(settings, labels, today, today_src):
    """Рядки для «Умови_обробки» — генеруються з тих самих налаштувань, що й обробка."""
    zs = settings["zayavky"]
    titles = {c["id"]: c["title"] for c in zs["columns"]}
    fld = settings["sources"]["zayavky"]["fields"]
    ft = lambda f: (fld.get(f, f)[0] if isinstance(fld.get(f, f), (list, tuple)) else fld.get(f, f))
    rows = [(_L("Заявки та оплати: ключ"),
             _L("«Внутренний код ТМЦ»; кожен рядок файла — окрема партія. Одна партія — дані в рядку "
            "позиції; кілька — рядок позиції = підсумок (суми видимих значень, дати — "
            "найраніші), партії згорнуті під ним (кнопка «+»)"))]
    for c in zs["columns"]:
        if c.get("field"):
            rows.append((_L("Заявки: {p1}", p1=c['title']),
                         _L("з «{p1}»", p1=ft(c['field'])) + (_L(", підсумовується") if c.get("subtotal") else "")))
    for rule in zs.get("hide_rules", []):
        rows.append((_L("Правило партії"),
                     _L("якщо «{p1}» заповнено — не виводити: ", p1=ft(rule['if']))
                     + ", ".join(f"«{titles.get(h, h)}»" for h in rule["hide"])))
    qsrc = (_L("«Кількість фактична, кг», якщо заповнена, інакше «Кількість, кг»")
            if zs.get("move_qty_source") == "fact_if_filled" else _L("«Кількість, кг»"))
    for i, rule in enumerate(zs.get("state_rules", []), 1):
        cond = (_L("«{p1}» ≤ сьогодні", p1=ft(rule['if'])) if rule.get("cond") == "reached"
                else _L("«{p1}» заповнено", p1=ft(rule['if'])))
        rows.append((_L("Стан партії (пріоритет {i})", i=i),
                     _L("якщо {cond} — кількість ({qsrc}) → «{p1}», «{p2}» не виводиться", cond=cond, qsrc=qsrc, p1=titles.get(rule['column'], rule['column']), p2=titles.get(zs.get('qty_column', 'qty')))))
    mk = settings.get("markup") or {}
    if mk.get("enabled"):                                       # 6.0: рядок умов лише коли посередник увімкнено
        rows.append((_L("Націнка посередника @@INT@@"),
                     _L("усі суми платежів — «@@INT_SUPPLIER@@» (суфікс у назві колонки); поруч — "
                "«@@INT_MARKUP@@» = сума × % / 100. % — окремий код → повний шлях "
                "папки «Группа ТМЦ» (шаблон виключень, лист «Націнка посередника») → типовий {p1:g} "
                "% («Налаштування»). @@INT_PAY_TOTAL@@ = сума + націнка (лист «План оплат»)", p1=float(mk.get('default_pct', 5)))))
    rows.append((_L("Валюта партії"),
                 _L("колонка «{p1}» (USD, EUR або UAH; порожньо — {p2}). Суми партії — у її валюті, без "
            "перерахунку за курсом: у «Зведенні» кожна грошова колонка ділиться на підколонки за "
            "валютами (якщо є не лише USD), «План оплат» — окремі суми й графіки для кожної "
            "валюти. Курс EUR → USD на листі «Параметри» — довідковий. Інша валюта — ZBadCurrency", p1=ft('currency'), p2=zs.get('currency_default', 'USD'))))
    rows.append((_L("Умови оплати без 3-ї частини (50/50, 40/60/0)"),
                 _L("2-га частина — завершальна: у «Зведенні» і «Плані оплат» — «Завершальна оплата», "
            "планова дата = планова дата виготовлення; після її оплати («Дата оплати авансу @@P2@@% "
            "(фактична)») партія — «У дорозі»")))
    rows.append((_L("1-ша частина = 0 % (післяоплата, лаки 0/100/0)"),
                 _L("виготовлення починається з дати заявки: «У виробництві» до планової дати "
            "виготовлення (заявка + production_days), далі «Склад постачальника» (готове, "
            "неоплачене); після оплати — «У дорозі»")))
    rows.append((_L("Планові дати вручну"),
                 _L("якщо у файлі заявок планову дату (виготовлення, поставки, завершальної оплати) "
            "введено замість формули — програма бере її, не перераховує (ZPlanDateManual)")))
    rows.append((_L("Маршрут і строки"),
                 _L("маршрут: лист «Постачальники» → корінь папки «Группа ТМЦ» (шаблон виключень, лист "
            "«Строки за папками») → «{p1}». Строки виготовлення / доставки: шаблон виключень "
            "(окремий код → папка) → постачальник → settings.json (lead_times, типово 50 + 60). "
            "Дата за шаблоном — ZLeadByFolder", p1=zs.get('route_default') or terms.route_label(terms.ROUTE_SEA))))
    rows.append((_L("У дорозі: пливе / їде Європою"),
                 _L("аванс @@P2@@% оплачено: маршрут «Море + Європа» — «У дорозі (пливе)», доки немає "
            "«Фактична дата прибуття в Польщу» (або «Фактична дата відправлення Європою») ≤ "
            "сьогодні; далі — «У дорозі (їде Європою)» (разом із часом на складі в Польщі до "
            "відправлення фури). «Європа» / «Україна» — одразу «їде». «Планова дата поставки в "
            "Європу» у звіті = «Планова дата доставки в Польщу» файла. Без планової дати — "
            "ZNoPolandPlan; планова минула, фактичної немає — ZPolandArrivalNotConfirmed (партія "
            "лишається «пливе»)")))
    rows.append((_L("Контейнер (кілька заявок одним вивозом)"),
                 _L("«№ контейнера» — наскрізна нумерація (1, 2, 3…), однаковий № — один контейнер, "
            "рядки будь-де; «Сума контейнера» — в одному рядку контейнера (без № — власна сума "
            "рядка). Сума ділиться між рядками за вагою (фактична кількість, без неї — планова), "
            "додається до вартості, 2-ї частини (частка постачальника «Доставка контейнера у 2-й "
            "частині, %», інакше «Параметри», типово 70 %) і залишку (решта); без 3-ї частини — "
            "уся у 2-й. Формули файла рахують одразу. План оплат — колонка «Група контейнера» і "
            "розділ «За контейнерами». ZContNoSum / ZContDupSum / ZContMixed / ZContNoTotal")))
    rows.append((_L("Без суми замовлення"),
                 _L("суми частин рядка без «Сума по замовленню» у план оплат не включаються "
            "(ZNoTotalPayments)")))
    rows.append((_L("Од. виміру"), _L("колонка «{p1}»; порожньо — @@UNIT@@; інша одиниця — ZUnitNotKg (кількість додається як є)", p1=ft('unit'))))
    rows.append((_L("Сьогодні"), f"{today:%d.%m.%Y} — {today_src}"))
    rows.append((_L("Дати-заглушки"),
                 _L("дати раніше {p1:%d.%m.%Y} (напр. 19.02.1900 = формула «порожньо + 50») вважаються "
            "порожніми (ZDateStub)", p1=_min_date(zs))))
    paid = ", ".join(_L("«{p1}» (якщо заповнено «{p2}»)", p1=titles.get(p['sum'], ft(p['sum'])), p2=ft(p['paid_if']))
                     for p in zs.get("unpaid_parts", []))
    rows.append((_L("Неоплачено, $"), _L("вартість за фактичною кількістю (ціна/@@UNIT@@ = «{p1}» / «{p2}»; поки факту немає — за "
            "плановою) мінус оплачені частини: {paid}", p1=ft('total'), p2=ft('qty'), paid=paid)))
    fz = zs.get("forecast", {})
    lt = settings.get("lead_times", {})
    rows.append((_L("Розрахунок сум"),
                 _L("частки авансу — з колонок «1-ша / 2-га / 3-тя частина авансу, %» партії (типово @@SCHEME_SP@@; "
            "без цих колонок — adv1_share / adv2_share із settings.json, сума ≠ 100 — "
            "ZShareSum); 1-ша частина — від планової вартості; звичайна 2-га — від фактичної "
            "вартості (ціна × фактична кількість × частка 2; без факту — прогноз від планової); "
            "без 3-ї частини 2-га = вартість − 1-ша; залишок = фактична вартість − обидві "
            "частини або, без факту, планова вартість − обидві частини. Прогнозні суми "
            "позначаються сірим курсивом. Розбіжність файла з розрахунком при відомому факті — "
            "ZCalcMismatch")))
    rows.append((_L("Прогнози (сірий курсив)"),
                 _L("порожня «Орієнтовна дата поставки» (@@P2@@% не оплачено) = пізніша з (дата "
            "виготовлення, сьогодні) + {p1} дн.; порожня планова дата залишку без «{p2}» = дата "
            "оплати 2-ї частини авансу (фактична, інакше планова — пізніша з (дата виготовлення, "
            "сьогодні)) + {p3} дн. (або строк постачальника)", p1=lt.get('transit_days', 60), p2=ft('port_date'), p3=lt.get('rest_days', 60))
                 if fz.get("enabled", True) else _L("вимкнено")))
    rows.append((_L("Планова дата оплати залишку"),
                 _L("«{p1}» = «{p2}» (вводиться вручну) + днів: «{p3}» у рядку → строк постачальника "
            "(лист «Постачальники») → типові {p4} дн. — так само рахує формула файла заявок; "
            "поки дати відправлення з порту немає — прогноз (див. «Прогнози»)", p1=ft('rest_date'), p2=ft('port_date'), p3=ft('port_days'), p4=lt.get('rest_after_port_days', 20))))
    rows.append((_L("Строки (settings.json → lead_times)"),
                 _L("виготовлення = оплата @@P1@@% + {p1} дн.; поставка = оплата @@P2@@% + {p2} дн.; оплата "
            "залишку = відправлення з порту + {p3} дн. (без дати порту — прогноз: оплата 2-ї "
            "частини + {p4} дн.). Ті самі числа — на листі «Параметри» файла заявок (розбіжність "
            "— ZLeadMismatch)", p1=lt.get('production_days', 50), p2=lt.get('transit_days', 60), p3=lt.get('rest_after_port_days', 20), p4=lt.get('rest_days', 60))))
    rows.append((_L("Умови без 3-ї частини (напр. 40/60/0)"),
                 _L("2-га частина = вартість за фактичною кількістю, або за плановою без факту, − 1-ша "
            "частина")))
    rows.append((zs.get("overpaid_title", "Переплата / до повернення"),
                 _L("від'ємна залишкова сума (фактична кількість менша за оплачену) у план оплат не "
            "включається, показується окремим рядком на листі «План оплат»; ZOverpaid у "
            "«Проблеми»")))
    rows.append((_L("Перевірки дат"),
                 _L("порядок: ") + " ≤ ".join(f"«{ft(f)}»" for f in zs.get("date_order", []))
                 + _L(" (ZDateOrder); заявка без авансу @@P1@@% понад {p1} дн. (ZNoAdvance); дати до 1901 або "
            "після {p2} р. — порожні (ZDateStub)", p1=zs.get('no_advance_warn_days', 30), p2=zs.get('max_valid_year', 2100))))
    rows.append((_L("Планові дати"),
                 _L("«{p1}» = «{p2}» (поки @@P1@@% не оплачено); «{p3}» = «{p4}» (поки @@P2@@% не оплачено)", p1=titles.get('adv1_plan'), p2=ft('date_req'), p3=titles.get('adv2_plan'), p4=ft('prod_date'))))
    pp = zs.get("payment_plan", {})
    rows.append((_L("План оплат"),
                 _L("лист «{p1}»: лише неоплачені частини (", p1=pp.get('sheet', 'План оплат'))
                 + ", ".join(_L("{p1} — планова дата «{p2}»", p1=pt['title'], p2=ft(pt['plan'])) for pt in zs.get("payment_types", []))
                 + _L("). Режим і кількість днів вибираються у клітинках листа; «сьогодні» там — функція "
            "TODAY() (дата відкриття файла). Платежі без планової дати в план не потрапляють і "
            "рахуються окремо")))
    rows.append((_L("Прихід"),
                 _L("партії із заповненим «Прихід» у вхідному файлі не включаються (кількість уже в "
            "Залишках), ZArrived у «Проблеми»") if zs.get("skip_arrived", True)
                 else _L("колонка «Прихід» вхідного файла не використовується")))
    return rows
