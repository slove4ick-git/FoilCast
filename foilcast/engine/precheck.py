"""Перевірка перед запуском (без формування Excel): що програма побачила у кожному файлі і що підозріло.

Використовує ті самі функції читання, що й run_processing (SSOT), тому результат збігається з обробкою.
"""
import datetime as dt
import os
import re

from . import readers, zayavky, freshness, importing, problem_info, terms
from .processor import (
    Problem, PROBLEM_TITLES, _Ctx, _aggregate_zalyshky, _check_days_consistency, _check_maybe_arrived,
    _index_unique, _read_source, _source_metrics, ProcessingError,
)
from .settings import load_effective
from foilcast.i18n import _L

_DATE_RE = re.compile(r"(\d{2}\.\d{2}\.\d{4})")
# Що показувати користувачу як «помилки» в перевірці (решта — службова інформація)
ATTENTION = {"StaleFiles", "ZDateOrder", "ZBadDate", "ZDateStub", "NoFormulaCache", "ZShareSum", "ZUnknownSupplier",
             "ZCalcMismatch", "ZNoAdvance", "NotNumber", "BadDate", "EmptyCode", "HeaderMoved", "FooterCount",
             "ZLeadMismatch", "DaysMismatch"}


def check(paths, settings=None):
    """paths: {role: path}. -> {role: {"ok": bool, "rows": n, "info": str, "issues": {kind: n}, "error": str}}."""
    settings = settings or load_effective()[0]
    out = {}
    ctx = _Ctx(None, None)
    today = None  # визначається з Залишків (D1), якщо вони є серед paths
    srcs = {}
    source_problems = {}
    zay = {}
    order = sorted(paths, key=lambda k: 0 if k == "zalyshky" else 1)
    for sid in order:
        path = paths[sid]
        if not path:
            continue
        if sid != "zalyshky" and today is None:
            today = freshness.resolve_today(settings, srcs.get("zalyshky"), [], Problem)[0]
        cfg = settings["sources"][sid]
        probs = []
        signature_before = file_signature(path)
        try:
            src = _read_source(sid, path, cfg, settings, probs, ctx)
        except ProcessingError as exc:
            out[sid] = {"ok": False, "rows": 0, "info": "", "issues": {}, "all_issues": {},
                        "critical": {}, "severity": {1: 0, 2: 0, 3: 0}, "error": str(exc),
                        "signature": signature_before, "changed_during_check": False}
            continue
        except Exception as exc:  # noqa: BLE001 — перевірка не повинна валити GUI
            out[sid] = {"ok": False, "rows": 0, "info": "", "issues": {}, "all_issues": {},
                        "critical": {}, "severity": {1: 0, 2: 0, 3: 0},
                        "error": _L("файл не прочитано ({p1})", p1=type(exc).__name__),
                        "signature": signature_before, "changed_during_check": False}
            continue
        srcs[sid] = src
        source_problems[sid] = probs
        info = ""
        if sid == "zalyshky":
            codes = {r["code"] for r in src["records"]}
            sd = freshness.stock_date(src)         # дата з заголовка «Остаток на …» або з колонки as_of
            info = _L("{p1} позицій", p1=len(codes)) + (_L(", дата {sd:%d.%m}", sd=sd) if sd else "")
            kg_units = {readers.norm_header(u) for u in settings.get("unit_kg", ["@@UNIT@@", "kg", ""])}
            for record in src["records"]:
                unit = readers.norm_header(record["v"].get("unit"))
                if unit and unit not in kg_units:
                    probs.append(Problem("UnitNotKg", src["label"], record["row"], record["code"],
                                         _L("одиниця виміру «{p1}» не @@UNIT@@ — «Всього» не буде розраховано коректно", p1=record['v'].get('unit'))))
        elif sid == "spysano":
            ds = [readers.parse_date(r["v"].get("date")) for r in src["records"]]
            ds = [d for d in ds if d]
            info = _L("{p1} операцій", p1=len(src['records'])) + (f", {min(ds):%d.%m.%Y}–{max(ds):%d.%m.%Y}" if ds else "")
        elif sid == "dovidnyk":
            info = _L("{p1} позицій", p1=len({r['code'] for r in src['records']}))
        elif sid == "zayavky":
            try:
                fcells = readers.formula_cells(src["path"], src["sheet"])
            except Exception:
                fcells = set()
            sups = zayavky.load_suppliers(path)
            price_log = []
            z = zayavky.process(src, settings, probs, today, fcells, Problem, sups, price_log)
            zay = z
            n = sum(len(b) for b in z.values())
            arrived = sum(1 for p in probs if p.kind == "ZArrived")
            info = _L("{n} партій", n=n) + (_L(" (+{arrived} з «Прихід» — не враховуються)", arrived=arrived) if arrived else "")
        data_date, date_source = freshness.source_data_date(sid, src, settings)
        signature_after = file_signature(path)
        out[sid] = {
            "ok": True, "rows": len(src["records"]), "info": info, "issues": {}, "all_issues": {},
            "critical": {}, "severity": {1: 0, 2: 0, 3: 0}, "error": "",
            "signature": signature_after, "changed_during_check": signature_before != signature_after,
            "file": os.path.basename(path), "sheet": src["sheet"], "header_row": src["header_row"],
            "file_mtime": _file_mtime(path), "data_date": data_date, "date_source": date_source,
            "metrics": _source_metrics(sid, src),
        }

    cross_problems = []
    catalog_index = {}
    if "dovidnyk" in srcs:
        catalog_index = _index_unique(srcs["dovidnyk"], source_problems["dovidnyk"])
    if "zalyshky" in srcs:
        zal = _aggregate_zalyshky(srcs["zalyshky"], settings, source_problems["zalyshky"])
        if catalog_index:
            # 1.18.0 Ф7: на дату звіту (дата залишків), як у run_processing
            _check_days_consistency(zal, catalog_index, srcs["dovidnyk"],
                                    freshness.resolve_today(settings, srcs.get("zalyshky"), [], Problem)[0],
                                    cross_problems)
        if zay and "zayavky" in srcs:
            _check_maybe_arrived(zay, zal, srcs["zayavky"]["label"], settings,
                                 source_problems["zayavky"], Problem)
    ex_path = settings.get("exceptions_file") or ""
    if ex_path and not os.path.isabs(ex_path):
        from .settings import app_root
        ex_path = os.path.join(app_root(), ex_path)
    from . import exceptions
    _, ex_warn = exceptions.load(ex_path, settings.get("exceptions_sheet", "Виключені групи"))
    if ex_warn:
        cross_problems.append(Problem("ExceptionsFile", _L("Шаблон виключень"), None, "", ex_warn))

    # D2: свіжість файлів — попередження в картках, яких це стосується
    if srcs.get("zalyshky"):
        if today is None:
            today = freshness.resolve_today(settings, srcs.get("zalyshky"), [], Problem)[0]
        probs = []
        freshness.check(settings, srcs, today, probs, Problem)
        # джерело попередження — за ідентифікатором (Problem.sid), а не за підписом; «Системна дата» показується в картці залишків
        target = {"spysano": "spysano", "zayavky": "zayavky", "system_date": "zalyshky", "zalyshky": "zalyshky"}
        for p in probs:
            sid = target.get(p.sid or terms.source_id(p.source, settings), "zalyshky")
            if sid in source_problems:
                source_problems[sid].append(p)
    # 3.0: перевірки імпорту (дублі, написання груп, варіанти кодів, сумнівні значення) — у картки джерел або «загальні»
    if srcs:
        vprobs = []
        importing.validate_sources(srcs, settings, today, vprobs, Problem)
        for p in vprobs:
            if p.sid and p.sid in source_problems:
                source_problems[p.sid].append(p)
            else:
                cross_problems.append(p)
    if cross_problems:
        out["_global"] = {"ok": True, "rows": 0, "info": "", "issues": {}, "all_issues": {},
                          "critical": {}, "severity": {1: 0, 2: 0, 3: 0}, "error": "",
                          "signature": None, "changed_during_check": False}
        source_problems["_global"] = cross_problems
    for sid, probs in source_problems.items():
        if sid not in out:
            continue
        out[sid].update(_summarize(probs))
        # 1.31.0: зауваження для вікна «Перевір перед формуванням» (людською мовою, з місцем у файлі)
        fpath = paths.get(sid) if sid != "_global" else None
        sheet = (srcs.get(sid) or {}).get("sheet")
        items = []
        for pr in probs:
            if pr.kind not in ATTENTION and problem_info.level(pr.kind) == 3 and len(items) > 200:
                continue
            h = problem_info.human(pr, os.path.basename(fpath) if fpath else None, sheet)
            h.update({"kind": pr.kind, "path": fpath, "sheet": sheet, "row": pr.row})
            items.append(h)
        out[sid]["items"] = items[:500]
        stale = [p.text for p in probs if p.kind == "StaleFiles"]
        if stale:
            out[sid]["stale"] = stale
    return out


def file_signature(path):
    try:
        stat = os.stat(path)
    except OSError:
        return None
    return stat.st_size, getattr(stat, "st_mtime_ns", int(stat.st_mtime * 1_000_000_000))


def _file_mtime(path):
    try:
        return dt.datetime.fromtimestamp(os.path.getmtime(path))
    except OSError:
        return None


def _summarize(problems):
    from . import problem_info
    all_issues, issues, critical = {}, {}, {}
    for problem in problems:
        all_issues[problem.kind] = all_issues.get(problem.kind, 0) + 1
        level = problem_info.level(problem.kind)
        if problem.kind in ATTENTION or level in (1, 2):
            issues[problem.kind] = issues.get(problem.kind, 0) + 1
        if level == 1:
            critical[problem.kind] = critical.get(problem.kind, 0) + 1
    return {"issues": issues, "all_issues": all_issues, "critical": critical,
            "severity": problem_info.counts(problems)}


def describe_issues(issues):
    """{kind: n} -> короткий текст для людини."""
    return "; ".join(f"{PROBLEM_TITLES.get(k, k).replace(_L('Заявки: '), '').replace('Заявки: ', '')} — {n}" for k, n in
                     sorted(issues.items(), key=lambda kv: -kv[1]))
