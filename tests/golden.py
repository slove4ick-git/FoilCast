"""Золотий еталон (фаза 2): повний знімок результатів на СИНТЕТИЧНИХ даних.

Режими:
    python tests/golden.py --write [ПАПКА]    записати еталон (типово tests/fixtures/golden)
    python tests/golden.py --check [ПАПКА]    порівняти поточний код з еталоном (код виходу 0 — збіг)
    python tests/golden.py --show             лише надрукувати підсумок сценаріїв

Що знімається (кожен сценарій — окремий JSON):
  workbook_*  — усі аркуші книги результату: порядок, видимість, розмір, усі клітинки (значення / формула, формат числа,
                заливка, жирність, колір шрифту), об'єднання, закріплення, ширини колонок, групування рядків, умовне
                форматування, перевірки даних, імена, ім'я файла результату (дата → <DATE>);
  settings    — effective settings за типових налаштувань (після isolate);
  meta        — поля результату run_processing без шляхів і часу (проблеми, лічильники).
Правила знімка: тимчасові шляхи → <TMP>, час виконання не береться, float округлюються до 6 знаків.
Еталон знято з дерева 0.1.0 ДО змін фази 2; дозволені відмінності фіксуються в tests/golden_allowed.json
(лише осмислені зміни, кожна з поясненням).
"""
import datetime as dt
import gzip
import hashlib
import json
import os
import re
import sys
import tempfile
import warnings

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()
warnings.filterwarnings("ignore")

import openpyxl  # noqa: E402

DEFAULT_DIR = os.path.join(ROOT, "tests", "fixtures", "golden")
TODAY = "2026-11-13"
# 0.10.0: еталон не залежить від дня запуску — системна дата (freshness.system_today, SSOT) і дата збереження
# вхідних файлів фіксуються; без цього еталон «старів» щодня (лист «Для бухгалтерії», графік по тижнях, «Проблеми»).
SYSTEM_DAY = dt.date(2026, 12, 26)


def _freeze_clock():
    from foilcast.engine import freshness
    freshness.system_today = lambda: SYSTEM_DAY




# ------------------------------------------------------------------------------------------------ нормалізація
_NOW = dt.datetime.now()
_TS_RX = [
    (re.compile(re.escape(_NOW.strftime("%Y-%m-%d")) + r"[ T]\d{2}:\d{2}(:\d{2})?(\.\d+)?"), "<NOW>"),
    (re.compile(re.escape(_NOW.strftime("%d.%m.%Y")) + r" \d{2}:\d{2}(:\d{2})?"), "<NOW>"),
    (re.compile(re.escape(_NOW.strftime("%Y-%m-%d")) + r"_\d{6}"), "<DATE>_<TIME>"),
    (re.compile(re.escape(_NOW.strftime("%Y%m%d")) + r"_\d{6}"), "<DATE>_<TIME>"),
]


def _norm(v, tmp):
    if isinstance(v, (dt.datetime, dt.date)):
        s = v.isoformat()
        for rx, rep in _TS_RX:
            s = rx.sub(rep, s)
        return s
    if isinstance(v, float):
        return round(v, 6)
    if isinstance(v, str):
        s = v
        tmp_posix = tmp.replace("\\", "/")
        if tmp in s or tmp_posix in s:
            s = s.replace(tmp, "<TMP>").replace(tmp_posix, "<TMP>").replace("\\", "/")
        else:
            temp_root = tempfile.gettempdir().replace("\\", "/").rstrip("/")
            temp_root_rx = re.escape(temp_root).replace("/", r"[\\/]")
            match = re.search(temp_root_rx, s, re.I)
            if match:
                s = s[:match.start()] + s[match.start():].replace("\\", "/")
                s = re.sub(temp_root_rx + "/", "/tmp/", s, flags=re.I)
        s = re.sub(r"foilcast_[a-z0-9_]{6,}", "<TMPNAME>", s)
        for rx, rep in _TS_RX:
            s = rx.sub(rep, s)
        return s
    if isinstance(v, dict):
        return {k: _norm(x, tmp) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [_norm(x, tmp) for x in v]
    if v is None or isinstance(v, (int, bool)):
        return v
    return str(v)


def _cell(c, tmp):
    v = _norm(c.value, tmp)
    fill = c.fill.fgColor.rgb if c.fill and c.fill.fill_type else None
    font = c.font
    col = None
    try:
        col = font.color.rgb if font and font.color and isinstance(font.color.rgb, str) else None
    except Exception:  # noqa: BLE001
        col = None
    return [v, c.number_format if c.number_format != "General" else None, fill, bool(font.b) if font else False, col]


def dump_workbook(path, tmp):
    wb = openpyxl.load_workbook(path)           # формули як є
    out = {"sheetnames": wb.sheetnames, "sheets": {}}
    out["defined_names"] = sorted(str(n) for n in wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else []
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is None and not (c.fill and c.fill.fill_type):
                    continue
                cells[c.coordinate] = _cell(c, tmp)
        dv = []
        for d in ws.data_validations.dataValidation if ws.data_validations else []:
            dv.append([str(d.sqref), d.type, d.formula1])
        cf = []
        for rng, rules in ws.conditional_formatting._cf_rules.items() if ws.conditional_formatting else []:
            cf.append([str(rng.sqref), [[r.type, r.formula and list(r.formula), r.operator] for r in rules]])
        out["sheets"][ws.title] = {
            "state": ws.sheet_state, "dims": ws.dimensions,
            "merged": sorted(str(m) for m in ws.merged_cells.ranges),
            "freeze": ws.freeze_panes,
            "col_width": {k: round(v.width, 3) for k, v in sorted(ws.column_dimensions.items()) if v.width},
            "col_hidden": sorted(k for k, v in ws.column_dimensions.items() if v.hidden),
            "col_outline": {k: v.outlineLevel for k, v in sorted(ws.column_dimensions.items()) if v.outlineLevel},
            "row_outline": {k: v.outlineLevel for k, v in sorted(ws.row_dimensions.items()) if v.outlineLevel},
            "row_hidden": sorted(k for k, v in ws.row_dimensions.items() if v.hidden),
            "data_validations": sorted(dv, key=str),
            "cond_formats": sorted(cf, key=str),
            "autofilter": ws.auto_filter.ref,
            "cells": cells,
        }
    return out


def _clean_meta(r, tmp):
    keep = {}
    for k, v in sorted(r.items()):
        if k in ("seconds", "elapsed", "duration", "t"):
            continue
        keep[k] = _norm(json.loads(json.dumps(v, default=str, ensure_ascii=False)), tmp) if not isinstance(v, str) else _norm(v, tmp)
    return keep


def _basename(p, tmp):
    b = os.path.basename(p)
    for rx, rep in _TS_RX:
        b = rx.sub(rep, b)
    b = re.sub(r"\d{4}-\d{2}-\d{2}", "<DATE>", b)
    # 0.1.0: два звіти в одну секунду отримують суфікс _2 (програма не перезаписує файл) — на швидкому CI це траплялось, на повільному ні;
    # суфікс не є частиною поведінки, яку фіксує еталон
    return re.sub(r"(<TIME>)_\d+(\.[A-Za-z0-9]+)$", r"\1\2", b)


# ------------------------------------------------------------------------------------------------ сценарії
def scenarios():
    from tests import synth
    from foilcast.engine import run_processing as _run_processing, selfcheck, exceptions
    from foilcast.engine import zayavky_file as zf
    _freeze_clock()

    def run_processing(paths, *a, **kw):
        ts = dt.datetime(SYSTEM_DAY.year, SYSTEM_DAY.month, SYSTEM_DAY.day, 12, 0).timestamp()
        for f in paths.values():
            if f and os.path.isfile(f):
                os.utime(f, (ts, ts))
        return _run_processing(paths, *a, **kw)
    from foilcast.engine.settings import load_effective

    res = {}
    tmp = tempfile.mkdtemp(prefix="foilcast_golden_")

    def snap(name, r, extra=None):
        d = {"output_name": _basename(r["output_path"], tmp), "workbook": dump_workbook(r["output_path"], tmp),
             "summary_only": dump_workbook(os.path.splitext(r["output_path"])[0] + "_Зведення.xlsx", tmp),
             "meta": _clean_meta({k: v for k, v in r.items() if k not in ("output_path", "payplan_summary", "last_plan")}, tmp)}
        if extra:
            d.update(extra)
        res[name] = d

    exf = os.path.join(tmp, "exceptions_default.xlsx")
    exceptions.write_template(exf)
    ov = {"zayavky": {"today": TODAY}, "exceptions_file": exf}

    # G1: типова синтетика фольги (Залишки + Списано + Довідник + Заявки)
    p = synth.make_all(os.path.join(tmp, "in1"))
    snap("g1_synth_foil", run_processing(p, os.path.join(tmp, "o1"), overrides=ov))
    # G1b: те саме, лише з активними позиціями
    snap("g1b_synth_active", run_processing(p, os.path.join(tmp, "o1b"), overrides={**ov, "only_active": True,
                                                                                    "only_with_activity": True}))
    # G1c: значення замість формул у підсумках
    snap("g1c_synth_values", run_processing(p, os.path.join(tmp, "o1c"), overrides={**ov, "subtotals": "values"}))

    # G2: з історією списань для прогнозу закупівель
    spf = os.path.join(tmp, "in1", "sp_fc.xlsx")
    w = openpyxl.Workbook()
    s = w.active
    for _ in range(4):
        s.append(["Звіт"])
    s.append(["Дата операции", "Внутренний код ТМЦ", "Объект учёта", "Кол-во", "Группа ТМЦ"])
    for m in (8, 9, 10):
        s.append([dt.datetime(2026, m, 15), 90001, "Тест фольга А", 300, "Материалы - Папір - Фольга - Фольга закупівельна - Тест"])
    w.save(spf)
    snap("g2_synth_forecast", run_processing({**p, "spysano": spf}, os.path.join(tmp, "o2"), overrides=ov))

    # G3: selfcheck-синтетика: фольга + лаки + підсумковий план оплат
    q = selfcheck._synth(os.path.join(tmp, "in3"))
    ov3 = {"zayavky": {"today": TODAY}, "exceptions_file": exf, "only_with_activity": True}
    rf = run_processing({k: q[k] for k in ("zalyshky", "spysano", "dovidnyk", "zayavky")}, os.path.join(tmp, "o3"), overrides=ov3)
    snap("g3_foil_selfcheck", rf)
    rl = run_processing({"dovidnyk": q["dovidnyk"], "zayavky": q["zayavky_lak"]}, os.path.join(tmp, "o3"),
                        overrides={**ov3, "profile": "lak"})
    snap("g3_lak_selfcheck", rl)
    if rl.get("payplan_summary") and os.path.isfile(rl["payplan_summary"]):
        res["g3_payplan_summary"] = {"output_name": _basename(rl["payplan_summary"], tmp),
                                     "workbook": dump_workbook(rl["payplan_summary"], tmp)}

    # G4: порожні файли заявок (фольга й лаки)
    for prof in ("foil", "lak"):
        blank = os.path.join(tmp, f"blank_{prof}.xlsx")
        zf.main(["--new", blank, "--profile", prof])
        res[f"g4_blank_zayavky_{prof}"] = {"workbook": dump_workbook(blank, tmp)}

    # G5: шаблон виключень
    res["g5_exceptions_template"] = {"workbook": dump_workbook(exf, tmp)}

    # G6: effective settings (типові)
    eff, warns, _path = load_effective()
    res["g6_settings"] = {"effective": _norm(json.loads(json.dumps(eff, ensure_ascii=False, default=str, sort_keys=True)), tmp),
                          "warnings": _norm(json.loads(json.dumps(warns, default=str)), tmp)}
    return res, tmp


def _digest(obj):
    return hashlib.sha256(json.dumps(obj, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def _save(path, data):
    """JSON у gzip без часової мітки: байти відтворювані, файл у ~20 разів менший."""
    raw = json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    with open(path, "wb") as fh:
        with gzip.GzipFile(fileobj=fh, mode="wb", mtime=0, compresslevel=9) as gz:
            gz.write(raw)


def _load(path):
    with gzip.open(path, "rb") as fh:
        return json.loads(fh.read().decode("utf-8"))


def write(dirpath):
    res, _ = scenarios()
    os.makedirs(dirpath, exist_ok=True)
    idx = {}
    for name, data in res.items():
        _save(os.path.join(dirpath, name + ".json.gz"), data)
        idx[name] = _digest(data)
    with open(os.path.join(dirpath, "INDEX.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(idx, fh, ensure_ascii=False, indent=1, sort_keys=True)
        fh.write("\n")
    print(f"Еталон записано: {dirpath} ({len(res)} сценаріїв)")
    return 0


def _diff(a, b, path="", out=None, limit=40):
    out = [] if out is None else out
    if len(out) >= limit:
        return out
    if type(a) != type(b):
        out.append((path, a, b))
    elif isinstance(a, dict):
        for k in sorted(set(a) | set(b)):
            if k not in a:
                out.append((f"{path}/{k}", "<немає>", b[k]))
            elif k not in b:
                out.append((f"{path}/{k}", a[k], "<немає>"))
            else:
                _diff(a[k], b[k], f"{path}/{k}", out, limit)
            if len(out) >= limit:
                break
    elif isinstance(a, list):
        if len(a) != len(b):
            out.append((path + "[len]", len(a), len(b)))
        for i, (x, y) in enumerate(zip(a, b)):
            _diff(x, y, f"{path}[{i}]", out, limit)
            if len(out) >= limit:
                break
    elif a != b:
        out.append((path, a, b))
    return out


# Версія програми й дата релізу змінюються з кожним випуском і не є частиною «поведінки» — нормалізуються з обох боків.
BASELINE_VERSIONS = ("0.1.0",)       # версії, з яких знято еталон
_VER_RX = [(re.compile(r"FoilCast \d+\.\d+\.\d+"), "FoilCast <VERSION>"),
           (re.compile(r"\(реліз \d{2}\.\d{2}\.\d{4}\)"), "(реліз <RELDATE>)")]


def _scrub(obj):
    from foilcast.engine import VERSION
    if isinstance(obj, str):
        if obj in BASELINE_VERSIONS or obj == VERSION:
            return "<VERSION>"
        for rx, rep in _VER_RX:
            obj = rx.sub(rep, obj)
        return obj
    if isinstance(obj, dict):
        return {k: _scrub(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_scrub(v) for v in obj]
    return obj


def check(dirpath):
    if not os.path.isfile(os.path.join(dirpath, "INDEX.json")):
        print(f"[ПОМИЛКА] немає еталона: {dirpath}")
        return 2
    allowed = {}
    ap = os.path.join(ROOT, "tests", "golden_allowed.json")
    if os.path.isfile(ap):
        with open(ap, encoding="utf-8") as fh:
            allowed = json.load(fh).get("allowed", {})
    res, _ = scenarios()
    bad = 0
    for name, cur in sorted(res.items()):
        fp = os.path.join(dirpath, name + ".json.gz")
        if not os.path.isfile(fp):
            print(f"FAIL {name}: немає файла еталона")
            bad += 1
            continue
        ref = _load(fp)
        cur = json.loads(json.dumps(cur, ensure_ascii=False, sort_keys=True))
        d = _diff(_scrub(ref), _scrub(cur))
        # дозволені відмінності: ключ — «сценарій:шлях/…» (префікс), значення — пояснення
        d = [x for x in d if not any((name + ":" + x[0]).startswith(k) for k in allowed)]
        if d:
            bad += 1
            print(f"FAIL {name}: {len(d)}+ відмінностей")
            for pth, a, b in d[:12]:
                print(f"     {pth}: еталон={str(a)[:90]!r} зараз={str(b)[:90]!r}")
        else:
            print(f"PASS {name}")
    print(f"РАЗОМ: {len(res) - bad}/{len(res)} сценаріїв збігаються з еталоном (синтетичні дані)")
    return 1 if bad else 0


if __name__ == "__main__":
    a = sys.argv[1:]
    d = next((x for x in a[1:] if not x.startswith("--")), DEFAULT_DIR)
    if a and a[0] == "--write":
        sys.exit(write(d))
    if a and a[0] == "--check":
        sys.exit(check(d))
    res, _ = scenarios()
    for n, v in res.items():
        print(n, _digest(v)[:12])
