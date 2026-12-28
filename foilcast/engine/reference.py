"""D3: еталон на знеособленій копії реальних файлів — щоб регресії було видно одразу.

create(paths, ref_dir) — знеособлює 4 вхідні файли (коди → 9xxxxx, назви → «Матеріал N» зі збереженням товщини/ширини,
суми × money_factor, постачальники → «Постачальник N»), запускає обробку з фіксованою датою звіту й записує
digest.json (ключові результати). Ключ відповідності (справжній код ↔ анонімний) пишеться ОКРЕМО (key_path) і в
еталон / архів не потрапляє.

compare(ref_dir) — повторна обробка тих самих знеособлених файлів тими самими налаштуваннями; різниця з digest.json.
"""
import csv
import datetime as dt
import json
import os
import re
import shutil
import tempfile

import warnings

import openpyxl

from . import readers, terms

warnings.filterwarnings("ignore", message="Print area cannot be set")
from .settings import load_effective, app_root

REF_DIR = os.path.join("tests", "reference")
FILES = {"zalyshky": "zalyshky.xlsx", "spysano": "spysano.xlsx", "dovidnyk": "dovidnyk.xlsx",
         "zayavky": "zayavky.xlsx"}
MONEY = {"zalyshky": ("ost_price", "ost_sum", "res_sum", "free_sum"), "dovidnyk": ("price",), "zayavky": ("total",)}
NAME_FIELDS = ("name",)
# Типи проблем, що залежать від системної дати / дати файла — не порівнюються
VOLATILE = {"StaleFiles", "DaysMismatch"}
_T = re.compile(r"(\d+(?:[.,]\d+)?)\s*(?:мкм|mkm|мк)?\s*[AАaа][LlЛл]")
_W = re.compile(r"(\d{2,4}(?:[.,]\d+)?)\s*мм")


def _anon_name(name, idx):
    """«Фольга 20 АL 650 мм CN, ГУ» -> «Матеріал 17 20 AL 650 мм» (товщина й ширина потрібні для прогнозу C5)."""
    txt = readers.norm_text(name)
    t, w = _T.search(txt), _W.search(txt)
    tail = (f" {t.group(1)} AL" if t else "") + (f" {w.group(1)} мм" if w else "")
    return f"Матеріал {idx}{tail}"


class _Maps:
    def __init__(self):
        self.code, self.name, self.sup = {}, {}, {}

    def c(self, raw):
        k = readers.norm_code(raw)
        if not k:
            return raw
        if k not in self.code:
            self.code[k] = 900001 + len(self.code)
        return self.code[k]

    def n(self, code_raw, name):
        k = readers.norm_code(code_raw)
        if k not in self.name:
            self.name[k] = _anon_name(name, self.c(code_raw) - 900000)
        return self.name[k]

    def s(self, name):
        k = readers.norm_text(name).casefold()
        if not k:
            return name
        if k not in self.sup:
            self.sup[k] = f"Постачальник {len(self.sup) + 1}"
        return self.sup[k]


def _anon_table(path, sid, dst, maps, factor, settings):
    """Залишки / Списано / Довідник: значення (без формул) у новий xlsx; заголовок і об'єднання — як є."""
    from .processor import _read_source, _Ctx
    src = _read_source(sid, path, settings["sources"][sid], settings, [], _Ctx(None, None))
    sheet = readers.load_sheet(path, src["sheet"] if path.lower().endswith((".xlsx", ".xlsm")) else "")
    first = src["header_row"] - 1 + src["header_rows_count"]
    cm = src["colmap"]
    money = [cm[f] for f in MONEY.get(sid, ()) if f in cm]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet.title[:31]
    for r, row in enumerate(sheet.rows):
        row = list(row)
        if r >= first and cm["code"] < len(row) and readers.norm_code(row[cm["code"]]):
            code_raw = row[cm["code"]]
            for f in NAME_FIELDS:
                if f in cm and cm[f] < len(row):
                    row[cm[f]] = maps.n(code_raw, row[cm[f]])
            row[cm["code"]] = maps.c(code_raw)
            for c in money:
                if c < len(row) and isinstance(row[c], (int, float)) and not isinstance(row[c], bool):
                    row[c] = round(row[c] * factor, 4)
        ws.append([v if not isinstance(v, str) or not v.startswith("=") else None for v in row])
    for (r1, c1, r2, c2) in sheet.merged:
        if r2 > r1 or c2 > c1:
            ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1, end_row=r2 + 1, end_column=c2 + 1)
    wb.save(dst)


def _anon_zayavky(path, dst, maps, factor, settings):
    """Заявки: значення введених колонок знеособлюються, файл перебудовується (формули + кеш) zayavky_file.build."""
    from . import zayavky_file as zf
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[zf.SHEET] if zf.SHEET in wb.sheetnames else wb.worksheets[0]
    head = {re.sub(r"\s+", " ", str(ws.cell(2, c).value or "")).strip().casefold(): c
            for c in range(1, ws.max_column + 1)}
    titles = {x[0]: x[1] for x in zf.COLS}

    def col(letter):
        for n in zf.ALIASES.get(letter, [titles[letter]]):
            if n.casefold() in head:
                return head[n.casefold()]
        return None
    cb, cc, cf, cu = col("B"), col("C"), col("F"), col("V")
    for r in range(3, ws.max_row + 1):
        code = ws.cell(r, cb).value if cb else None
        if not readers.norm_code(code):
            continue
        if cc:
            ws.cell(r, cc).value = maps.n(code, ws.cell(r, cc).value)
        ws.cell(r, cb).value = maps.c(code)
        if cf and isinstance(ws.cell(r, cf).value, (int, float)):
            ws.cell(r, cf).value = round(ws.cell(r, cf).value * factor, 2)
        if cu and ws.cell(r, cu).value not in (None, ""):
            ws.cell(r, cu).value = maps.s(ws.cell(r, cu).value)
    if zf.SUPPLIERS in wb.sheetnames:
        for r in range(2, wb[zf.SUPPLIERS].max_row + 1):
            c = wb[zf.SUPPLIERS].cell(r, 1)
            if c.value not in (None, ""):
                c.value = maps.s(c.value)
    for name in list(wb.sheetnames):
        if name not in (ws.title, zf.SUPPLIERS, zf.PARAMS):
            del wb[name]
    tmp = dst + ".src.xlsx"
    wb.save(tmp)
    try:
        zf.build(tmp, dst, rows_total=max(50, ws.max_row + 10),
                 lead={k: settings["lead_times"][k] for k in ("production_days", "transit_days", "rest_days",
                                                               "rest_after_port_days")},
                 default_shares=settings["purchase_forecast"]["shares"], clear_default_shares=False)
    finally:
        os.remove(tmp)


# ---------------------------------------------------------------- digest
def _norm(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time() else v.isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        return round(v, 2)
    return v


def digest(result_path, res):
    """Ключові результати звіту (для порівняння версій): стан позицій і партій, відкриті платежі, прогноз,
    цифри «Огляду», кількість проблем (крім VOLATILE)."""
    wb = openpyxl.load_workbook(result_path, read_only=True, data_only=True)
    try:
        def rows(sid, min_row=2, cols=None):
            """Аркуш за ідентифікатором (назва в будь-якій мові каталогів)."""
            sheet = terms.get_sheet(wb, sid)
            if sheet is None:
                return []
            out = []
            for r in sheet.iter_rows(min_row=min_row, values_only=True):
                if r and any(x not in (None, "") for x in r):
                    out.append([_norm(x) for x in (r if cols is None else r[:cols])])
            return out
        snap = [r for r in rows("snapshot") if r and r[0] != "meta"]
        pays = [r[:8] + r[11:14] for r in rows("payments_list", cols=14) if r and r[0]]
        fc = []
        fws = terms.get_sheet(wb, "purchase_forecast", extra=(load_effective()[0].get("purchase_forecast", {}).get("sheet"),))
        if fws is not None:
            fs = list(fws.iter_rows(values_only=True))
            code_hdr = {terms.norm(x) for x in terms.labels("paycol.code")}
            hdr = next((i for i, r in enumerate(fs) if r and terms.norm(r[0]) in code_hdr), None)
            if hdr is not None:
                fc = [[_norm(x) for x in r[:24]] for r in fs[hdr + 1:] if r and r[0] not in (None, "")]
    finally:
        wb.close()
    probs = {k: v for k, v in sorted(res["problems"].items()) if k not in VOLATILE}
    return {"items": res["items"], "months": res["months"], "kpi": {k: _norm(v) for k, v in res["kpi"].items()},
            "problems": probs, "snapshot": snap, "payments": pays, "forecast": fc}


def _diff(a, b, path="", out=None, limit=60):
    out = [] if out is None else out
    if len(out) >= limit:
        return out
    if isinstance(a, dict) and isinstance(b, dict):
        for k in sorted(set(a) | set(b), key=str):
            if k not in a:
                out.append(f"{path}/{k}: нове значення {b[k]!r}")
            elif k not in b:
                out.append(f"{path}/{k}: зникло (було {a[k]!r})")
            else:
                _diff(a[k], b[k], f"{path}/{k}", out, limit)
    elif isinstance(a, list) and isinstance(b, list):
        if len(a) != len(b):
            out.append(f"{path}: рядків було {len(a)}, стало {len(b)}")
        sa, sb = {json.dumps(x, ensure_ascii=False) for x in a}, {json.dumps(x, ensure_ascii=False) for x in b}
        for x in sorted(sa - sb)[:10]:
            out.append(f"{path}: зник рядок {x}")
        for x in sorted(sb - sa)[:10]:
            out.append(f"{path}: новий рядок {x}")
    elif a != b:
        out.append(f"{path}: було {a!r}, стало {b!r}")
    return out


# ---------------------------------------------------------------- create / compare
def create(paths, ref_dir=None, key_path=None, money_factor=1.37, settings_path=None, progress=None):
    """Створює еталон. paths: {role: path} (реальні файли; лише читаються). Повертає dict зі статистикою."""
    from . import run_processing, VERSION
    from .freshness import stock_date
    from .processor import _read_source, _Ctx
    ref_dir = ref_dir or os.path.join(app_root(), REF_DIR)
    settings, _w, s_path = load_effective(settings_path)
    for sid in ("zalyshky", "spysano", "dovidnyk"):
        if not paths.get(sid):
            raise ValueError(f"для еталона потрібен файл «{settings['sources'][sid]['label']}»")
    tmp_dir = tempfile.mkdtemp(prefix="foilcast_ref_")
    try:
        maps = _Maps()
        anon = {}
        for sid in ("dovidnyk", "zalyshky", "spysano"):
            anon[sid] = os.path.join(tmp_dir, FILES[sid])
            _anon_table(paths[sid], sid, anon[sid], maps, money_factor, settings)
        if paths.get("zayavky"):
            anon["zayavky"] = os.path.join(tmp_dir, FILES["zayavky"])
            _anon_zayavky(paths["zayavky"], anon["zayavky"], maps, money_factor, settings)
        zal = _read_source("zalyshky", anon["zalyshky"], settings["sources"]["zalyshky"], settings, [],
                           _Ctx(None, None))
        today = stock_date(zal) or dt.date.today()
        # налаштування еталона: поточні + фіксована дата + шаблон виключень із теки еталона
        ex_src = settings.get("exceptions_file") or ""
        if ex_src and not os.path.isabs(ex_src):
            ex_src = os.path.join(app_root(), ex_src)
        if os.path.exists(ref_dir):
            shutil.rmtree(ref_dir)
        os.makedirs(ref_dir)
        for sid, p in anon.items():
            shutil.copy(p, os.path.join(ref_dir, FILES[sid]))
        if ex_src and os.path.isfile(ex_src):
            shutil.copy(ex_src, os.path.join(ref_dir, "exceptions.xlsx"))
        user = {}
        if s_path and os.path.isfile(s_path):
            with open(s_path, encoding="utf-8-sig") as fh:
                user = json.load(fh)
        user.setdefault("zayavky", {})["today"] = today.isoformat()
        user["exceptions_file"] = "exceptions.xlsx" if os.path.isfile(os.path.join(ref_dir, "exceptions.xlsx")) \
            else ""
        user["compare_previous"] = {"enabled": False}
        with open(os.path.join(ref_dir, "settings.json"), "w", encoding="utf-8") as fh:
            json.dump(user, fh, ensure_ascii=False, indent=2)
        res, dg = _run(ref_dir, anon_present=set(anon))
        meta = {"version": VERSION, "created": dt.datetime.now().isoformat(timespec="seconds"),
                "today": today.isoformat(), "money_factor": money_factor, "codes": len(maps.code),
                "suppliers": len(maps.sup), "files": {k: FILES[k] for k in anon}}
        with open(os.path.join(ref_dir, "digest.json"), "w", encoding="utf-8") as fh:
            json.dump({"meta": meta, "digest": dg}, fh, ensure_ascii=False, indent=1, default=str)
        with open(os.path.join(ref_dir, "README.txt"), "w", encoding="utf-8") as fh:
            fh.write(f"Еталон FoilCast {VERSION} від {meta['created']}: знеособлена копія вхідних файлів "
                     f"(кодів {meta['codes']}, суми × {money_factor}), налаштування на момент створення, digest.json — "
                     f"ключові результати. Перевірка: 04_selftest.bat або python tests/reference_test.py.\n"
                     f"Якщо зміну результату задумано (нова логіка) — створіть еталон заново "
                     f"(05_create_reference.bat).\n")
        if key_path:
            os.makedirs(os.path.dirname(key_path) or ".", exist_ok=True)
            with open(key_path, "w", encoding="utf-8-sig", newline="") as fh:
                w = csv.writer(fh, delimiter=";")
                w.writerow(["Справжній код", "Анонімний код", "Анонімна назва"])
                for k, v in maps.code.items():
                    w.writerow([k, v, maps.name.get(k, "")])
                w.writerow([])
                w.writerow(["Справжній постачальник", "Анонімний"])
                for k, v in maps.sup.items():
                    w.writerow([k, v])
        return {"ref_dir": ref_dir, "today": today, "codes": len(maps.code), "items": res["items"],
                "payments": len(dg["payments"]), "forecast": len(dg["forecast"]), "key_path": key_path}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _run(ref_dir, anon_present=None):
    from . import run_processing
    paths = {sid: os.path.join(ref_dir, fn) for sid, fn in FILES.items()
             if os.path.isfile(os.path.join(ref_dir, fn)) and (anon_present is None or sid in anon_present)}
    s_path = os.path.join(ref_dir, "settings.json")
    with open(s_path, encoding="utf-8") as fh:
        ex = json.load(fh).get("exceptions_file") or ""
    ov = {"exceptions_file": os.path.join(ref_dir, ex) if ex else ""}
    out = tempfile.mkdtemp(prefix="foilcast_ref_out_")
    try:
        res = run_processing(paths, out, overrides=ov, settings_path=s_path)
        return res, json.loads(json.dumps(digest(res["output_path"], res), ensure_ascii=False, default=str))
    finally:
        shutil.rmtree(out, ignore_errors=True)


def exists(ref_dir=None):
    return os.path.isfile(os.path.join(ref_dir or os.path.join(app_root(), REF_DIR), "digest.json"))


def compare(ref_dir=None):
    """-> {"status": "PASS"|"FAIL"|"NOT RUN", "diffs": [...], "meta": {...}}"""
    ref_dir = ref_dir or os.path.join(app_root(), REF_DIR)
    if not exists(ref_dir):
        return {"status": "NOT RUN", "diffs": [], "meta": {}, "why": "еталон не створено (05_create_reference.bat)"}
    with open(os.path.join(ref_dir, "digest.json"), encoding="utf-8") as fh:
        ref = json.load(fh)
    _res, dg = _run(ref_dir)
    diffs = _diff(ref["digest"], dg)
    return {"status": "PASS" if not diffs else "FAIL", "diffs": diffs, "meta": ref["meta"]}
