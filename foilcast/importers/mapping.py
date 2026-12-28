"""Майстер зіставлення колонок (логіка без Qt): довільний файл -> профіль вхідного формату.

Кроки (їх повторює діалог GUI і CLI `--map`):
  1. `open_table(path, ...)`      — прочитати файл (будь-який формат), аркуші, імовірний заголовок;
  2. `columns_of(table, ...)`     — колонки з однорядковим або БАГАТОРЯДКОВИМ заголовком («Остаток на*|Кол-во»);
  3. `suggest(columns, entity)`   — автопідказка «колонка -> поле» за назвами всіх мов, синонімами й профілями (з оцінкою й
                                     причиною), з урахуванням ТИПУ даних колонки (дата/число/текст);
  4. `check_mapping(...)`         — перевірка ДО збереження: обов'язкові поля, дублікати, повторювані заголовки;
  5. `build_source(...)`/`build_profile(...)` — опис ролі й профіль (успадковує нейтральний: описуємо лише свої файли);
  6. `dry_run(...)`               — пробне читання тим самим кодом, що й engine (рядки, повідомлення), без запису;
  7. `save_profile(...)`          — запис у <папка програми>/profiles/<id>.json (вбудовані профілі не перезаписуються;
                                     стара копія зберігається як .bak_<час>).
Нічого не змінює у вхідних файлах."""
import copy
import datetime as dt
import difflib
import json
import os
import re
import tempfile
from collections import namedtuple

from foilcast.model import fieldlabels as FL, schema, values as V

from . import inspect as I
from foilcast import i18n as _i18n
from foilcast.i18n import _L

Column = namedtuple("Column", "index top sub key display samples fractions")
Suggestion = namedtuple("Suggestion", "field score reason")
Table = namedtuple("Table", "path sheet sheets rows merged meta header_row header_rows_count")

MIN_SCORE = 0.6                  # нижче — поле автоматично не пропонується (лише у списку кандидатів)
_PUNCT = re.compile(r"[\s_\-\.,;:/\\|()\[\]{}«»\"'`*#№?!+=<>~]+")
_UNIT_TAIL = re.compile(r"[,(]\s*(кг|kg|т|t|шт|pcs|\$|€|usd|eur|uah|%|公斤|吨)\s*\)?\s*$", re.IGNORECASE)
_DATE_IN_TEXT = re.compile(r"\d{1,2}[./]\d{1,2}[./]\d{2,4}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{4}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*[日号])?")


class MappingError(ValueError):
    """Помилка майстра зіставлення (зрозуміле повідомлення для користувача)."""


# ------------------------------------------------------------------------------------------------ 1. таблиця
def open_table(path, sheet="", options=None, max_rows=400, header_row=None, header_rows_count=None):
    """Файл -> Table (початок таблиці для перегляду й підказок). header_row — 1-based (None -> імовірний)."""
    from foilcast.engine import readers
    sh = readers.load_sheet(path, sheet, options, max_rows)
    try:
        from foilcast import importers
        sheets = importers.list_sheets(path)
    except (ValueError, OSError):
        sheets = []
    hr, cnt = I.guess_header_row(sh.rows)
    if header_row is not None:
        hr = int(header_row) - 1
        cnt = int(header_rows_count or 1)
    elif hr is None:
        hr, cnt = 0, 1
    return Table(path, sh.title, sheets, sh.rows, sh.merged, sh.meta, hr, cnt)


def sheet_of(table):
    from foilcast.engine import readers
    return readers.SheetData(table.path, table.sheet, table.rows, table.merged, fmt=table.meta.get("format", "xlsx"),
                             meta=table.meta)


# ------------------------------------------------------------------------------------------------ 2. колонки
def columns_of(table, header_row0=None, header_rows_count=None, samples=5):
    """Колонки таблиці з їх заголовками (1–2 рядки), прикладами значень і часткою типів. Порожні колонки пропускаються."""
    from foilcast.engine import readers
    top = table.header_row if header_row0 is None else header_row0
    cnt = table.header_rows_count if header_rows_count is None else header_rows_count
    sh = sheet_of(table)
    cols = readers.build_header_map(sh, top, cnt)
    out = []
    first = top + cnt
    for c in cols:
        vals = []
        counts = {"empty": 0, "num": 0, "date": 0, "text": 0}
        for r in range(first, min(len(table.rows), first + 200)):
            row = table.rows[r]
            v = row[c["col"]] if c["col"] < len(row) else None
            k = I.classify(v)
            counts[k] += 1
            if k != "empty" and len(vals) < samples:
                vals.append(I._display(v) if not isinstance(v, str) else readers.norm_text(v))
        filled = counts["num"] + counts["date"] + counts["text"]
        fr = {k: (counts[k] / filled if filled else 0.0) for k in ("num", "date", "text")}
        disp = c["top"] + (f" | {c['sub']}" if c["sub"] else "")
        out.append(Column(c["col"], c["top"], c["sub"], c["key"], disp, vals, fr))
    return out


def col_letter(i):
    s, i = "", int(i) + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


# ------------------------------------------------------------------------------------------------ 3. підказки
def _norm(s):
    t = V.clean_text(s).casefold()
    t = _UNIT_TAIL.sub("", t)
    return _PUNCT.sub(" ", t).strip()


def _all_aliases(entity, field):
    """-> {нормалізований підпис: (вага, звідки)}: назви всіх мов, синоніми, заголовки ВСІХ доступних профілів для цього поля."""
    out = {}
    for t in FL.all_labels(entity, field):
        out.setdefault(_norm(t), (1.0, _L("назва поля")))
    for t in FL.synonyms(entity, field):
        out.setdefault(_norm(t), (0.92, _L("синонім")))
    role = schema.ENTITIES[entity].role
    eid = next(f.engine_id for f in schema.ENTITIES[entity].fields if f.name == field)
    try:
        from foilcast.engine import profile
        for pid in profile.format_ids():
            try:
                spec = (profile.load(pid)["sources"].get(role, {}).get("fields") or {}).get(eid)
            except profile.ProfileError:
                continue
            for x in ([spec] if isinstance(spec, str) else spec or []):
                out.setdefault(_norm(x.replace("*", "")), (0.97, _L("профіль {pid}", pid=pid)))
    except Exception:       # noqa: BLE001 — підказка не повинна ламати майстер
        pass
    out.pop("", None)
    return out


# Надто загальні слова: збіг лише за повною рівністю назви (інакше «Last issue date» хибно ставало б «датою залишків»)
_GENERIC = frozenset({"дата", "date", "日期", "сума", "amount", "金额", "кількість", "количество", "quantity", "qty", "数量",
                      "назва", "name", "名称", "код", "code", "编码", "ціна", "цена", "price", "单价", "склад", "unit", "单位",
                      "value", "total", "група", "группа", "group"})

_TYPE_FIT = {  # тип поля -> який клас даних очікується (num/date/text)
    "date": "date", "qty": "num", "price": "num", "money": "num", "number": "num", "int": "num", "percent": "num",
    "code": None, "text": None, "currency": "text", "unit": "text", "flag": None,
}


def _type_factor(ftype, fr):
    """Множник 0.3–1.1 за відповідністю даних колонки типу поля."""
    want = _TYPE_FIT.get(ftype)
    if want is None or not fr or not any(fr.values()):
        return 1.0
    share = fr.get(want, 0.0)
    if ftype == "date" and fr.get("num", 0) > 0.8:       # числа в колонці дати: можливо серійні дати Excel — не штрафуємо сильно
        return 0.7
    if share >= 0.8:
        return 1.1
    if share >= 0.5:
        return 0.9
    return 0.4


def score_column(col, entity, field):
    """Оцінка збігу колонки з полем: (score 0..1.1, reason)."""
    f = next(x for x in schema.ENTITIES[entity].fields if x.name == field)
    heads = {_norm(col.display), _norm(col.top), _norm(col.sub), _norm(col.key.replace("|", " "))} - {""}
    # для «верх|низ» шукаємо збіг за нижнім рівнем («Кол-во» під «Остаток на…») і за повним ключем
    al = _all_aliases(entity, field)
    best, why = 0.0, ""
    for h in heads:
        if h in al:
            w, src = al[h]
            if w > best:
                best, why = w, _L("збіг із «{h}» ({src})", h=h, src=src)
    if best < 0.9:
        for h in heads:
            for a, (w, src) in al.items():
                if not a or not h:
                    continue
                if a in _GENERIC and h != a:
                    sc = 0.0
                elif len(a) >= 3 and (a in h.split() or h in a.split()):
                    sc = 0.78 * w
                elif len(a) >= 4 and (a in h or h in a) and min(len(a), len(h)) / max(len(a), len(h)) >= 0.55:
                    sc = 0.72 * w
                else:
                    ratio = difflib.SequenceMatcher(None, a, h).ratio()
                    sc = 0.75 * ratio * w if ratio >= 0.8 else 0.0
                if sc > best:
                    best, why = sc, _L("схоже на «{a}» ({src})", a=a, src=src)
    if best <= 0:
        return 0.0, ""
    return round(best * _type_factor(f.type, col.fractions), 3), why


def suggest(columns, entity, min_score=MIN_SCORE):
    """-> (assignment {поле: Suggestion+індекс колонки}, candidates {індекс колонки: [Suggestion…]}).
    Кожне поле — не більш ніж одній колонці, кожна колонка — не більш ніж одному полю (жадібно за оцінкою)."""
    fields = schema.ENTITIES[entity].fields
    cand = {c.index: [] for c in columns}
    pairs = []
    for c in columns:
        for f in fields:
            sc, why = score_column(c, entity, f.name)
            if sc > 0:
                cand[c.index].append(Suggestion(f.name, sc, why))
                pairs.append((sc, c.index, f.name, why))
        cand[c.index].sort(key=lambda s: -s.score)
    assignment, used_cols = {}, set()
    for sc, ci, fname, why in sorted(pairs, key=lambda x: (-x[0], x[1])):
        if sc < min_score or fname in assignment or ci in used_cols:
            continue
        assignment[fname] = (ci, Suggestion(fname, sc, why))
        used_cols.add(ci)
    return assignment, cand


# ------------------------------------------------------------------------------------------------ 4. перевірка
def check_mapping(columns, entity, assignment, header_rows_count=1):
    """assignment: {поле: індекс колонки}. -> (errors, warnings) — списки текстів. errors блокують збереження."""
    errs, warns = [], []
    by_index = {c.index: c for c in columns}
    ent = schema.ENTITIES[entity]
    for f in ent.fields:
        if f.required and f.name not in assignment:
            errs.append(_L("не зіставлено обов'язкове поле «{p1}» ({f_name})", p1=FL.label(entity, f.name, _i18n.report_lang()), f_name=f.name))
    seen = {}
    for fname, ci in assignment.items():
        if fname not in {f.name for f in ent.fields}:
            errs.append(_L("невідоме поле «{fname}»", fname=fname))
            continue
        if ci not in by_index:
            errs.append(_L("поле «{fname}»: колонки {p1} немає серед колонок із заголовком", fname=fname, p1=col_letter(ci)))
            continue
        if ci in seen:
            errs.append(_L("колонка {p1} («{p2}») призначена двом полям: «{p3}» і «{fname}»", p1=col_letter(ci), p2=by_index[ci].display, p3=seen[ci], fname=fname))
        seen[ci] = fname
    # повторювані заголовки: програма шукає колонку за назвою, тож дві однакові назви не розрізнить
    keys = {}
    for c in columns:
        keys.setdefault(c.key, []).append(c.index)
    for fname, ci in assignment.items():
        c = by_index.get(ci)
        if c is None:
            continue
        dup = keys.get(c.key, [])
        if len(dup) > 1:
            if ci != dup[0]:
                errs.append(_L("заголовок «{c_display}» повторюється в колонках {p1}; програма бере ПЕРШУ з них, а "
            "для поля «{fname}» вибрано {p2} — перейменуйте колонку у файлі", c_display=c.display, p1=', '.join(col_letter(i) for i in dup), fname=fname, p2=col_letter(ci)))
            else:
                warns.append(_L("заголовок «{c_display}» повторюється в колонках {p1}: для «{fname}» буде взято "
            "першу ({p2})", c_display=c.display, p1=', '.join(col_letter(i) for i in dup), fname=fname, p2=col_letter(dup[0])))
    # тип даних
    for fname, ci in assignment.items():
        c = by_index.get(ci)
        f = next((x for x in ent.fields if x.name == fname), None)
        if c is None or f is None:
            continue
        want = _TYPE_FIT.get(f.type)
        if want and c.fractions and any(c.fractions.values()) and c.fractions.get(want, 0) < 0.5 \
                and not (f.type == "date" and c.fractions.get("num", 0) > 0.8):
            warns.append(_L("колонка {p1} («{c_display}») для поля «{fname}»: дані схожі на «{p2}», очікується "
            "«{want}» — перевірте зіставлення", p1=col_letter(ci), c_display=c.display, fname=fname, p2=max(c.fractions, key=c.fractions.get), want=want))
    return errs, warns


# ------------------------------------------------------------------------------------------------ 5. профіль
def header_spec(col):
    """Як записати заголовок колонки в профіль: «верх|низ»; дату в тексті («Остаток на 10.11.2026») замінює `*` — щоб профіль
    працював і з файлами за інші дати."""
    top, sub = col.top, col.sub
    m = _DATE_IN_TEXT.search(top)
    if m:
        top = top[:m.start()].rstrip() + "*"
    return f"{top}|{sub}" if sub else top


def build_source(entity, columns, assignment, header_row0, header_rows_count=1, sheet="", label=None):
    """-> опис ролі для `sources.<роль>` профілю. assignment: {поле: індекс колонки}."""
    ent = schema.ENTITIES[entity]
    by_index = {c.index: c for c in columns}
    fields, optional = {}, []
    for f in ent.fields:                      # порядок полів — як у схемі (відтворюваний файл)
        ci = assignment.get(f.name)
        if ci is None:
            continue
        fields[f.engine_id] = header_spec(by_index[ci])
        if not f.required:
            optional.append(f.engine_id)
    src = {"label": label or ent.label, "sheet": sheet or "", "header_row": int(header_row0) + 1,
           "header_rows_count": int(header_rows_count), "fields": fields, "optional_fields": optional}
    if ent.role == "zayavky":
        src["required"] = False
    return src


def _markers(source, others):
    """Ознаки ролі для detect: заголовки цієї ролі, яких немає в інших ролях профілю (інакше — усі, крім коду)."""
    mine = [x for fid, x in source["fields"].items() if fid != "code"]
    flat = [t.split("|", 1)[0].rstrip("*") for t in mine]
    other = {t.split("|", 1)[0].rstrip("*").casefold() for s in others for fid, t in s["fields"].items() if fid != "code"}
    uniq = [t for t in flat if t.casefold() not in other and t]
    return uniq or [t for t in flat if t]


def build_profile(pid, title, sources, hierarchy=None, formats=None, extends=schema.NATIVE_PROFILE_ID):
    """sources: {роль engine: опис ролі з build_source}. Профіль успадковує `extends` (типово нейтральний): ролі, яких немає в
    `sources`, беруться з нього. hierarchy/formats — лише якщо задані (інакше успадковуються)."""
    if not re.match(r"^[a-z0-9_]{1,40}$", str(pid or "")):
        raise MappingError(_L("ідентифікатор профілю — лише малі латинські літери, цифри й «_» (до 40 символів)"))
    if not sources:
        raise MappingError(_L("жодної ролі не зіставлено"))
    roles = list(sources)
    detect = {}
    for r in roles:
        detect[r] = _markers(sources[r], [sources[x] for x in roles if x != r])
    order = [r for r in ("zayavky", "spysano", "zalyshky", "dovidnyk") if r in roles]
    detect["order"] = order + [r for r in ("zayavky", "spysano", "zalyshky", "dovidnyk") if r not in roles]
    for r in ("zayavky", "spysano", "zalyshky", "dovidnyk"):      # ролі, не описані тут, лишають базові ознаки
        if r not in roles:
            detect.pop(r, None)
    data = {"_comment": _L("Профіль створено майстром імпорту FoilCast. Описує лише ті файли, що вказані в "
            "sources; решту ролей успадковано від профілю «") + extends + _L("». Редагуйте обережно: id має збігатися з ім'ям файла."),
            "id": pid, "title": title or pid, "format_version": 1, "extends": extends, "sources": copy.deepcopy(sources),
            "detect": detect, "aliases": {}}
    if hierarchy:
        data["hierarchy"] = hierarchy
    if formats:
        data["formats"] = formats
    return data


def validate_profile(data):
    """-> список помилок (порожній — придатний). Те саме, що перевіряє завантажувач."""
    from foilcast.engine import profile
    return profile.validate(data, data.get("id"))


def save_profile(data, folder=None, overwrite=False):
    """Зберігає профіль у `folder` (типово <папка програми>/profiles). -> шлях до файла.
    Вбудований профіль перезаписати не можна; наявний користувацький — лише з overwrite=True (стара копія -> .bak_<час>)."""
    from foilcast.engine import profile
    pid = data.get("id")
    errs = validate_profile(data)
    if errs:
        raise MappingError(_L("профіль не збережено: ") + "; ".join(errs[:4]))
    if profile.origin_of(pid) == "builtin":
        raise MappingError(_L("«{pid}» — вбудований профіль: оберіть інший ідентифікатор", pid=pid))
    folder = folder or profile.user_dir()
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"{pid}.json")
    if os.path.exists(path):
        if not overwrite:
            raise MappingError(_L("профіль «{pid}» уже існує ({path}): змініть id або дозвольте перезапис", pid=pid, path=path))
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        os.replace(path, f"{path}.bak_{stamp}")
    fd, tmp = tempfile.mkstemp(prefix=".profile-", suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
            fh.write("\n")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    profile.reset_cache()
    try:                                       # контрольне читання тим самим завантажувачем
        profile.load(pid)
    except profile.ProfileError as exc:
        os.remove(path)
        raise MappingError(_L("профіль не збережено (контрольне читання): {exc}", exc=exc)) from exc
    return path


def list_user_profiles():
    """Користувацькі профілі (<папка програми>/profiles): [{id, title, roles, path}]."""
    from foilcast.engine import profile
    out = []
    d = profile.user_dir()
    if not os.path.isdir(d):
        return out
    for f in sorted(os.listdir(d)):
        if not f.endswith(".json") or not profile.valid_id(f[:-5]):
            continue
        try:
            with open(os.path.join(d, f), encoding="utf-8-sig") as fh:
                raw = json.load(fh)
        except (OSError, ValueError):
            continue
        out.append({"id": f[:-5], "title": raw.get("title", f[:-5]), "roles": sorted((raw.get("sources") or {})),
                    "path": os.path.join(d, f)})
    return out


# ------------------------------------------------------------------------------------------------ 6. пробне читання
_DRY = {"n": 0}


def dry_run(path, entity, source, options=None, settings_overrides=None, sample_rows=5):
    """Пробне читання файла за описом ролі `source` ТИМ САМИМ кодом, що й engine (нічого не пишеться на диск).
    -> dict: ok, error, rows, header_row, samples [{поле: значення}], problems [(kind, text)], counts {kind: n}."""
    from foilcast.engine import processor, profile
    from foilcast.engine.settings import load_effective
    role = schema.ENTITIES[entity].role
    _DRY["n"] += 1
    pid = f"_wiz_{os.getpid() % 100000}_{_DRY['n']}"
    prof = build_profile(pid, "preview", {role: source})
    out = {"ok": False, "error": "", "rows": 0, "header_row": None, "samples": [], "problems": [], "counts": {}}
    try:
        profile.register_memory(prof)
        ov = {"input_profile": pid, **(settings_overrides or {})}
        if options:
            ov["import"] = {**options, **(ov.get("import") or {})}
        settings = load_effective(None, ov)[0]
        probs = []
        src = processor._read_source(role, path, settings["sources"][role], settings, probs, processor._Ctx(None, None))
        out["ok"] = True
        out["rows"] = len(src["records"])
        out["header_row"] = src.get("header_row")
        e2c = schema.engine_to_canonical(role)
        for rec in src["records"][:sample_rows]:
            row = {"code": rec["code"]}
            row.update({e2c.get(k, k): v for k, v in rec["v"].items() if k not in ("code", "code_raw") and v is not None})
            out["samples"].append({("item_code" if k == "code" else k): v for k, v in row.items()})
        for p in probs:
            out["problems"].append((p.kind, p.text))
            out["counts"][p.kind] = out["counts"].get(p.kind, 0) + 1
    except processor.ProcessingError as exc:
        out["error"] = str(exc)
    except Exception as exc:        # noqa: BLE001 — майстер не повинен падати на дивному файлі
        out["error"] = f"{type(exc).__name__}: {exc}"
    finally:
        profile.forget_memory(pid)
    return out


# ------------------------------------------------------------------------------------------------ 7. підбір готового профілю
def find_profiles_for(path, sheet="", options=None):
    """Які ДОСТУПНІ профілі вже читають цей файл (збіг заголовків) — щоб не створювати зайвий. -> [(id, роль, покриття)]."""
    from foilcast.engine import detect, readers
    try:
        sh = readers.load_sheet(path, sheet, options, 60)
    except ValueError:
        return []
    cells = set()
    for row in sh.rows[:40]:
        for v in row:
            t = readers.norm_header(v)
            if t:
                cells.add(t)
    return detect.rank_profiles(cells, active=None)


# ------------------------------------------------------------------------------------------------ зручна обгортка
def auto_map(path, entity, sheet="", options=None, header_row=None, header_rows_count=None):
    """Усе одним викликом: Table + колонки + автопідказка + перевірка. -> dict для GUI/CLI/тестів."""
    table = open_table(path, sheet, options, header_row=header_row, header_rows_count=header_rows_count)
    cols = columns_of(table)
    assignment, cand = suggest(cols, entity)
    flat = {f: ci for f, (ci, _s) in assignment.items()}
    errs, warns = check_mapping(cols, entity, flat, table.header_rows_count)
    return {"table": table, "columns": cols, "assignment": flat, "suggestions": {f: s for f, (_ci, s) in assignment.items()},
            "candidates": cand, "errors": errs, "warnings": warns}
