"""Редаговані таблиці для ручного вводу даних (логіка без Qt): `EditableTable` (одна сутність) і `Workspace` (усі чотири + папка
`data/`). На цьому будується діалог «Ввести дані» (QTableView) і тести; жодних залежностей від GUI.

Принципи:
  * кожна клітинка має СТАН (ok / empty / warn / error) і пояснення — для підсвітки «на льоту»;
  * ті самі правила розбору, що й при імпорті (`foilcast.model.values`): числа з комою й крапкою, дати ISO / ДД.ММ.РРРР / 年月日, коди як
    текст із нулями, одиниці й валюти за довідником профілю;
  * двозначне значення (1,234; 05/06/2026) приймається за типовим правилом І позначається попередженням — як в імпорті;
  * вставка з буфера (TSV з Excel / Google Sheets / браузера), у т.ч. з рядком заголовків будь-якою з трьох мов;
  * скасування/повторення, збереження атомарно (тимчасовий файл + заміна) із копією попереднього файла (.bak);
  * рядки-приклади шаблону (коди EX-…) позначаються попередженням, щоб не потрапили у звіт.
"""
import copy
import csv
import datetime as dt
import io
import os
import tempfile
from collections import namedtuple

from . import build, export, fieldlabels as FL, records as R, schema, values as V
from . import validate as mvalidate
from foilcast.i18n import _L

OK, EMPTY, WARN, ERROR = "ok", "empty", "warn", "error"
CellState = namedtuple("CellState", "state message")
Issue = namedtuple("Issue", "level entity row field text")        # level: error | warn | info; row — 0-based (None — таблиця)
ENTITY_ORDER = ("orders", "stock", "consumption", "items")
UNDO_LIMIT = 100
SUPPORTED_CURRENCIES = ("USD", "EUR", "UAH")
EX_PREFIX = "EX-"


class _Cell:
    __slots__ = ("raw", "value", "state", "msg")

    def __init__(self, raw=None, value=None, state=EMPTY, msg=""):
        self.raw, self.value, self.state, self.msg = raw, value, state, msg

    def copy(self):
        return _Cell(self.raw, self.value, self.state, self.msg)


def display(value):
    """Текст клітинки для показу/збереження: дата -> РРРР-ММ-ДД, ціле без «.0», число — найкоротший запис."""
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d") if (value.hour, value.minute, value.second) == (0, 0, 0) \
            else value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, bool):
        return "✔" if value else ""
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() and abs(value) < 1e15 else repr(round(value, 10))
    return str(value)


class Settings:
    """Параметри розбору введеного тексту (як `import.*` в налаштуваннях)."""

    def __init__(self, decimal="auto", default_decimal=",", date_order="auto", default_date_order="DMY"):
        self.decimal, self.default_decimal = decimal, default_decimal
        self.date_order, self.default_date_order = date_order, default_date_order


def parse_cell(ftype, text, settings=None, unit_table=None):
    """Текст -> (значення, CellState). Порожнє -> (None, EMPTY). Нерозпізнане -> (None, ERROR)."""
    st = settings or Settings()
    if text is None:
        return None, CellState(EMPTY, "")
    if isinstance(text, (int, float)) and not isinstance(text, bool) and ftype in schema.NUMERIC_TYPES:
        text = repr(text) if isinstance(text, float) else str(text)
    if isinstance(text, dt.datetime):
        return (text, CellState(OK, "")) if ftype == "date" else (None, CellState(ERROR, _L("очікується не дата")))
    s = text if isinstance(text, str) else str(text)
    if not V.clean_text(s):
        return None, CellState(EMPTY, "")
    if ftype == "code":
        r = V.parse_code(s)
        if r.scientific:
            return r.value, CellState(ERROR, _L("код у науковому записі (цифри втрачено) — введіть код як текст"))
        return r.value, CellState(WARN if r.float_artifact else OK, _L("«12345.0» приведено до «12345»") if r.float_artifact else "")
    if ftype in schema.NUMERIC_TYPES:
        allow = schema.TEXT_NUMBER_ALLOW.get(ftype, ())
        order_dec = st.decimal if st.decimal in (",", ".") else "auto"
        r = V.parse_number(s, order_dec, st.default_decimal, allow)
        if not r.ok:
            return None, CellState(ERROR, _L("не число"))
        v = r.value
        if ftype == "int" and not float(v).is_integer():
            return None, CellState(ERROR, _L("очікується ціле число"))
        if ftype == "int":
            v = int(v)
        if ftype == "percent" and not (0 <= v <= 100):
            return v, CellState(WARN, _L("відсоток поза межами 0–100"))
        if r.ambiguous:
            return v, CellState(WARN, _L("двозначне число: прочитано як {p1} (десятковий «{st_default_decimal}»)", p1=display(v), st_default_decimal=st.default_decimal))
        if r.conflict:
            return v, CellState(WARN, _L("роздільник суперечить заданому формату"))
        return v, CellState(OK, "")
    if ftype == "date":
        order = st.date_order if st.date_order in ("DMY", "MDY") else st.default_date_order
        r = V.parse_date(s, order, allow_serial=False)
        if not r.ok or r.value is None:
            return None, CellState(ERROR, _L("не дата (приклад: 2026-11-30)"))
        if r.ambiguous and st.date_order == "auto":
            return r.value, CellState(WARN, _L("двозначна дата: прочитано як {r_value:%Y-%m-%d}", r_value=r.value))
        if not (1990 <= r.value.year <= 2100):
            return r.value, CellState(WARN, _L("рік поза очікуваним діапазоном"))
        return r.value, CellState(OK, "")
    t = V.clean_text(s)
    if ftype == "currency":
        from foilcast.engine import terms
        cur = terms.parse_currency(t) or t
        cur = str(cur).upper()
        if cur not in SUPPORTED_CURRENCIES:
            return cur, CellState(WARN, _L("валюта «{cur}» поки не підтримується (USD, EUR, UAH)", cur=cur))
        return cur, CellState(OK, "")
    if ftype == "unit":
        ut = unit_table
        if ut is None:
            from foilcast.engine import terms
            ut = terms.unit_table()
        uid, _f = ut.lookup(t)
        if uid is None:
            return t, CellState(WARN, _L("одиниця «{t}» невідома: кількість не буде перераховано в кг", t=t))
        return t, CellState(OK, "")
    return t, CellState(OK, "")


class EditableTable:
    """Таблиця однієї сутності з клітинками зі станами, скасуванням і вставкою з буфера."""

    def __init__(self, entity, settings=None, lang="uk"):
        if entity not in schema.ENTITIES:
            raise ValueError(_L("невідома сутність «{entity}»", entity=entity))
        self.entity = entity
        self.ent = schema.ENTITIES[entity]
        self.fields = list(self.ent.fields)
        self.names = [f.name for f in self.fields]
        self.settings = settings or Settings()
        self.lang = FL.normalize_lang(lang)
        self.rows = []
        self.dirty = False
        self.defaults = {}                      # {поле: значення} для порожніх клітинок при збереженні (напр. as_of)
        self._undo, self._redo = [], []
        self._ut = None

    # ---------- доступ
    def __len__(self):
        return len(self.rows)

    def field(self, name):
        return self.fields[self.names.index(name)]

    def col(self, name):
        return self.names.index(name)

    def label(self, name):
        return FL.label(self.entity, name, self.lang)

    def labels(self):
        return [self.label(n) for n in self.names]

    def _unit_table(self):
        if self._ut is None:
            from foilcast.engine import terms
            self._ut = terms.unit_table()
        return self._ut

    def value(self, r, name):
        return self.rows[r][name].value

    def text(self, r, name):
        c = self.rows[r][name]
        return c.raw if c.state == ERROR else display(c.value)

    def state(self, r, name):
        c = self.rows[r][name]
        return CellState(c.state, c.msg)

    def row_is_blank(self, r):
        return all(c.state == EMPTY for c in self.rows[r].values())

    def _new_row(self):
        return {n: _Cell() for n in self.names}

    # ---------- скасування
    def _snapshot(self):
        return [{n: c.copy() for n, c in row.items()} for row in self.rows]

    def _push_undo(self):
        self._undo.append(self._snapshot())
        if len(self._undo) > UNDO_LIMIT:
            self._undo.pop(0)
        self._redo.clear()
        self.dirty = True

    def can_undo(self):
        return bool(self._undo)

    def can_redo(self):
        return bool(self._redo)

    def undo(self):
        if not self._undo:
            return False
        self._redo.append(self._snapshot())
        self.rows = self._undo.pop()
        self.dirty = True
        return True

    def redo(self):
        if not self._redo:
            return False
        self._undo.append(self._snapshot())
        self.rows = self._redo.pop()
        self.dirty = True
        return True

    # ---------- редагування
    def _apply(self, r, name, text):
        f = self.field(name)
        val, st = parse_cell(f.type, text, self.settings, self._unit_table())
        c = self.rows[r][name]
        c.value = val
        c.state, c.msg = st.state, st.message
        c.raw = (text if isinstance(text, str) else display(text)) if st.state == ERROR else None
        return st

    def set_text(self, r, name, text):
        """Змінює клітинку; рядки додаються автоматично, якщо r == len(rows). -> CellState."""
        if r < 0 or r > len(self.rows):
            raise IndexError(r)
        self._push_undo()
        if r == len(self.rows):
            self.rows.append(self._new_row())
        return self._apply(r, name, text)

    def set_many(self, changes):
        """Кілька змін як одна дія скасування: [(r, name, text)]."""
        self._push_undo()
        out = []
        for r, name, text in changes:
            while r >= len(self.rows):
                self.rows.append(self._new_row())
            out.append(self._apply(r, name, text))
        return out

    def add_row(self, index=None, values=None):
        self._push_undo()
        row = self._new_row()
        i = len(self.rows) if index is None else max(0, min(index, len(self.rows)))
        self.rows.insert(i, row)
        for k, v in (values or {}).items():
            self._apply(i, k, v)
        return i

    def delete_rows(self, indices):
        idx = sorted({i for i in indices if 0 <= i < len(self.rows)}, reverse=True)
        if not idx:
            return 0
        self._push_undo()
        for i in idx:
            del self.rows[i]
        return len(idx)

    def clear(self):
        self._push_undo()
        self.rows = []

    def clear_cells(self, cells):
        self._push_undo()
        for r, name in cells:
            if 0 <= r < len(self.rows):
                self._apply(r, name, "")

    def remove_blank_rows(self):
        keep = [row for i, row in enumerate(self.rows) if not self.row_is_blank(i)]
        if len(keep) != len(self.rows):
            self._push_undo()
            self.rows = keep

    # ---------- вставка з буфера
    def parse_clipboard(self, text):
        """Текст із буфера -> рядки клітинок (список списків текстів). Excel/Sheets дають TSV; CSV із «;» чи «,» теж розпізнається."""
        from foilcast.importers import textfile
        t = str(text).replace("\r\n", "\n").replace("\r", "\n")
        t = t.rstrip("\n")
        if not t.strip():
            return []
        first = t.split("\n", 1)[0]
        delim = "\t" if "\t" in first else "auto"
        rows, _info = textfile.parse_text(t, delim)
        return [[(c if c is not None else "") for c in r] for r in rows]

    def header_mapping(self, row):
        """Якщо рядок виглядає як заголовок (більшість клітинок — назви полів будь-якою мовою) -> [ім'я поля | None] по колонках."""
        names = []
        hits = 0
        for cell in row:
            n = FL.label_to_field(self.entity, cell) if cell else None
            names.append(n)
            hits += 1 if n else 0
        nonempty = sum(1 for c in row if c)
        return names if nonempty and hits >= max(2, int(0.6 * nonempty)) else None

    def paste(self, text, start_row=0, start_field=None):
        """Вставляє блок. Якщо перший рядок — заголовки (назви полів), колонки зіставляються за назвами, інакше — за позицією від
        `start_field`. -> dict: rows, cells, errors, warnings, header (bool), mapped [поля], skipped_columns."""
        grid = self.parse_clipboard(text)
        res = {"rows": 0, "cells": 0, "errors": 0, "warnings": 0, "header": False, "mapped": [], "skipped_columns": 0}
        if not grid:
            return res
        hm = self.header_mapping(grid[0])
        changes = []
        if hm:
            res["header"], res["mapped"] = True, [n for n in hm if n]
            res["skipped_columns"] = sum(1 for n in hm if n is None)
            body = grid[1:]
            for i, row in enumerate(body):
                for ci, n in enumerate(hm):
                    if n and ci < len(row):
                        changes.append((start_row + i, n, row[ci]))
        else:
            c0 = self.col(start_field) if start_field else 0
            body = grid
            for i, row in enumerate(body):
                for ci, cell in enumerate(row):
                    if c0 + ci < len(self.names):
                        changes.append((start_row + i, self.names[c0 + ci], cell))
                    else:
                        res["skipped_columns"] = max(res["skipped_columns"], ci - (len(self.names) - c0) + 1)
        if not changes:
            return res
        out = self.set_many(changes)
        res["rows"] = len(body)
        res["cells"] = len(changes)
        res["errors"] = sum(1 for s in out if s.state == ERROR)
        res["warnings"] = sum(1 for s in out if s.state == WARN)
        return res

    # ---------- перевірка
    def issues(self):
        """Знахідки рівня рядка (обов'язкові поля, помилки клітинок, приклади шаблону)."""
        out = []
        req = [f.name for f in self.fields if f.required]
        for r, row in enumerate(self.rows):
            if self.row_is_blank(r):
                continue
            for n, c in row.items():
                if c.state == ERROR:
                    out.append(Issue("error", self.entity, r, n, f"{self.label(n)}: {c.msg}"))
                elif c.state == WARN:
                    out.append(Issue("warn", self.entity, r, n, f"{self.label(n)}: {c.msg}"))
            for n in req:
                c = row[n]
                if c.state == EMPTY and n not in self.defaults:
                    out.append(Issue("error", self.entity, r, n, _L("{p1}: обов'язкове поле порожнє", p1=self.label(n))))
            code = row["item_code"].value
            if isinstance(code, str) and code.startswith(EX_PREFIX):
                out.append(Issue("warn", self.entity, r, "item_code",
                                 _L("«{code}» — код-приклад із шаблону: видаліть приклади перед формуванням звіту", code=code)))
        return out

    def error_count(self):
        return sum(1 for i in self.issues() if i.level == "error")

    # ---------- у модель
    def to_records(self, with_defaults=True):
        """Нерожні рядки -> список записів схеми (`foilcast.model.records`). Клітинки з помилкою вважаються порожніми."""
        out = []
        cls = R.RECORD_CLASSES[self.entity]
        for r, row in enumerate(self.rows):
            if self.row_is_blank(r):
                continue
            d = {n: (c.value if c.state != ERROR else None) for n, c in row.items()}
            if with_defaults:
                for k, v in self.defaults.items():
                    if d.get(k) is None:
                        d[k] = v
            rec, _ = R.record_from_dict(self.entity, d, row=r + 1)
            out.append(rec)
        return out

    def load_records(self, recs):
        """Заповнює таблицю записами схеми (без скасування — початкове завантаження)."""
        self.rows = []
        for rec in recs:
            row = self._new_row()
            for n in self.names:
                v = getattr(rec, n, None)
                if v is None:
                    continue
                val, st = parse_cell(self.field(n).type, v, self.settings, self._unit_table())
                c = row[n]
                c.value, c.state, c.msg = val, st.state, st.message
            self.rows.append(row)
        self._undo.clear()
        self._redo.clear()
        self.dirty = False

    def load_grid(self, grid, header=True):
        """Завантажує таблицю з файла (рядки текстів/значень; перший рядок — заголовки будь-якою мовою). -> (кількість, пропущені
        колонки). Без заголовків — за позицією полів."""
        names, skipped = None, 0
        start = 0
        if grid and header:
            names = [FL.label_to_field(self.entity, c) if c else None for c in grid[0]]
            skipped = sum(1 for n, c in zip(names, grid[0]) if n is None and c)
            start = 1
            if not any(names):                       # жодного заголовка не впізнано: таблицю НЕ чіпаємо
                return 0, skipped
        self.rows = []
        for r in grid[start:]:
            if not any(c not in (None, "") for c in r):
                continue
            row = self._new_row()
            cols = names if names else self.names
            for ci, n in enumerate(cols):
                if n and ci < len(r) and r[ci] not in (None, ""):
                    val, st = parse_cell(self.field(n).type, r[ci], self.settings, self._unit_table())
                    c = row[n]
                    c.value, c.state, c.msg = val, st.state, st.message
                    c.raw = (r[ci] if isinstance(r[ci], str) else display(r[ci])) if st.state == ERROR else None
            self.rows.append(row)
        self._undo.clear()
        self._redo.clear()
        self.dirty = False
        return len(self.rows), skipped

    # ---------- CSV
    def to_csv_text(self, delimiter=",", decimal=".", headers="canonical"):
        """Нейтральний CSV: заголовок — канонічні імена полів (headers='canonical') або підписи мови таблиці ('labels')."""
        used = [n for n in self.names if any(self.rows[i][n].state != EMPTY for i in range(len(self.rows)))
                or self.field(n).required or n in self.defaults]
        buf = io.StringIO(newline="")
        w = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n")
        w.writerow(used if headers == "canonical" else [self.label(n) for n in used])
        for i, row in enumerate(self.rows):
            if self.row_is_blank(i):
                continue
            vals = []
            for n in used:
                c = row[n]
                if c.state == ERROR:
                    v = c.raw                        # текст користувача лишається як є: імпорт його позначить
                elif c.value is None and n in self.defaults:
                    v = self.defaults[n]
                else:
                    v = c.value
                vals.append(export._cell(v, decimal, None))
            w.writerow(vals)
        return buf.getvalue()


# ================================================================================================ Workspace
class Workspace:
    """Усі чотири таблиці + папка даних. Зберігання: <папка>/<сутність>.csv (UTF-8 із BOM; заголовок — канонічні імена)."""

    FILES = {e: f"{e}.csv" for e in schema.ENTITIES}

    def __init__(self, folder, settings=None, lang="uk"):
        self.folder = folder
        self.settings = settings or Settings()
        self.lang = FL.normalize_lang(lang)
        self.tables = {e: EditableTable(e, self.settings, self.lang) for e in schema.ENTITIES}
        self.as_of = None                      # дата залишків для порожніх `as_of` у stock

    def path(self, entity):
        return os.path.join(self.folder, self.FILES[entity])

    def set_as_of(self, value):
        """Дата залишків (рядок або datetime): підставляється в порожні клітинки `as_of` при збереженні й перевірці."""
        if value in (None, ""):
            self.as_of = None
            self.tables["stock"].defaults.pop("as_of", None)
            return CellState(EMPTY, "")
        val, st = parse_cell("date", value, self.settings)
        if st.state == ERROR:
            return st
        self.as_of = val
        self.tables["stock"].defaults["as_of"] = val
        return st

    def dirty(self):
        return any(t.dirty for t in self.tables.values())

    # ---------- завантаження / збереження
    def load(self):
        """Читає наявні CSV з папки (якщо є). -> {сутність: рядків}."""
        from foilcast.importers import textfile
        counts = {}
        for e, t in self.tables.items():
            p = self.path(e)
            if not os.path.isfile(p):
                continue
            raw = textfile.read_text_file(p)
            n, _sk = t.load_grid(raw["rows"], header=True)
            counts[e] = n
        st = self.tables["stock"]
        dates = [r["as_of"].value for r in st.rows if r["as_of"].value is not None]
        if dates:
            self.set_as_of(max(dates))
        return counts

    def save(self, entities=None, backup=True):
        """Зберігає таблиці (лише непорожні або наявні файли). Атомарно; попередній файл -> <ім'я>.csv.bak. -> {сутність: шлях}."""
        os.makedirs(self.folder, exist_ok=True)
        out = {}
        for e in (entities or ENTITY_ORDER):
            t = self.tables[e]
            has_rows = any(not t.row_is_blank(i) for i in range(len(t)))
            p = self.path(e)
            if not has_rows and not os.path.isfile(p):
                continue
            text = t.to_csv_text()
            fd, tmp = tempfile.mkstemp(prefix=".data-", suffix=".tmp", dir=self.folder)
            try:
                with os.fdopen(fd, "wb") as fh:
                    fh.write(b"\xef\xbb\xbf" + text.encode("utf-8"))
                if backup and os.path.isfile(p):
                    os.replace(p, p + ".bak")
                os.replace(tmp, p)
            finally:
                if os.path.exists(tmp):
                    os.remove(tmp)
            t.dirty = False
            if has_rows:
                out[e] = p
        return out

    # ---------- перевірка
    def to_dataset(self):
        ds = R.Dataset(as_of=self.as_of)
        for e, t in self.tables.items():
            setattr(ds, e, t.to_records())
        return ds

    def issues(self, with_dataset_checks=True):
        """Знахідки всіх таблиць + міжтабличні й наборові перевірки (дублікати, написання груп, коди без довідника)."""
        out = []
        for e in ENTITY_ORDER:
            out += self.tables[e].issues()
        ds = self.to_dataset()
        st = self.tables["stock"]
        if len(st) and any(not st.row_is_blank(i) for i in range(len(st))) and self.as_of is None \
                and not any(st.rows[i]["as_of"].value for i in range(len(st))):
            out.append(Issue("warn", "stock", None, "as_of",
                             _L("не задано дату залишків: буде взято системну дату (з попередженням у звіті)")))
        items = {x.item_code for x in ds.items}
        if ds.items or ds.stock or ds.consumption:
            for e in ("stock", "consumption", "orders"):
                missing = sorted({x.item_code for x in getattr(ds, e) if x.item_code and x.item_code not in items})
                if missing and ds.items:
                    out.append(Issue("warn", e, None, "item_code", _L("коди без довідника: {p1}", p1=', '.join(missing[:6]))
                                     + ("…" if len(missing) > 6 else "")))
        if with_dataset_checks:
            for f in mvalidate.check_dataset(ds, "/", None):
                out.append(Issue("warn", f.entity, None, None, f.text))
        return out

    def has_examples(self):
        ex = set(schema.EXAMPLE_CODES)
        return any(isinstance(t.rows[i]["item_code"].value, str) and t.rows[i]["item_code"].value in ex
                   for t in self.tables.values() for i in range(len(t)))

    def blockers(self, allow_examples=False):
        """Що заважає формувати звіт: [(код, текст)]. Коди: examples | no_data | cell_errors (рішення — за кодом, не за текстом)."""
        out = []
        if self.has_examples() and not allow_examples:
            out.append(("examples", _L("у таблицях лишилися приклади з шаблону (коди EX-…): видаліть їх або запустіть як демо")))
        for e, title in (("stock", _L("залишки")), ("consumption", _L("списання")), ("items", _L("довідник"))):
            t = self.tables[e]
            if not any(not t.row_is_blank(i) for i in range(len(t))):
                out.append(("no_data", _L("немає даних: {title}", title=title)))
        errs = [i for i in self.issues(with_dataset_checks=False) if i.level == "error"]
        if errs:
            out.append(("cell_errors", _L("помилок у клітинках: {p1}", p1=len(errs))))
        return out

    def ready(self, allow_examples=False):
        """-> (можна формувати?, причини). Потрібні: залишки, списання, довідник без помилок у клітинках; приклади шаблону (EX-…)
        блокують формування, доки їх не видалено (або allow_examples=True — свідомий демо-запуск)."""
        reasons = [text for _code, text in self.blockers(allow_examples)]
        return not reasons, reasons

    def paths(self, include_orders=True):
        """Шляхи файлів для run_processing ({роль: шлях}) — лише наявні на диску."""
        out = {}
        for e in schema.ENTITIES:
            if e == "orders" and not include_orders:
                continue
            p = self.path(e)
            if os.path.isfile(p):
                out[schema.ENTITIES[e].role] = p
        return out
