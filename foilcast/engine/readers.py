"""Читання вхідних книг (лише читання, файли не змінюються) і пошук заголовків."""
import datetime as dt
import os
import re

from foilcast.model import values as _vals
from foilcast.i18n import _L

_WS = re.compile(r"\s+")
_BR = re.compile(r"<\s*br\s*/?\s*>", re.IGNORECASE)
_FOOTER_CACHE = {}


def _footer_patterns():
    """Підсумковий рядок «Всього рядків: N» зовнішньої системи — шаблони з профілю вхідного формату (aliases.footer_row_patterns;
    об'єднані за всіма профілями). Кожен шаблон має групу з числом."""
    from . import profile
    merged = profile.merged_aliases()
    cached = _FOOTER_CACHE.get("f")
    if cached is None or cached[0] is not merged:        # за ідентичністю об'єкта (id() після GC може повторитися)
        cached = _FOOTER_CACHE["f"] = (merged, [re.compile(p, re.IGNORECASE) for p in merged.get("footer_row_patterns", [])])
    return cached[1]


class SheetData:
    """Сітка клітинок аркуша. fmt — формат джерела (xlsx | xls | ods | xml2003 | html | csv | json | paste); meta — відомості
    імпорту (кодування, роздільник, попередження, прапори). coerce_mode: 'strict' — клітинки ще текст (CSV/JSON/HTML/буфер) і
    типізуються повністю; 'lenient' — формат типізований (Excel/ODS/XML 2003), типізуються лише текстові клітинки."""

    def __init__(self, path, title, rows, merged, fmt="xlsx", meta=None):
        self.path = path
        self.title = title
        self.rows = rows
        self.merged = merged
        self.fmt = fmt
        self.meta = meta or {}

    @property
    def needs_coercion(self):
        from foilcast import importers
        return self.fmt in importers.TEXT_FORMATS

    @property
    def coerce_mode(self):
        from foilcast import importers
        if self.fmt in importers.TEXT_FORMATS:
            return "strict"
        return "lenient" if self.fmt in importers.LENIENT_FORMATS else "off"

    def cell(self, r, c):
        if 0 <= r < len(self.rows) and 0 <= c < len(self.rows[r]):
            return self.rows[r][c]
        return None


def norm_text(v):
    if v is None:
        return ""
    s = str(v)
    s = _BR.sub(" ", s).replace("\xa0", " ").replace("\u202f", " ")
    return _WS.sub(" ", s).strip()


def norm_header(v):
    """Заголовок для порівняння: пробіли, регістр, повноширинні знаки (（ ） ： —> ( ) :) і нульова ширина (фаза 3)."""
    return _vals.fullwidth_to_ascii(norm_text(v)).translate(_vals._ZERO_WIDTH).casefold()


def norm_code(v):
    """Код -> текст (початкові нулі зберігаються). Повноширинні символи й нульова ширина зводяться до звичайних (фаза 3)."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if v != v:
            return ""
        return str(int(v)) if v.is_integer() else repr(v)
    return _vals.fullwidth_to_ascii(norm_text(v)).translate(_vals._ZERO_WIDTH).strip()


def footer_count(row):
    for v in row:
        if not isinstance(v, str):
            continue
        for rx in _footer_patterns():
            m = rx.search(v)
            if m:
                return int(m.group(1))
    return None


def load_sheet(path, sheet_name="", options=None, max_rows=None):
    """Файл -> SheetData. Формат визначається за вмістом (foilcast.importers.sniff): XLSX/XLSM/XLS, ODS, CSV/TSV/TXT, JSON,
    HTML-таблиця, Excel XML 2003. options: {"encoding", "delimiter"} для текстових форматів; max_rows — лише для визначення
    ролі файла. Непридатний вміст -> ValueError зі зрозумілим текстом."""
    from foilcast import importers
    raw = importers.load_table(path, sheet_name, options, max_rows)
    meta = raw["meta"]
    return SheetData(path, raw["title"], raw["rows"], raw["merged"], fmt=meta.get("format", "csv"), meta=meta)


def _load_xlsx(path, sheet_name):          # залишено для сумісності (старі виклики)
    from foilcast.importers.excel import load_xlsx
    raw = load_xlsx(path, sheet_name)
    return SheetData(path, raw["title"], raw["rows"], raw["merged"], fmt="xlsx", meta=raw["meta"])


def _load_xls(path, sheet_name):           # залишено для сумісності (старі виклики)
    from foilcast.importers.excel import load_xls
    raw = load_xls(path, sheet_name)
    return SheetData(path, raw["title"], raw["rows"], raw["merged"], fmt="xls", meta=raw["meta"])


def load_pasted(text, options=None):
    """Текст із буфера обміну (TSV/CSV) -> SheetData."""
    from foilcast import importers
    raw = importers.load_pasted(text, options)
    return SheetData("<paste>", raw["title"], raw["rows"], raw["merged"], fmt="paste", meta=raw["meta"])


def locate_header(sheet, header_row_1based, rows_count, key_header, scan_rows):
    """Повертає (top_row_0based, warning|None). Спершу — заданий рядок, далі пошук."""
    # key_header — один заголовок або список альтернатив (нейтральний профіль: канонічне ім'я + підписи кількох мов)
    keys = {norm_header(x) for x in ([key_header] if isinstance(key_header, str) else key_header)}

    def has_key(r):
        return any(norm_header(v) in keys for v in (sheet.rows[r] if r < len(sheet.rows) else []))

    want = header_row_1based - 1
    if 0 <= want < len(sheet.rows):
        for r in range(want, min(want + rows_count, len(sheet.rows))):
            if has_key(r):
                return want, None
    for r in range(min(scan_rows, len(sheet.rows))):
        if has_key(r):
            return r, _L("заголовок знайдено в рядку {p1}, а в налаштуваннях вказано рядок {header_row_1based}", p1=r + 1, header_row_1based=header_row_1based)
    return None, None


def build_header_map(sheet, top, rows_count):
    ncols = max((len(r) for r in sheet.rows[top:top + rows_count]), default=0)
    top_vals = [sheet.cell(top, c) for c in range(ncols)]
    if rows_count >= 2:
        for (r1, c1, r2, c2) in sheet.merged:
            if r1 == top and c2 > c1:
                for c in range(c1, min(c2, ncols - 1) + 1):
                    top_vals[c] = sheet.cell(top, c1)
        last = None
        for c in range(ncols):
            if norm_text(top_vals[c]):
                last = top_vals[c]
            elif norm_text(sheet.cell(top + 1, c)) and last is not None and _merged_known(sheet, top) is False:
                top_vals[c] = last
    cols = []
    for c in range(ncols):
        t = norm_text(top_vals[c])
        s = norm_text(sheet.cell(top + 1, c)) if rows_count >= 2 else ""
        if not t and not s:
            continue
        key = norm_header(t) if not s else f"{norm_header(t)}|{norm_header(s)}"
        cols.append({"col": c, "key": key, "top": t, "sub": s})
    return cols


def _merged_known(sheet, top):
    return any(r1 == top for (r1, _c1, _r2, _c2) in sheet.merged)


def find_column(cols, spec):
    """spec — рядок або список альтернативних назв (перша знайдена перемагає)."""
    if isinstance(spec, (list, tuple)):
        for one in spec:
            col = find_column(cols, one)
            if col is not None:
                return col
        return None
    parts = spec.split("|", 1)
    top_spec = norm_header(parts[0])
    sub_spec = norm_header(parts[1]) if len(parts) > 1 else ""
    prefix = top_spec.endswith("*")
    top_spec = top_spec.rstrip("*").strip()
    for col in cols:
        t, _, s = col["key"].partition("|")
        ok_top = t.startswith(top_spec) if prefix else t == top_spec
        if ok_top and s == sub_spec:
            return col
    return None


def parse_date(v):
    """Значення -> date | None. Спершу — розбір фази 3 (ISO, ДД.ММ.РРРР, 年月日, назви місяців, час), далі — старий
    розбір за перші 10 символів (текст після дати ігнорується, як раніше). Числа дат не є (потрібен allow_serial)."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        r = _vals.parse_date_text(v, "DMY", False)
        if r.ok and r.value is not None:
            return r.value.date()
        s = norm_text(v)
        for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%Y%m%d"):
            try:
                return dt.datetime.strptime(s[:10] if fmt != "%Y%m%d" else s[:8], fmt).date()
            except ValueError:
                pass
    return None


def parse_number(v):
    """(число|None, ok). None+ok=True — порожньо; ok=False — нечислове значення. Розряди (1 234,5 / 1,234.5 / 1.234,5) і
    повноширинні цифри підтримуються; десяткова кома — типово для двозначного «1,234» (як раніше); «nan»/«inf» — не число."""
    r = _vals.parse_number(v, "auto", ",", allow=())
    return r.value, r.ok


def formula_cells(path, sheet_title, all_formulas=False):
    """Множина (рядок0, колонка0) клітинок-формул БЕЗ збереженого результату.

    «Без результату» — немає <v>, або <v> порожній і клітинка не текстова. Формула з кешованим порожнім рядком
    (Excel: t="str", <v></v>, напр. IF(...;"";...)) — коректний порожній результат. Лише .xlsx/.xlsm.
    1.21.0: all_formulas=True — усі клітинки з формулою (для визначення планових дат, введених вручну).
    """
    import posixpath
    import zipfile
    import xml.etree.ElementTree as ET
    import zipfile as _zf
    try:
        if not _zf.is_zipfile(path):
            return set()
        with _zf.ZipFile(path) as _z:
            if "xl/workbook.xml" not in _z.namelist():        # не XLSX (напр. ODS) — формул Excel немає
                return set()
    except OSError:
        return set()
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
    with zipfile.ZipFile(path) as z:
        wbx = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = wbx.findall("m:sheets/m:sheet", ns)
        sh = next((x for x in sheets if x.get("name") == sheet_title), sheets[0])
        rid = sh.get("{%s}id" % ns["r"])
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next(x.get("Target") for x in rels.findall("pr:Relationship", ns) if x.get("Id") == rid)
        sp = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
        out = set()
        with z.open(sp) as fh:
            for _ev, el in ET.iterparse(fh):
                if el.tag != "{%s}c" % ns["m"]:
                    continue
                v = el.find("m:v", ns)
                no_cache = v is None or (not (v.text or "") and el.get("t") not in ("str", "inlineStr"))
                if el.find("m:f", ns) is not None and (no_cache or all_formulas):
                    m = re.match(r"([A-Z]+)(\d+)$", el.get("r") or "")
                    if m:
                        col = 0
                        for ch in m.group(1):
                            col = col * 26 + ord(ch) - 64
                        out.add((int(m.group(2)) - 1, col - 1))
                el.clear()
        return out
