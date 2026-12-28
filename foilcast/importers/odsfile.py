"""ODS (OpenDocument Spreadsheet) -> таблиця: без сторонніх залежностей (zip + потоковий XML).

Беруться кешовані значення клітинок (формули не обчислюються). Типи: float/percentage/currency -> число, date -> datetime,
boolean -> bool, string -> текст. Об'єднані клітинки повертаються як merged-діапазони (як для XLSX). Захист: ліміт розміру
content.xml, ліміти повторів порожніх рядків/колонок (`number-rows-repeated` на мільйон порожніх рядків)."""
import datetime as dt
import re
import zipfile
import xml.etree.ElementTree as ET

from .textfile import ImportError_
from foilcast.i18n import _L

NS = {"office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
      "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
      "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0"}
_T = "{%s}" % NS["table"]
_O = "{%s}" % NS["office"]
_X = "{%s}" % NS["text"]
MAX_CONTENT_BYTES = 400 * 1024 * 1024
MAX_EMPTY_REPEAT = 50
MAX_COLS = 16384


def _cell_text(cell):
    parts = []
    for p in cell.findall(_X + "p"):
        parts.append("".join(p.itertext()))
    return "\n".join(parts)


def _date(s):
    s = s.strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?", s)
    if not m:
        return s
    try:
        return dt.datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4] or 0), int(m[5] or 0), int(m[6] or 0))
    except ValueError:
        return s


def _value(cell):
    vt = cell.get(_O + "value-type")
    if vt is None:
        return None
    if vt in ("float", "percentage", "currency"):
        raw = cell.get(_O + "value")
        try:
            f = float(raw)
        except (TypeError, ValueError):
            return _cell_text(cell) or None
        return int(f) if f.is_integer() and "." not in (raw or "") and "e" not in (raw or "").lower() else f
    if vt == "date":
        return _date(cell.get(_O + "date-value") or _cell_text(cell))
    if vt == "boolean":
        return (cell.get(_O + "boolean-value") or "").lower() == "true"
    if vt == "string":
        sv = cell.get(_O + "string-value")
        return sv if sv is not None else (_cell_text(cell) or None)
    if vt == "time":
        return _cell_text(cell) or None
    return _cell_text(cell) or None


def sheet_names(path):
    with zipfile.ZipFile(path) as z:
        info = z.getinfo("content.xml")
        if info.file_size > MAX_CONTENT_BYTES:
            raise ImportError_(_L("ODS: content.xml завеликий"))
        with z.open("content.xml") as fh:
            return [el.get(_T + "name") for _ev, el in ET.iterparse(fh, events=("start",))
                    if el.tag == _T + "table"]


def read_ods_file(path, sheet_name="", max_rows=None):
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ImportError_(_L("ODS: файл не є архівом OpenDocument")) from exc
    with z:
        try:
            info = z.getinfo("content.xml")
        except KeyError as exc:
            raise ImportError_(_L("ODS: немає content.xml")) from exc
        if info.file_size > MAX_CONTENT_BYTES:
            raise ImportError_(_L("ODS: content.xml завеликий ({p1} МБ)", p1=info.file_size // (1024 * 1024)))
        with z.open("content.xml") as probe:                 # ODS не потребує сутностей: відкидаємо «бомби» XML (billion laughs)
            if b"<!ENTITY" in probe.read(65536):
                raise ImportError_(_L("ODS: content.xml містить оголошення сутностей (<!ENTITY>) — файл відхилено з "
            "міркувань безпеки"))
        names, target = [], None
        rows, merged = [], []
        with z.open("content.xml") as fh:
            cur_name, row_i, in_target = None, 0, False
            ctx = ET.iterparse(fh, events=("start", "end"))
            for ev, el in ctx:
                if ev == "start" and el.tag == _T + "table":
                    cur_name = el.get(_T + "name")
                    names.append(cur_name)
                    in_target = (not sheet_name and target is None) or (sheet_name and cur_name == sheet_name)
                    if in_target:
                        target = cur_name
                        rows, merged, row_i = [], [], 0
                    continue
                if ev == "end" and el.tag == _T + "table-row" and in_target:
                    rep = int(el.get(_T + "number-rows-repeated", "1") or 1)
                    cells, col = [], 0
                    for c in el:
                        if c.tag not in (_T + "table-cell", _T + "covered-table-cell"):
                            continue
                        crep = int(c.get(_T + "number-columns-repeated", "1") or 1)
                        val = None if c.tag == _T + "covered-table-cell" else _value(c)
                        cs = int(c.get(_T + "number-columns-spanned", "1") or 1)
                        rs = int(c.get(_T + "number-rows-spanned", "1") or 1)
                        if (cs > 1 or rs > 1) and c.tag == _T + "table-cell":
                            merged.append((row_i, col, row_i + rs - 1, col + cs - 1))
                        if val is None and crep > MAX_EMPTY_REPEAT:
                            col += crep
                            continue
                        for _ in range(min(crep, MAX_COLS - col if MAX_COLS > col else 0)):
                            cells.append((col, val))
                            col += 1
                    width = max((cc for cc, _v in cells), default=-1) + 1
                    row = [None] * width
                    for cc, v in cells:
                        row[cc] = v
                    while row and row[-1] is None:
                        row.pop()
                    if not row and rep > MAX_EMPTY_REPEAT:
                        row_i += rep            # хвіст порожніх рядків — пропускаємо
                    else:
                        for _ in range(rep):
                            rows.append(list(row))
                            row_i += 1
                    el.clear()
                    if max_rows is not None and len(rows) >= max_rows:
                        break
                if ev == "end" and el.tag == _T + "table" and in_target:
                    in_target = False
                    if sheet_name:
                        break
        if sheet_name and target is None:
            raise ImportError_(_L("Лист «{sheet_name}» не знайдено. Є: {p1}", sheet_name=sheet_name, p1=', '.join(n for n in names if n)))
        if target is None:
            raise ImportError_(_L("ODS: у файлі немає таблиць"))
    while rows and not rows[-1]:
        rows.pop()
    return {"rows": rows, "title": target, "merged": merged,
            "meta": {"format": "ods", "notes": [], "sheets": names}}
