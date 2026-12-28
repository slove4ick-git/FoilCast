"""Excel XML 2003 (SpreadsheetML, «.xml» або «.xls» з <Workbook>) -> таблиця. Лише стандартна бібліотека.

Типи Data: Number -> int/float, DateTime -> datetime, Boolean -> bool, String -> текст, Error -> текст «#…». ss:Index (пропуск
клітинок/рядків) і ss:MergeAcross/MergeDown підтримуються; формули не обчислюються (беруться кешовані значення).
Захист: сутності XML (<!ENTITY>) відхиляються (billion laughs), ліміт розміру."""
import datetime as dt
import re
import xml.etree.ElementTree as ET

from .textfile import ImportError_
from foilcast.i18n import _L

NS = "urn:schemas-microsoft-com:office:spreadsheet"
_S = "{%s}" % NS
MAX_BYTES = 400 * 1024 * 1024
MAX_GAP = 100000


def _num(text):
    s = text.strip()
    try:
        f = float(s)
    except ValueError:
        return text
    return int(f) if f.is_integer() and "." not in s and "e" not in s.lower() else f


def _datetime(text):
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?)?", text.strip())
    if not m:
        return text
    try:
        return dt.datetime(int(m[1]), int(m[2]), int(m[3]), int(m[4] or 0), int(m[5] or 0), int(m[6] or 0))
    except ValueError:
        return text


def _value(data):
    if data is None:
        return None
    typ = data.get(_S + "Type", "String")
    text = "".join(data.itertext())
    if typ == "Number":
        return _num(text) if text.strip() else None
    if typ == "DateTime":
        return _datetime(text) if text.strip() else None
    if typ == "Boolean":
        return text.strip() in ("1", "true", "True")
    if typ == "Error":
        return text or "#ERROR"
    return text if text != "" else None


def read_xml2003_bytes(raw, sheet_name="", title="xml"):
    if len(raw) > MAX_BYTES:
        raise ImportError_(_L("XML завеликий ({p1} МБ)", p1=len(raw) // (1024 * 1024)))
    if b"<!ENTITY" in raw[:65536]:
        raise ImportError_(_L("XML містить оголошення сутностей (<!ENTITY>) — файл відхилено з міркувань безпеки"))
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise ImportError_(_L("XML не розібрано: {exc}", exc=exc)) from exc
    sheets = root.findall(_S + "Worksheet")
    if not sheets:
        raise ImportError_(_L("XML 2003: немає аркушів (<Worksheet>)"))
    names = [ws.get(_S + "Name") or f"Sheet{i}" for i, ws in enumerate(sheets, 1)]
    if sheet_name:
        if sheet_name not in names:
            raise ImportError_(_L("Лист «{sheet_name}» не знайдено. Є: {p1}", sheet_name=sheet_name, p1=', '.join(names)))
        idx = names.index(sheet_name)
    else:
        idx = 0
    table = sheets[idx].find(_S + "Table")
    rows, merged = [], []
    if table is not None:
        for row in table.findall(_S + "Row"):
            ri = row.get(_S + "Index")
            if ri:
                target = int(ri) - 1
                if target - len(rows) > MAX_GAP:
                    raise ImportError_(_L("XML 2003: надто великий пропуск рядків (ss:Index)"))
                while len(rows) < target:
                    rows.append([])
            cells, col = [], 0
            for cell in row.findall(_S + "Cell"):
                ci = cell.get(_S + "Index")
                if ci:
                    col = int(ci) - 1
                    if col - len(cells) > MAX_GAP:
                        raise ImportError_(_L("XML 2003: надто великий пропуск клітинок (ss:Index)"))
                while len(cells) < col:
                    cells.append(None)
                cells.append(_value(cell.find(_S + "Data")))
                across, down = int(cell.get(_S + "MergeAcross", 0) or 0), int(cell.get(_S + "MergeDown", 0) or 0)
                if across or down:
                    merged.append((len(rows), col, len(rows) + down, col + across))
                for _ in range(across):
                    cells.append(None)
                col = len(cells)
            while cells and cells[-1] is None:
                cells.pop()
            rows.append(cells)
    while rows and not rows[-1]:
        rows.pop()
    return {"rows": rows, "title": names[idx], "merged": merged,
            "meta": {"format": "xml2003", "notes": [], "sheets": names}}


def read_xml2003_file(path, sheet_name=""):
    import os
    with open(path, "rb") as fh:
        raw = fh.read()
    return read_xml2003_bytes(raw, sheet_name, os.path.splitext(os.path.basename(path))[0])


def sheet_names_xml2003(path):
    return read_xml2003_file(path)["meta"]["sheets"]
