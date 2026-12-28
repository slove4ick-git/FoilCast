"""HTML-таблиця (типовий «.xls» багатьох ERP/CRM) -> таблиця. Лише стандартна бібліотека (html.parser).

Беруться усі <table>; таблицю вибирає `sheet` («table N», номер N із 1, або текст <caption>), без вказівки — найбільша.
colspan/rowspan розгортаються (покриті клітинки — None, об'єднання повертаються як merged). Текст клітинки: теги
прибираються, <br> -> пробіл, сутності розкодовуються, <script>/<style> ігноруються. Значення лишаються ТЕКСТОМ (типізує coerce).
Кодування: BOM / <meta charset> / ті самі правила, що для CSV (UTF-8, GB18030, cp1251, …)."""
import re
from html.parser import HTMLParser

from .textfile import ImportError_, decode_bytes
from foilcast.i18n import _L

_META_CHARSET = re.compile(rb"""<meta[^>]+charset\s*=\s*["']?\s*([A-Za-z0-9_\-:]+)""", re.IGNORECASE)
MAX_TABLES = 500


class _TableParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables = []                 # [{"caption", "rows", "merged"}]
        self._stack = []                 # вкладені таблиці
        self._skip = 0                   # у <script>/<style>
        self._in_caption = False

    # --- допоміжне
    def _cur(self):
        return self._stack[-1] if self._stack else None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in ("script", "style"):
            self._skip += 1
        elif tag == "table":
            if len(self.tables) + len(self._stack) < MAX_TABLES:
                self._stack.append({"caption": "", "rows": [], "merged": [], "row": None, "cell": None, "span_down": {},
                                    "cs": 1, "rs": 1})
        elif tag == "caption" and self._cur() is not None:
            self._in_caption = True
        elif tag == "tr" and self._cur() is not None:
            self._close_cell()
            self._close_row()
            t = self._cur()
            t["row"] = []
            self._fill_span_down(t)                                      # клітинки, зайняті rowspan згори
        elif tag in ("td", "th") and self._cur() is not None:
            t = self._cur()
            if t["row"] is None:
                t["row"] = []
                self._fill_span_down(t)
            self._close_cell()
            t["cell"] = []
            t["cs"] = self._span(a.get("colspan"))
            t["rs"] = self._span(a.get("rowspan"))
        elif tag == "br" and self._cur() is not None and self._cur()["cell"] is not None:
            self._cur()["cell"].append(" ")

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self._skip = max(0, self._skip - 1)
        elif tag == "caption":
            self._in_caption = False
        elif tag in ("td", "th"):
            self._close_cell()
        elif tag == "tr":
            self._close_cell()
            self._close_row()
        elif tag == "table" and self._stack:
            self._close_cell()
            self._close_row()
            self.tables.append(self._stack.pop())

    def handle_data(self, data):
        t = self._cur()
        if t is None or self._skip:
            return
        if self._in_caption:
            t["caption"] += data
        elif t["cell"] is not None:
            t["cell"].append(data)

    # --- побудова сітки
    @staticmethod
    def _span(v):
        try:
            return max(1, min(int(str(v).strip()), 1000))
        except (TypeError, ValueError):
            return 1

    @staticmethod
    def _fill_span_down(t):
        row = t["row"]
        while len(row) in t["span_down"]:
            col = len(row)
            left = t["span_down"][col]
            row.append(None)
            if left <= 1:
                del t["span_down"][col]
            else:
                t["span_down"][col] = left - 1

    def _close_cell(self):
        t = self._cur()
        if t is None or t["cell"] is None:
            return
        text = re.sub(r"\s+", " ", "".join(t["cell"]).replace("\xa0", " ")).strip()
        row = t["row"]
        if row is None:
            t["row"] = row = []
        c0, r0 = len(row), len(t["rows"])
        row.append(text if text else None)
        for _ in range(t["cs"] - 1):
            row.append(None)
        if t["rs"] > 1:
            for k in range(t["cs"]):
                t["span_down"][c0 + k] = t["rs"] - 1
        if t["cs"] > 1 or t["rs"] > 1:
            t["merged"].append((r0, c0, r0 + t["rs"] - 1, c0 + t["cs"] - 1))
        t["cell"] = None
        t["cs"] = t["rs"] = 1
        self._fill_span_down(t)

    def _close_row(self):
        t = self._cur()
        if t is None or t["row"] is None:
            return
        self._fill_span_down(t)
        t["rows"].append(t["row"])
        t["row"] = None


def _declared_charset(raw):
    m = _META_CHARSET.search(raw[:8192])
    return m.group(1).decode("ascii", "ignore") if m else None


def parse_html(text, sheet_name=""):
    p = _TableParser()
    try:
        p.feed(text)
        p.close()
    except Exception as exc:                                 # html.parser майже не падає, але хай буде зрозуміла помилка
        raise ImportError_(_L("HTML не розібрано ({p1})", p1=type(exc).__name__)) from exc
    tables = [t for t in p.tables if t["rows"]]
    if not tables:
        raise ImportError_(_L("HTML: у файлі немає таблиць (<table>) з рядками"))
    names = [(t["caption"].strip() or f"table {i}") for i, t in enumerate(tables, 1)]
    if sheet_name:
        key = sheet_name.strip().casefold()
        idx = next((i for i, n in enumerate(names) if n.casefold() == key), None)
        if idx is None and key.startswith("table "):
            key = key[6:]
        if idx is None and key.isdigit() and 1 <= int(key) <= len(tables):
            idx = int(key) - 1
        if idx is None:
            raise ImportError_(_L("Таблицю «{sheet_name}» не знайдено. Є: {p1}", sheet_name=sheet_name, p1=', '.join(names)))
    else:
        idx = max(range(len(tables)), key=lambda i: sum(1 for r in tables[i]["rows"] for c in r if c is not None))
    t = tables[idx]
    return t["rows"], t["merged"], names[idx], names


def read_html_bytes(raw, sheet_name="", encoding="auto", title="html"):
    declared = _declared_charset(raw)
    notes = []
    if encoding in (None, "", "auto") and declared:
        try:
            text, einfo = decode_bytes(raw, declared)
            einfo = dict(einfo, method="declared", note=None)
        except ImportError_:
            text, einfo = decode_bytes(raw, "auto")
            notes.append(_L("<meta charset={declared}> не підійшов до файла", declared=declared))
    else:
        text, einfo = decode_bytes(raw, encoding or "auto")
    rows, merged, name, names = parse_html(text, sheet_name)
    if einfo.get("note"):
        notes.insert(0, einfo["note"])
    if len(names) > 1 and not sheet_name:
        notes.append(_L("у файлі {p1} таблиць; взято найбільшу («{name}»); іншу вкажіть як аркуш: {p2}", p1=len(names), name=name, p2=', '.join(names[:6])))
    meta = {"format": "html", "encoding": einfo["encoding"], "encoding_method": einfo["method"],
            "encoding_confidence": einfo.get("confidence"), "notes": notes, "sheets": names}
    return {"rows": rows, "title": name, "merged": merged, "meta": meta}


def read_html_file(path, sheet_name="", encoding="auto"):
    import os
    with open(path, "rb") as fh:
        raw = fh.read()
    if not raw.strip():
        raise ImportError_(_L("файл порожній"))
    return read_html_bytes(raw, sheet_name, encoding, os.path.splitext(os.path.basename(path))[0])


def sheet_names_html(path):
    return read_html_file(path)["meta"]["sheets"]
