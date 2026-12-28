"""Визначення РЕАЛЬНОГО формату файла за вмістом (а не за розширенням).

Китайські та інші системи часто віддають «.xls», що насправді є HTML-таблицею, SpreadsheetML 2003 або CSV; бувають і
«.csv», що є xlsx. Розширення лише підказка: програма читає за вмістом і ПОВІДОМЛЯЄ про розбіжність.

kind: xlsx | xls | ods | html | xml2003 | text | binary | zip_other | xml_other | empty
Читається лише початок файла (64 КБ) і, для ZIP, перелік імен — це швидко навіть для великих файлів."""
import os
import zipfile
from foilcast.i18n import _L
from foilcast.i18n import lazy

HEAD_BYTES = 65536
OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
BOMS = ((b"\xef\xbb\xbf", "utf-8"), (b"\xff\xfe\x00\x00", "utf-32-le"), (b"\x00\x00\xfe\xff", "utf-32-be"),
        (b"\xff\xfe", "utf-16-le"), (b"\xfe\xff", "utf-16-be"))

# сімейство розширення: яке читання очікується за назвою файла
FAMILY_BY_EXT = {".xlsx": "xlsx", ".xlsm": "xlsx", ".xls": "xls", ".ods": "ods", ".csv": "text", ".tsv": "text",
                 ".tab": "text", ".txt": "text", ".json": "json", ".html": "html", ".htm": "html", ".xml": "xml2003"}
KIND_LABEL = lazy({"xlsx": "Excel (XLSX)", "xls": "Excel 97-2003 (XLS)", "ods": "OpenDocument (ODS)", "html": "HTML-таблиця",
              "xml2003": "Excel XML 2003 (SpreadsheetML)", "text": "текст (CSV)", "binary": "двійкові дані",
              "zip_other": "ZIP-архів (не XLSX/ODS)", "xml_other": "XML (не SpreadsheetML)", "empty": "порожній файл",
              "json": "JSON"}, "report")


def head_text(raw):
    """Початок файла як текст лише для розпізнавання розмітки (BOM -> відповідне кодування, інакше latin-1)."""
    for bom, enc in BOMS:
        if raw.startswith(bom):
            try:
                return raw[len(bom):].decode(enc, "replace")
            except LookupError:
                break
    if raw[:200].count(b"\x00") >= 40:                      # UTF-16 без BOM
        enc = "utf-16-le" if raw[1:200:2].count(b"\x00") > raw[0:200:2].count(b"\x00") else "utf-16-be"
        return raw.decode(enc, "replace")
    return raw.decode("latin-1")


def _looks_binary(raw):
    if not raw:
        return False
    if any(raw.startswith(bom) for bom, _enc in BOMS):      # BOM => текст (у UTF-16 кирилиця дає «керівні» байти)
        return False
    if raw.count(b"\x00") >= 0.3 * len(raw):                # UTF-16/32 — текст
        return False
    ctrl = sum(1 for b in raw if b < 9 or 14 <= b < 32)
    return ctrl > 0.02 * len(raw)


def sniff_bytes(raw, zip_names=None):
    """-> kind за початком файла `raw` (і переліком імен ZIP, якщо файл — архів)."""
    if not raw:
        return "empty"
    if raw.startswith(b"PK\x03\x04") or raw.startswith(b"PK\x05\x06"):
        names = zip_names or []
        if "xl/workbook.xml" in names or any(n.startswith("xl/") for n in names):
            return "xlsx"
        if "content.xml" in names and ("mimetype" in names or "META-INF/manifest.xml" in names or True):
            return "ods"
        return "zip_other"
    if raw.startswith(OLE2):
        return "xls"
    if _looks_binary(raw):
        return "binary"
    low = head_text(raw).lstrip("\ufeff \t\r\n").lower()
    if low.startswith("<"):
        if "urn:schemas-microsoft-com:office:spreadsheet" in low[:4096] or "<workbook" in low[:2048]:
            return "xml2003"
        if low.startswith(("<html", "<!doctype html", "<table", "<meta", "<head", "<body")) or "<table" in low[:8192]:
            return "html"
        if low.startswith("<?xml") or low.startswith("<!doctype"):
            return "xml_other"
    return "text"


def sniff(path):
    """Файл -> kind. Помилки читання піднімаються як OSError."""
    size = os.path.getsize(path)
    if size == 0:
        return "empty"
    with open(path, "rb") as fh:
        raw = fh.read(HEAD_BYTES)
    names = None
    if raw.startswith(b"PK\x03\x04") or raw.startswith(b"PK\x05\x06"):
        try:
            with zipfile.ZipFile(path) as z:
                names = z.namelist()
        except zipfile.BadZipFile:
            return "zip_other"
    return sniff_bytes(raw, names)


def family_of_ext(path):
    return FAMILY_BY_EXT.get(os.path.splitext(path)[1].lower())


def resolve(path):
    """-> (family, kind, mismatch_note|None). family — який читач застосувати: xlsx|xls|ods|html|xml2003|text|json.
    Виняток ImportError_ піднімає виклик (loader) для binary/zip_other/xml_other/empty."""
    kind = sniff(path)
    ext_family = family_of_ext(path)
    if kind in ("xlsx", "xls", "ods", "html", "xml2003"):
        family = kind
    elif kind == "text":
        family = "json" if ext_family == "json" else "text"
    else:
        return None, kind, None
    note = None
    if ext_family and ext_family != family and not (ext_family == "text" and family == "text"):
        note = (_L("розширення «{p1}» очікує {p2}, а вміст файла — {p3}: прочитано за вмістом", p1=os.path.splitext(path)[1].lower(), p2=KIND_LABEL.get(ext_family, ext_family), p3=KIND_LABEL.get(family, family)))
    return family, kind, note
