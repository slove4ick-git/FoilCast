"""Імпорт таблиць із файлів і буфера (фаза 3): XLSX/XLSM/XLS, CSV/TSV/TXT, JSON, ODS, HTML-таблиця, Excel XML 2003, буфер.

Усі адаптери повертають однаковий RawTable-словник {"rows", "title", "merged", "meta"}; engine.readers обгортає його в
SheetData. Формат визначається за ВМІСТОМ (`sniff`), розширення — підказка. Значення текстових форматів лишаються текстом —
їх типізує `coerce` за профілем і схемою; Excel/ODS/XML 2003 уже типізовані (текстові клітинки — обережна типізація)."""
import os

from .textfile import ImportError_  # noqa: F401  (ValueError)

EXCEL_EXT = (".xlsx", ".xlsm", ".xls")
TEXT_EXT = (".csv", ".tsv", ".tab", ".txt")
JSON_EXT = (".json",)
ODS_EXT = (".ods",)
MARKUP_EXT = (".html", ".htm", ".xml")
TABLE_EXT = TEXT_EXT + JSON_EXT + ODS_EXT + MARKUP_EXT
ALL_EXT = EXCEL_EXT + TABLE_EXT
# Що шукати в папці input/ і приймати при перетягуванні: без .txt/.tab (там лежать README та службові тексти) і без
# .html/.xml (довільні файли поруч); їх можна вибрати явно
AUTO_EXT = EXCEL_EXT + (".csv", ".tsv", ".json", ".ods")
TEXT_FORMATS = ("csv", "json", "paste", "html")      # формати, клітинки яких ще ТЕКСТ -> повна типізація (coerce, strict)
LENIENT_FORMATS = ("xlsx", "xls", "ods", "xml2003")   # типізовані формати: обережна типізація лише текстових клітинок


def is_table_file(path):
    return os.path.splitext(path)[1].lower() in TABLE_EXT


def load_table(path, sheet_name="", options=None, max_rows=None):
    """Файл (будь-який підтримуваний формат) -> RawTable-словник. options: {"encoding": "auto", "delimiter": "auto"}."""
    from .loader import load_any
    return load_any(path, sheet_name, options, max_rows)


def list_sheets(path):
    from .loader import list_sheets as _ls
    return _ls(path)


def describe(path, sheet="", options=None, preview_rows=20):
    from .inspect import describe as _d
    return _d(path, sheet, options, preview_rows)


def load_pasted(text, options=None):
    """Текст із буфера (TSV/CSV) -> RawTable-словник."""
    from .paste import read_pasted_text
    return read_pasted_text(text, (options or {}).get("delimiter", "auto"))


def paste_to_file(text, folder, name="pasted", delimiter="auto"):
    from .paste import paste_to_file as _p
    return _p(text, folder, name, delimiter)
