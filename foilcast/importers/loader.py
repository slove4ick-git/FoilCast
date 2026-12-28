"""Єдиний завантажувач таблиць: файл -> RawTable-словник {"rows", "title", "merged", "meta"} для ВСІХ форматів.

Формат визначається за ВМІСТОМ (sniff), розширення — лише підказка. Розбіжність розширення й вмісту повертається в
meta["flags"] = ["format_by_content"] і meta["notes"]; engine показує її в «Проблемах» (ImportFormatMismatch).
Непридатний вміст (двійкові дані, чужий ZIP/XML, порожній файл) -> зрозуміла ImportError_, а не «сміття» в таблиці."""
import os

from . import sniff
from .textfile import ImportError_
from foilcast.i18n import _L

SHEET_LISTERS = {}                  # заповнюється нижче (ліниві імпорти)


def _unsupported(path, kind):
    ext = os.path.splitext(path)[1].lower() or _L("(без розширення)")
    why = {"binary": _L("вміст двійковий і не схожий на таблицю"),
           "zip_other": _L("це ZIP-архів, але не XLSX і не ODS"),
           "xml_other": _L("це XML, але не Excel XML 2003 (SpreadsheetML)"),
           "empty": _L("файл порожній")}.get(kind, _L("невідомий вміст ({kind})", kind=kind))
    return ImportError_(_L("Файл «{p1}» ({ext}) не прочитано: {why}. Підтримуються Excel (XLSX/XLSM/XLS), "
            "CSV/TSV, JSON, ODS, HTML-таблиця, Excel XML 2003", p1=os.path.basename(path), ext=ext, why=why))


def load_any(path, sheet_name="", options=None, max_rows=None):
    options = options or {}
    try:
        family, kind, note = sniff.resolve(path)
    except OSError as exc:
        raise ImportError_(_L("файл не прочитано ({p1}: {exc})", p1=type(exc).__name__, exc=exc)) from exc
    if family is None:
        raise _unsupported(path, kind)
    if family == "xlsx":
        from .excel import load_xlsx
        raw = load_xlsx(path, sheet_name)
    elif family == "xls":
        from .excel import load_xls
        raw = load_xls(path, sheet_name)
    elif family == "ods":
        from .odsfile import read_ods_file
        raw = read_ods_file(path, sheet_name, max_rows)
    elif family == "html":
        from .htmlfile import read_html_file
        raw = read_html_file(path, sheet_name, options.get("encoding", "auto"))
    elif family == "xml2003":
        from .xml2003 import read_xml2003_file
        raw = read_xml2003_file(path, sheet_name)
    elif family == "json":
        from .jsonfile import read_json_file
        raw = read_json_file(path, sheet_name, options.get("encoding", "auto"))
    else:
        from .textfile import read_text_file
        delim = options.get("delimiter", "auto")
        if delim == "auto" and path.lower().endswith((".tsv", ".tab")):
            delim = "\t"
        raw = read_text_file(path, options.get("encoding", "auto"), delim, max_rows)
    if max_rows is not None:
        raw["rows"] = raw["rows"][:max_rows]
    meta = raw.setdefault("meta", {})
    meta.setdefault("notes", [])
    meta["sniffed"] = kind
    if note:
        meta["notes"] = [note] + list(meta["notes"])
        meta["flags"] = list(meta.get("flags") or []) + ["format_by_content"]
        meta["format_note"] = note
    return raw


def list_sheets(path):
    """Назви аркушів/таблиць файла (для вибору в майстрі). CSV/текст -> []."""
    family, kind, _note = sniff.resolve(path)
    if family is None:
        raise _unsupported(path, kind)
    if family == "xlsx":
        from .excel import sheet_names_xlsx
        return sheet_names_xlsx(path)
    if family == "xls":
        from .excel import sheet_names_xls
        return sheet_names_xls(path)
    if family == "ods":
        from .odsfile import sheet_names
        return sheet_names(path)
    if family == "html":
        from .htmlfile import sheet_names_html
        return sheet_names_html(path)
    if family == "xml2003":
        from .xml2003 import sheet_names_xml2003
        return sheet_names_xml2003(path)
    if family == "json":
        from . import jsonfile
        return jsonfile.table_names(path)
    return []
