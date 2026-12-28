"""Огляд файла для майстра імпорту (фаза 4) і діагностики: формат, аркуші, кодування, роздільник, початок таблиці,
імовірний рядок заголовка. Нічого не змінює; читає лише потрібну частину."""
import datetime as dt
import os

from foilcast.model import values as V

from . import loader, sniff
from foilcast.i18n import _L

CELL_CLASSES = ("empty", "num", "date", "text")


def classify(v):
    """Клас клітинки для евристик: empty | num | date | text (рядки розбираються так само, як при імпорті)."""
    if v is None:
        return "empty"
    if isinstance(v, bool):
        return "text"
    if isinstance(v, (int, float)):
        return "num"
    if isinstance(v, (dt.datetime, dt.date)):
        return "date"
    s = V.clean_text(v)
    if not s:
        return "empty"
    if V.parse_number_text(s).ok:
        return "num"
    if V.parse_date_text(s).ok:
        return "date"
    return "text"


def guess_header_row(rows, scan=40):
    """-> (індекс першого рядка заголовка | None, кількість рядків заголовка). Заголовок = рядок із «достатньою» шириною,
    де майже всі клітинки — текст; багаторівневий заголовок (напр. «Остаток на…» + «Кол-во») — кілька таких рядків поспіль.
    Преамбула (звітні рядки з однією клітинкою) пропускається. Евристика: підтвердіть у майстрі."""
    prof = []
    for r in rows[:scan]:
        cls = [classify(c) for c in r]
        filled = [c for c in cls if c != "empty"]
        prof.append((len(filled), sum(1 for c in filled if c == "text"), len(filled) - sum(1 for c in filled if c == "text")))
    width = max((p[0] for p in prof), default=0)
    if width < 2:
        return None, 0
    min_w = max(2, int(width * 0.5))

    def is_header(i):
        n, txt, _other = prof[i]
        return n >= min_w and txt >= 0.8 * n
    start = next((i for i in range(len(prof)) if is_header(i)), None)
    if start is None:
        return None, 0
    count = 1
    while start + count < len(prof) and count < 3 and is_header(start + count):
        count += 1
    return start, count


def _display(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float):
        return repr(v)
    return str(v)


def describe(path, sheet="", options=None, preview_rows=20):
    """Огляд файла: {"path", "size", "kind", "family", "extension", "mismatch", "sheets", "sheet", "columns", "preview",
    "header_row", "header_rows_count", "encoding", "delimiter", "notes", "error"}. Помилки не піднімаються: поле "error".
    Для великих файлів читається обмежена кількість рядків (текстові формати)."""
    out = {"path": path, "size": None, "kind": None, "family": None, "extension": os.path.splitext(path)[1].lower(),
           "mismatch": None, "sheets": [], "sheet": sheet or "", "columns": 0, "preview": [], "header_row": None,
           "header_rows_count": 0, "encoding": None, "delimiter": None, "notes": [], "error": None}
    try:
        out["size"] = os.path.getsize(path)
        family, kind, note = sniff.resolve(path)
        out.update(kind=kind, family=family, mismatch=note)
        if family is None:
            raise loader._unsupported(path, kind)
        out["sheets"] = loader.list_sheets(path)
        if family == "json" and not sheet and out["sheets"]:         # пакет таблиць: для огляду беремо першу
            sheet = out["sheets"][0]
            out["notes"].append(_L("JSON-пакет: показано таблицю «{sheet}» (є: {p1})", sheet=sheet, p1=', '.join(out['sheets'])))
        raw = loader.load_any(path, sheet, options, max_rows=max(200, preview_rows))
        meta = raw.get("meta") or {}
        out.update(encoding=meta.get("encoding"), delimiter=meta.get("delimiter"))
        out["notes"] += [n for n in (meta.get("notes") or []) if n != out["mismatch"]]
        out["sheet"] = raw.get("title") or sheet or ""
        rows = raw["rows"]
        out["columns"] = max((len(r) for r in rows), default=0)
        out["preview"] = [[_display(c) for c in r] for r in rows[:preview_rows]]
        out["header_row"], out["header_rows_count"] = guess_header_row(rows)
    except (ValueError, OSError) as exc:             # ImportError_ — ValueError
        out["error"] = str(exc)
    return out
