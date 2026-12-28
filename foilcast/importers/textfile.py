"""CSV / TSV / текст із буфера: кодування, роздільник, лапки. Усе значення лишається ТЕКСТОМ (типізація — coerce.py).

Кодування (encoding="auto"): BOM (UTF-8/16/32) -> суворий UTF-8 -> GB18030 (надмножина GBK/GB2312) за часткою поширених
ієрогліфів -> cp1251 -> cp1252 -> latin-1 із попередженням. Результат евристики завжди ПОВІДОМЛЯЄТЬСЯ (info), а не
приймається мовчки; вказати кодування явно — параметр `encoding`.
Роздільник (delimiter="auto"): кома, крапка з комою, табуляція, «|» — за узгодженістю кількості полів у перших рядках.
Порожні клітинки -> None. Порожні рядки зберігаються (номери рядків = фізичні рядки файла, як у Excel).
"""
import codecs
import csv
import io
import re
from foilcast.i18n import _L

CANDIDATE_DELIMS = (",", ";", "\t", "|")
_FIELD_LIMIT = 10_000_000
FILE_LIMIT_BYTES = 512 * 1024 * 1024        # захист від випадкового завантаження гігантських файлів
NONASCII = re.compile(r"[^\x00-\x7f]")


class ImportError_(ValueError):
    """Файл не вдалося прочитати як таблицю (зрозуміле повідомлення для користувача)."""


def _bom(raw):
    if raw.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"
    if raw.startswith(codecs.BOM_UTF32_LE) or raw.startswith(codecs.BOM_UTF32_BE):
        return "utf-32"
    if raw.startswith(codecs.BOM_UTF16_LE) or raw.startswith(codecs.BOM_UTF16_BE):
        return "utf-16"
    return None


def _hanzi_stats(text):
    """(частка CJK серед не-ASCII, частка 'поширених' ієрогліфів серед CJK, кількість CJK). Поширені = рівень 1 GB2312
    (перший байт B0–D7)."""
    non = [c for c in text if ord(c) > 127]
    if not non:
        return 0.0, 0.0, 0
    cjk = [c for c in non if "\u4e00" <= c <= "\u9fff"]
    if not cjk:
        return 0.0, 0.0, 0
    common = 0
    for c in cjk:
        try:
            b = c.encode("gb2312")
        except UnicodeEncodeError:
            continue
        if len(b) == 2 and 0xB0 <= b[0] <= 0xD7:
            common += 1
    return len(cjk) / len(non), common / len(cjk), len(cjk)


def _cyrillic_share(text):
    non = [c for c in text if ord(c) > 127]
    if not non:
        return 0.0
    cyr = sum(1 for c in non if "\u0400" <= c <= "\u04ff")
    return cyr / len(non)


def decode_bytes(raw, encoding="auto"):
    """bytes -> (текст, info). info: encoding, method (explicit|bom|ascii|utf8|heuristic|fallback), confidence 0..1,
    note (текст попередження або None)."""
    if len(raw) > FILE_LIMIT_BYTES:
        raise ImportError_(_L("файл завеликий ({p1} МБ; ліміт {p2} МБ)", p1=len(raw) // (1024 * 1024), p2=FILE_LIMIT_BYTES // (1024 * 1024)))
    if encoding and encoding.lower() != "auto":
        try:
            text = raw.decode(encoding)
        except (LookupError, UnicodeDecodeError) as exc:
            raise ImportError_(_L("кодування «{encoding}» не підходить до файла ({exc___class_____name__}); змініть "
            "кодування або виберіть «авто»", encoding=encoding, exc___class_____name__=exc.__class__.__name__)) from exc
        return text.lstrip("\ufeff"), {"encoding": encoding, "method": "explicit", "confidence": 1.0, "note": None}
    b = _bom(raw)
    if b:
        try:
            return raw.decode(b).lstrip("\ufeff"), {"encoding": b, "method": "bom", "confidence": 1.0, "note": None}
        except UnicodeDecodeError:
            pass
    nul = raw.count(b"\x00")
    if nul and nul >= len(raw) * 0.3:                 # UTF-16 без BOM: нулі на непарних (LE) або парних (BE) позиціях
        enc16 = "utf-16-le" if raw[1::2].count(b"\x00") > raw[0::2].count(b"\x00") else "utf-16-be"
        try:
            return raw.decode(enc16), {"encoding": enc16, "method": "heuristic", "confidence": 0.9,
                                       "note": _L("кодування визначено евристично як {p1} (без BOM)", p1=enc16.upper())}
        except UnicodeDecodeError:
            pass
    if not NONASCII.search(raw.decode("latin-1")):
        return raw.decode("ascii"), {"encoding": "ascii", "method": "ascii", "confidence": 1.0, "note": None}
    try:
        return raw.decode("utf-8"), {"encoding": "utf-8", "method": "utf8", "confidence": 0.99, "note": None}
    except UnicodeDecodeError:
        pass
    results = {}
    for enc in ("gb18030", "cp1251", "cp1252"):
        try:
            results[enc] = raw.decode(enc)
        except UnicodeDecodeError:
            continue
    if "gb18030" in results:
        cjk_share, common, cjk_n = _hanzi_stats(results["gb18030"])
        # суворе декодування GB18030 вже саме по собі сильна ознака (кирилиця cp1251 майже ніколи не проходить його цілим файлом);
        # ієрогліфи мають бути поширеними. Змішаний текст (кирилиця + 年月日) приймається за кількістю ієрогліфів
        if (cjk_share >= 0.5 or cjk_n >= 3) and common >= 0.7:
            note = (_L("кодування визначено евристично як GB18030 (GBK/GB2312); якщо текст спотворено — "
            "вкажіть кодування явно (напр. cp1251)"))
            return results["gb18030"], {"encoding": "gb18030", "method": "heuristic",
                                        "confidence": round(min(0.95, 0.5 + common / 2), 2), "note": note}
    if "gb18030" in results and _cyrillic_share(results["gb18030"]) >= 0.9:
        # кирилицю, закодовану в GB18030 (китайська система з російськими/українськими назвами): байти cp1251 так не декодувалися б
        return results["gb18030"], {"encoding": "gb18030", "method": "heuristic", "confidence": 0.6,
                                    "note": _L("кодування визначено евристично як GB18030 (кирилиця); якщо текст спотворено — "
            "вкажіть кодування явно")}
    if "cp1251" in results and _cyrillic_share(results["cp1251"]) >= 0.7:
        return results["cp1251"], {"encoding": "cp1251", "method": "heuristic", "confidence": 0.8,
                                   "note": _L("кодування визначено евристично як Windows-1251; якщо текст спотворено — вкажіть "
            "кодування явно")}
    if "cp1252" in results:
        return results["cp1252"], {"encoding": "cp1252", "method": "heuristic", "confidence": 0.5,
                                   "note": _L("кодування визначено евристично як Windows-1252 (західноєвропейське); перевірте "
            "текст і за потреби вкажіть кодування явно")}
    return raw.decode("latin-1"), {"encoding": "latin-1", "method": "fallback", "confidence": 0.1,
                                   "note": _L("кодування не визначено (взято latin-1): текст може бути спотворений — вкажіть "
            "кодування явно")}


def _field_counts(text, delim, limit=200):
    counts = []
    try:
        for i, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=delim)):
            if row:
                counts.append(len(row))
            if len(counts) >= limit:
                break
    except csv.Error:
        return []
    return counts


def detect_delimiter(text):
    """-> (роздільник, впевненість 0..1). Рядки з одним полем (преамбула звіту) не заважають: оцінка = частка ВСІХ рядків,
    що мають найчастішу кількість полів (>1). Один стовпець (ніде немає роздільника) -> (',', 1.0)."""
    best, best_score, best_mode = ",", -1.0, 1
    for d in CANDIDATE_DELIMS:
        counts = _field_counts(text, d)
        multi = [c for c in counts if c > 1]
        if not multi:
            continue
        mode = max(set(multi), key=multi.count)
        score = multi.count(mode) / len(counts)
        if score > best_score + 1e-9 or (abs(score - best_score) < 1e-9 and mode > best_mode):
            best, best_score, best_mode = d, score, mode
    if best_score < 0:
        return ",", 1.0
    return best, round(best_score, 2)


def parse_text(text, delimiter="auto", sheet_name=""):
    """Текст -> (rows, info). rows — список списків (None для порожніх клітинок); info: delimiter, delimiter_confidence,
    notes (список попереджень)."""
    csv.field_size_limit(_FIELD_LIMIT)
    notes, flags = [], []
    lines = text.split("\n", 1)
    first = lines[0].strip()
    sep_hint = re.match(r"^sep=(.)$", first, re.IGNORECASE)
    if sep_hint:
        delimiter = sep_hint.group(1)
        text = lines[1] if len(lines) > 1 else ""
        flags.append("sep_line")
        notes.append(_L("перший рядок «sep=…» (службовий рядок Excel) пропущено; номери рядків зсунуто на 1 "
            "відносно Excel"))
    conf = 1.0
    if not delimiter or delimiter == "auto":
        delimiter, conf = detect_delimiter(text)
    elif delimiter in ("tab", "\\t"):
        delimiter = "\t"
    rows = []
    try:
        for r in csv.reader(io.StringIO(text, newline=""), delimiter=delimiter):
            rows.append([(s if (s := c.strip()) else None) for c in r])
    except csv.Error as exc:
        raise ImportError_(_L("помилка розбору CSV: {exc}", exc=exc)) from exc
    n_lines = text.count("\n") + 1
    if n_lines > 20 and len(rows) < 0.5 * n_lines:
        flags.append("quote_imbalance")
        notes.append(_L("рядків розібрано {p1} із {n_lines} фізичних: можливо, незакрита лапка — перевірте файл", p1=len(rows), n_lines=n_lines))
    return rows, {"delimiter": delimiter, "delimiter_confidence": conf, "notes": notes, "flags": flags}


def read_text_file(path, encoding="auto", delimiter="auto", max_rows=None):
    """Файл CSV/TSV/TXT -> RawTable-словник: rows, title, merged, meta."""
    with open(path, "rb") as fh:
        raw = fh.read()
    if not raw.strip():
        raise ImportError_(_L("файл порожній"))
    text, einfo = decode_bytes(raw, encoding)
    if delimiter == "auto" and path.lower().endswith((".tsv", ".tab")):
        delimiter = "\t"
    rows, pinfo = parse_text(text, delimiter)
    if max_rows is not None:
        rows = rows[:max_rows]
    notes = list(pinfo["notes"])
    if einfo.get("note"):
        notes.insert(0, einfo["note"])
    meta = {"format": "csv", "encoding": einfo["encoding"], "encoding_method": einfo["method"],
            "encoding_confidence": einfo["confidence"], "delimiter": pinfo["delimiter"],
            "delimiter_confidence": pinfo["delimiter_confidence"], "notes": notes, "flags": pinfo.get("flags", [])}
    return {"rows": rows, "title": _title(path), "merged": [], "meta": meta}


def _title(path):
    import os
    return os.path.splitext(os.path.basename(path))[0]
