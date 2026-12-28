"""Нормалізація значень (SSOT, фаза 3): текст, числа, дати, коди, одиниці. Без залежностей від engine і GUI.

Принципи:
  * нічого не «виправляється» мовчки: двозначне значення розпізнається за явним правилом (типове з профілю) і
    ПОЗНАЧАЄТЬСЯ (`ambiguous`), нерозпізнане лишається нерозпізнаним (`ok=False`), а не нулем;
  * коди — завжди ТЕКСТ (початкові нулі зберігаються); у число код ніколи не перетворюється;
  * сумнівні випадки (код у науковому записі, «12345.0», невідома одиниця) повертаються як ознаки для звіту.

Числа: розділювач розрядів — пробіл / нерозривний пробіл / апостроф / кома / крапка; десятковий — кома або крапка
(`decimal=","|"."|"auto"`); повноширинні цифри й знаки китайських/японських систем (１２３，４５６．７８) зводяться до ASCII;
дужки й кінцевий мінус — від'ємне; «$ € £ ₴ ₽ ¥ %» на краях ігноруються. Слова й одиниці в числі НЕ допускаються.
Дати: ISO, ДД.ММ.РРРР, ММ/ДД/РРРР (за вказівкою), РРРР年М月Д日, «25 Dec 2026», «25 грудня 2026», РРРРММДД,
серійні числа Excel (лише на вимогу `allow_serial`). Часовий пояс відкидається (час лишається як є).
"""
import datetime as dt
import re
from collections import Counter, namedtuple

# ------------------------------------------------------------------------------------------------ текст
_SPACES = " \xa0\u2007\u2009\u200a\u202f\u3000"           # пробіл, nbsp, figure/thin/hair/narrow nbsp, ідеографічний
_ZERO_WIDTH = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff"), None)
_SYMBOLS = "$€£¥￥₴₽"


def fullwidth_to_ascii(s):
    """Повноширинні ASCII-символи (FF01–FF5E), ідеографічний пробіл і мінус U+2212 -> звичайні; решта тексту без змін."""
    if s.isascii():
        return s
    out = []
    for ch in s:
        o = ord(ch)
        if 0xFF01 <= o <= 0xFF5E:
            out.append(chr(o - 0xFEE0))
        elif o == 0x3000:
            out.append(" ")
        elif o == 0x2212:                    # знак мінус
            out.append("-")
        else:
            out.append(ch)
    return "".join(out)


def unwrap_text_formula(s):
    """Excel/ERP-прийом «текстом із формули»: ="00123" (так зберігають початкові нулі в CSV) -> 00123. Інше без змін."""
    if len(s) >= 4 and s[0] == "=" and s[1] == '"' and s[-1] == '"':
        inner = s[2:-1]
        if '"' not in inner.replace('""', ""):
            return inner.replace('""', '"')
    return s


def clean_text(v):
    """Для порівняння/розбору: str, без нульової ширини й BOM, повноширинні -> ASCII, пробіли зведено, краї обрізано;
    обгортка ="…" (текст із формули) знімається."""
    if v is None:
        return ""
    s = v if isinstance(v, str) else str(v)
    if s.isascii():                          # швидкий шлях (типові числа й дати)
        s = " ".join(s.split())
    else:
        s = s.translate(_ZERO_WIDTH)
        s = fullwidth_to_ascii(s)
        s = s.replace("\xa0", " ").replace("\u202f", " ")
        s = " ".join(s.split())
    if s[:2] == '="':
        s = unwrap_text_formula(s).strip()
    return s


# ------------------------------------------------------------------------------------------------ числа
NumberResult = namedtuple("NumberResult", "value ok ambiguous decimal conflict")
# value: int|float|None; ok: False — не число; ambiguous: значення могло б читатися інакше (1,234);
# decimal: яким роздільником записано дробову частину ('.' | ',' | None); conflict: суперечить заданому стилю колонки


def _r(value, ok=True, ambiguous=False, decimal=None, conflict=False):
    return NumberResult(value, ok, ambiguous, decimal, conflict)


_NUM_BODY = re.compile(r"^[0-9][0-9 ,.'’]*$")
_RX_INT = re.compile(r"^(-?)(\d{1,17})$", re.ASCII)
_RX_SIMPLE_DEC = re.compile(r"^(-?)(\d+)([.,])(\d+)$", re.ASCII)
_RX_EXP = re.compile(r"^(.*?)[eE]([+-]?\d{1,3})$", re.ASCII)
_RX_MANT = re.compile(r"^\d+(?:[.,]\d+)?$", re.ASCII)
_RX_GROUPED_SPACE = re.compile(r"^(\d{1,3}(?:[ '’]\d{3})+)(?:([.,])(\d+))?$", re.ASCII)
_RX_HAS_GROUP_SPACE = re.compile(r"[ '’]")
_RX_LOOKS_THOUSANDS_LEFT = re.compile(r"^[1-9]\d{0,2}$", re.ASCII)
_THOUSANDS = {ch: re.compile(rf"^\d{{1,3}}(?:{re.escape(ch)}\d{{3}})+$", re.ASCII) for ch in (".", ",")}
_SYM_RX = {}
for _cur in (False, True):
    for _pct in (False, True):
        _chars = (_SYMBOLS if _cur else "") + ("%" if _pct else "")
        _SYM_RX[(_cur, _pct)] = (
            re.compile(rf"\s*[{re.escape(_chars)}]$") if _chars else None,
            re.compile(rf"^[{re.escape(_SYMBOLS)}]\s*") if _cur else None)


def _strip_sign(s):
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    if s.startswith("-"):
        neg, s = not neg, s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()
    if s.endswith("-"):
        neg, s = not neg, s[:-1].strip()
    return neg, s


def parse_number_text(text, decimal="auto", default_decimal=",", allow=("currency", "percent")):
    """Рядок -> NumberResult. decimal: ',' | '.' | 'auto'. У режимі auto двозначне «1,234» читається за default_decimal
    і позначається ambiguous=True. allow: які знаки на краях допустимі: 'currency' ($ € £ ¥ ₴ ₽), 'percent' (%);
    для кількостей і лічильників передавайте allow=() — «12%» там не число."""
    s = clean_text(text)
    if s == "":
        return _r(None)
    # --- швидкі шляхи: прості цілі й прості десяткові (без розрядів, знаків, символів)
    m = _RX_INT.match(s)
    if m:
        v = int(m.group(2))
        return _r(-v if m.group(1) else v)
    m = _RX_SIMPLE_DEC.match(s)
    if m:
        left, ch, right = m.group(2), m.group(3), m.group(4)
        if not (_RX_LOOKS_THOUSANDS_LEFT.match(left) and len(right) == 3):          # однозначно десяткове
            conflict = decimal in (",", ".") and ch != decimal
            f = float(left + "." + right)
            return _r(-f if m.group(1) else f, True, False, ch, conflict)
    cur, pct = "currency" in allow, "percent" in allow
    end_rx, lead_rx = _SYM_RX[(cur, pct)]
    if end_rx is not None:
        s = end_rx.sub("", s).strip()
    if lead_rx is not None:
        s = lead_rx.sub("", s).strip()
    neg, s = _strip_sign(s)
    if lead_rx is not None:
        s = lead_rx.sub("", s).strip()
    if not s or not s[0].isdigit() and not s[0] in ".,":
        return _r(None, ok=False)
    exp = ""
    m = _RX_EXP.match(s)
    if m and _RX_MANT.match(m.group(1)):
        s, exp = m.group(1), "e" + m.group(2)
    if s[0] in ".,":                              # «.5» / «,5»
        s = "0" + s
    if not _NUM_BODY.match(s):
        return _r(None, ok=False)
    if s[-1] in "'’ ":
        return _r(None, ok=False)
    if s[-1] in ".,":                              # «5.» / «5,» — число з порожньою дробовою частиною (як у float("5."))
        core = s[:-1]
        if core.isdigit():
            return _r(float(core), True, False, s[-1])
        return _r(None, ok=False)
    # --- пробіли / апострофи: лише розряди (1 234 567[,89])
    if _RX_HAS_GROUP_SPACE.search(s):
        mm = _RX_GROUPED_SPACE.match(s)
        if not mm:
            return _r(None, ok=False)
        digits = _RX_HAS_GROUP_SPACE.sub("", mm.group(1))
        if mm.group(2):
            frac_sep = mm.group(2)
            if decimal in (",", ".") and frac_sep != decimal:
                return _r(None, ok=False)
            return _fin(neg, digits, mm.group(3), exp, frac_sep, False, False)
        return _fin(neg, digits, None, exp, None, False, False)
    n_dot, n_com = s.count("."), s.count(",")
    if n_dot and n_com:                           # обидва: останній — десятковий, перший — розряди
        last = max(s.rfind("."), s.rfind(","))
        dec_ch, thou_ch = s[last], ("," if s[last] == "." else ".")
        left, right = s[:last], s[last + 1:]
        if thou_ch in right or dec_ch in left or not _THOUSANDS[thou_ch].match(left) or not right.isdigit():
            return _r(None, ok=False)
        conflict = decimal in (",", ".") and dec_ch != decimal
        return _fin(neg, left.replace(thou_ch, ""), right, exp, dec_ch, False, conflict)
    if not n_dot and not n_com:
        return _fin(neg, s, None, exp, None, False, False)
    ch = "." if n_dot else ","
    cnt = n_dot or n_com
    if cnt >= 2:                                  # 1,234,567 / 1.234.567 — розряди
        if not _THOUSANDS[ch].match(s):
            return _r(None, ok=False)
        conflict = decimal in (",", ".") and ch == decimal
        return _fin(neg, s.replace(ch, ""), None, exp, None, False, conflict)
    left, right = s.split(ch)
    if not right.isdigit() or (left and not left.isdigit()):
        return _r(None, ok=False)
    looks_thousands = bool(_RX_LOOKS_THOUSANDS_LEFT.match(left)) and len(right) == 3
    if decimal in (",", "."):
        if ch == decimal:
            return _fin(neg, left, right, exp, ch, False, False)
        if looks_thousands:                       # «1.234» при десятковій комі — розряди
            return _fin(neg, left + right, None, exp, None, False, False)
        return _fin(neg, left, right, exp, ch, False, True)          # суперечить стилю колонки
    if not looks_thousands:                       # auto: 1,5 / 12,34 / 0,123 / 1234,567 — однозначно десяткова
        return _fin(neg, left, right, exp, ch, False, False)
    if default_decimal == ch:                     # auto: 1,234 — двозначно
        return _fin(neg, left, right, exp, ch, True, False)
    return _fin(neg, left + right, None, exp, None, True, False)


def _fin(neg, int_part, frac, exp, dec_ch, ambiguous, conflict):
    txt = int_part + ("." + frac if frac else "") + exp
    try:
        f = float(txt)
    except ValueError:
        return _r(None, ok=False)
    if f != f or f in (float("inf"), float("-inf")):
        return _r(None, ok=False)
    if neg:
        f = -f
    is_int = (not frac) and f.is_integer()
    return _r(int(f) if is_int else f, True, ambiguous, dec_ch if frac else None, conflict)


def parse_number(v, decimal="auto", default_decimal=",", allow=("currency", "percent")):
    """Будь-яке значення клітинки -> NumberResult. bool — не число; int/float — як є (NaN/inf — не число)."""
    if v is None:
        return _r(None)
    if isinstance(v, bool):
        return _r(None, ok=False)
    if isinstance(v, int):
        return _r(v)
    if isinstance(v, float):
        if v != v or v in (float("inf"), float("-inf")):
            return _r(None, ok=False)
        return _r(v)
    return parse_number_text(v, decimal, default_decimal, allow)


ColumnStyle = namedtuple("ColumnStyle", "decimal source dot_evidence comma_evidence ambiguous conflicts")


def _decimal_evidence(s):
    """'.' / ',' — якщо рядок однозначно свідчить про десятковий роздільник; 'amb' — двозначно; None — без ознак."""
    a = parse_number_text(s, "auto", ",", allow=("currency", "percent"))
    if not a.ok:
        return None
    if a.decimal and not a.ambiguous:
        return a.decimal
    if a.ambiguous:
        return "amb"
    t = _RX_HAS_GROUP_SPACE.sub("", clean_text(s))   # без дробової частини: повторюваний роздільник = розряди
    if t.count(".") >= 2:
        return ","
    if t.count(",") >= 2:
        return "."
    return None


MAX_INFER_DISTINCT = 20000


def infer_number_style(values, default_decimal=","):
    """Стиль чисел колонки за ВСІМА текстовими значеннями (унікальними; не більш MAX_INFER_DISTINCT): десятковий роздільник
    за однозначними ознаками; без ознак — default_decimal (source='default'); суперечливі ознаки — більшість
    (source='majority', conflicts>0)."""
    ev = Counter()
    seen = set()
    for s in values:
        if not isinstance(s, str) or not s.strip() or s in seen:
            continue
        seen.add(s)
        e = _decimal_evidence(s)
        if e:
            ev[e] += 1
        if len(seen) >= MAX_INFER_DISTINCT:
            break
    dot, com, amb = ev.get(".", 0), ev.get(",", 0), ev.get("amb", 0)
    if dot and com:
        dec = "." if dot >= com else ","
        return ColumnStyle(dec, "majority", dot, com, amb, min(dot, com))
    if dot or com:
        return ColumnStyle("." if dot else ",", "evidence", dot, com, 0, 0)
    return ColumnStyle(default_decimal, "default", 0, 0, amb, 0)


# ------------------------------------------------------------------------------------------------ дати
DateResult = namedtuple("DateResult", "value ok ambiguous order")
# value: datetime|None; ambiguous: ДД/ММ vs ММ/ДД; order: який порядок застосовано ('DMY'|'MDY'|'YMD'|None)

_MONTHS = {}
for _i, _names in enumerate((
        ("jan", "january", "січ", "січня", "січень", "янв", "января", "январь"),
        ("feb", "february", "лют", "лютого", "лютий", "фев", "февраля", "февраль"),
        ("mar", "march", "бер", "березня", "березень", "мар", "марта", "март"),
        ("apr", "april", "кві", "квітня", "квітень", "апр", "апреля", "апрель"),
        ("may", "тра", "травня", "травень", "мая", "май"),
        ("jun", "june", "чер", "червня", "червень", "июн", "июня", "июнь"),
        ("jul", "july", "лип", "липня", "липень", "июл", "июля", "июль"),
        ("aug", "august", "сер", "серпня", "серпень", "авг", "августа", "август"),
        ("sep", "sept", "september", "вер", "вересня", "вересень", "сен", "сентября", "сентябрь"),
        ("oct", "october", "жов", "жовтня", "жовтень", "окт", "октября", "октябрь"),
        ("nov", "november", "лис", "листопада", "листопад", "ноя", "ноября", "ноябрь"),
        ("dec", "december", "гру", "грудня", "грудень", "дек", "декабря", "декабрь")), 1):
    for _n in _names:
        _MONTHS[_n] = _i

_TIME = r"(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2})(?:[.,]\d+)?)?\s*(?:Z|[+-]\d{2}:?\d{2})?)?"
_SUFFIX = r"\s*(?:р\.?|г\.?|року|года|year)?\s*$"
_RX_ISO = re.compile(rf"^(\d{{4}})[-/.](\d{{1,2}})[-/.](\d{{1,2}}){_TIME}$", re.ASCII)
_RX_CJK = re.compile(rf"^(\d{{4}})\s*年\s*(\d{{1,2}})\s*月\s*(\d{{1,2}})\s*[日号]?{_TIME}$", re.ASCII)
_RX_DMY_OR_MDY = re.compile(rf"^(\d{{1,2}})([-/.])(\d{{1,2}})\2(\d{{4}}|\d{{2}}){_TIME}$", re.ASCII)
_RX_COMPACT = re.compile(r"^(\d{4})(\d{2})(\d{2})$", re.ASCII)
_RX_NAME_DMY = re.compile(rf"^(\d{{1,2}})[ .\-]*([^\W\d_]+)\.?[ ,.\-]*(\d{{4}}){_SUFFIX}", re.UNICODE)
_RX_NAME_MDY = re.compile(rf"^([^\W\d_]+)\.?[ ]*(\d{{1,2}})(?:st|nd|rd|th)?[ ,.\-]*(\d{{4}}){_SUFFIX}", re.UNICODE)
_EXCEL_EPOCH = dt.datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000                # 1954-10-03 … 2118-11-01


def _mk(y, m, d, hh=None, mm=None, ss=None):
    try:
        return dt.datetime(int(y), int(m), int(d), int(hh or 0), int(mm or 0), int(ss or 0))
    except ValueError:
        return None


def _year(y):
    y = int(y)
    return y if len(str(y)) == 4 or y >= 100 else (2000 + y if y <= 68 else 1900 + y)


def parse_date_text(text, order="DMY", allow_serial=False):
    """Рядок -> DateResult. order: 'DMY' | 'MDY' (для ДД/ММ/РРРР); РРРР-ММ-ДД, 年月日 та назви місяців однозначні."""
    s = clean_text(text)
    if not s:
        return DateResult(None, True, False, None)
    m = _RX_ISO.match(s)
    if m:
        d = _mk(m[1], m[2], m[3], m[4], m[5], m[6])
        return DateResult(d, d is not None, False, "YMD")
    m = _RX_CJK.match(s)
    if m:
        d = _mk(m[1], m[2], m[3], m[4], m[5], m[6])
        return DateResult(d, d is not None, False, "YMD")
    m = _RX_DMY_OR_MDY.match(s)
    if m:
        a, sep, b, y = int(m[1]), m[2], int(m[3]), _year(m[4])
        first, second = (a, b) if order == "DMY" else (b, a)       # (день, місяць)
        d = _mk(y, second, first, m[5], m[6], m[7])
        # «ДД.ММ.РРРР» (крапка) — європейський запис без двозначності; «/» і «-» двозначні, коли обидва числа ≤ 12
        amb = bool(d is not None and sep != "." and a <= 12 and b <= 12 and a != b)
        if d is None:                                               # напр. 13/05 при MDY -> спробувати інший порядок
            alt = _mk(y, first, second, m[5], m[6], m[7])
            if alt is not None:
                return DateResult(alt, True, False, "MDY" if order == "DMY" else "DMY")
            return DateResult(None, False, False, None)
        return DateResult(d, True, amb, order)
    m = _RX_COMPACT.match(s)
    if m and 1900 <= int(m[1]) <= 2100:
        d = _mk(m[1], m[2], m[3])
        if d is not None:
            return DateResult(d, True, False, "YMD")
    m = _RX_NAME_DMY.match(s)
    if m and m[2].casefold().rstrip(".") in _MONTHS:
        d = _mk(m[3], _MONTHS[m[2].casefold().rstrip(".")], m[1])
        return DateResult(d, d is not None, False, "DMY")
    m = _RX_NAME_MDY.match(s)
    if m and m[1].casefold().rstrip(".") in _MONTHS:
        d = _mk(m[3], _MONTHS[m[1].casefold().rstrip(".")], m[2])
        return DateResult(d, d is not None, False, "MDY")
    if allow_serial and re.match(r"^\d+(?:[.,]\d+)?$", s):
        return parse_date(float(s.replace(",", ".")), order, True)
    return DateResult(None, False, False, None)


def parse_date(v, order="DMY", allow_serial=False):
    """Будь-яке значення клітинки -> DateResult. datetime/date — як є; число — лише як серійне/РРРРММДД при allow_serial."""
    if v is None:
        return DateResult(None, True, False, None)
    if isinstance(v, dt.datetime):
        return DateResult(v, True, False, None)
    if isinstance(v, dt.date):
        return DateResult(dt.datetime(v.year, v.month, v.day), True, False, None)
    if isinstance(v, bool):
        return DateResult(None, False, False, None)
    if isinstance(v, (int, float)):
        if not allow_serial:
            return DateResult(None, False, False, None)
        if isinstance(v, int) and 19000101 <= v <= 21001231:
            d = _mk(v // 10000, v // 100 % 100, v % 100)
            if d is not None:
                return DateResult(d, True, False, "YMD")
        if SERIAL_MIN <= v < SERIAL_MAX:
            return DateResult(_EXCEL_EPOCH + dt.timedelta(days=float(v)), True, False, None)
        return DateResult(None, False, False, None)
    return parse_date_text(v, order, allow_serial)


DateStyle = namedtuple("DateStyle", "order source dmy_evidence mdy_evidence ambiguous conflicts")


def infer_date_order(values, default="DMY"):
    """Порядок ДД/ММ або ММ/ДД колонки: перший компонент >12 -> DMY, другий >12 -> MDY; без ознак — default."""
    dmy = mdy = amb = 0
    for s in values:
        if not isinstance(s, str):
            continue
        m = _RX_DMY_OR_MDY.match(clean_text(s))
        if not m or m[2] == ".":                   # крапка = ДД.ММ.РРРР: не свідчення й не двозначність
            continue
        a, b = int(m[1]), int(m[3])
        if a > 12 and b <= 12:
            dmy += 1
        elif b > 12 and a <= 12:
            mdy += 1
        elif a <= 12 and b <= 12 and a != b:
            amb += 1
    if dmy and mdy:
        return DateStyle("DMY" if dmy >= mdy else "MDY", "majority", dmy, mdy, amb, min(dmy, mdy))
    if dmy or mdy:
        return DateStyle("DMY" if dmy else "MDY", "evidence", dmy, mdy, 0, 0)
    return DateStyle(default, "default", 0, 0, amb, 0)


# ------------------------------------------------------------------------------------------------ коди
CodeResult = namedtuple("CodeResult", "value float_artifact scientific changed")
_RX_FLOAT_ART = re.compile(r"^(\d+)\.0+$", re.ASCII)
_RX_SCI = re.compile(r"^\d(?:\.\d+)?[eE][+-]?\d+$", re.ASCII)


def parse_code(v):
    """Код -> текст. Початкові нулі зберігаються. Ознаки для звіту: float_artifact («12345.0» -> «12345»), scientific
    («1.23457E+14»: точність вже втрачено ЗОВНІШНЬОЮ програмою, повернути її неможливо)."""
    if v is None:
        return CodeResult("", False, False, False)
    if isinstance(v, bool):
        return CodeResult(str(v), False, False, False)
    if isinstance(v, int):
        return CodeResult(str(v), False, False, False)
    if isinstance(v, float):
        if v != v:
            return CodeResult("", False, False, False)
        return CodeResult(str(int(v)) if v.is_integer() else repr(v), False, False, False)
    s = clean_text(v)
    m = _RX_FLOAT_ART.match(s)
    if m:
        return CodeResult(m.group(1), True, False, True)
    if _RX_SCI.match(s):
        return CodeResult(s, False, True, False)
    return CodeResult(s, False, False, s != str(v))


# ------------------------------------------------------------------------------------------------ одиниці
class UnitTable:
    """Таблиця одиниць маси з профілю: {id: {"factor": до базової, "names": [...]}}, базова одиниця й її підпис.
    Невідома одиниця -> None (НЕ перетворюється; попередження робить виклик)."""

    def __init__(self, spec):
        spec = spec or {}
        self.base = spec.get("base", "kg")
        self.base_label = spec.get("base_label", "кг")
        self.empty_means_base = bool(spec.get("empty_means_base", True))
        self.units = {}
        self._by_name = {}
        for uid, d in (spec.get("units") or {}).items():
            self.units[uid] = float(d.get("factor", 1))
            for n in d.get("names", []):
                self._by_name[self._key(n)] = uid

    @staticmethod
    def _key(s):
        return clean_text(s).casefold().rstrip(".")

    def lookup(self, text):
        """Підпис одиниці -> (id|None, множник|None). Порожньо -> базова (якщо дозволено)."""
        k = self._key(text)
        if not k:
            return (self.base, 1.0) if self.empty_means_base else (None, None)
        uid = self._by_name.get(k)
        return (uid, self.units[uid]) if uid else (None, None)

    def factor_to_base(self, text):
        return self.lookup(text)[1]

    def is_base(self, text):
        uid, f = self.lookup(text)
        return uid is not None and f == 1.0

    def convertible(self, uid):
        return uid in self.units
