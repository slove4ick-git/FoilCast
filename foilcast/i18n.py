"""Багатомовність FoilCast (uk / en / zh-CN): без Qt, без сторонніх залежностей — працює в engine, CLI і GUI.

ДВА шари текстів
  1. Терміни з ідентифікаторами (назви аркушів, стани партій, види оплат …): `foilcast/engine/terms.py`, каталоги
     `locales/<мова>.json`; рішення в коді ухвалюються за ідентифікаторами.
  2. Звичайні тексти (інтерфейс, повідомлення, підписи звіту): стиль gettext — у коді лишається ВИХІДНИЙ текст українською, функції
     `_L(...)` / `_U(...)` шукають його переклад у `locales/strings/<мова>.json` (ключ — сам вихідний текст). Немає перекладу —
     показується вихідний текст (ніколи не помилка і не порожній рядок).

        _L("Позицій у звіті: {n}", n=len(items))       # інші мови: "{n}" ЛИШАЮТЬСЯ в перекладі (перевіряє тест)
        _LN("plural.items", n)                           # множини за ідентифікатором: uk — 3 форми, en — 2, zh — 1

ДВІ НЕЗАЛЕЖНІ МОВИ
  * `report` — мова звіту, шаблонів, повідомлень engine (канал `_L`);
  * `ui` — мова інтерфейсу вікон (канал `_U`; потребує перезапуску вікна — тексти вікон створюються при побудові).
  Значення "auto" = мова системи (`FOILCAST_LANG` → Windows UI → LC_ALL/LANG), а якщо вона не підтримується — `en`.

ФОРМАТУВАННЯ за мовою: `fmt_number`, `fmt_money`, `fmt_percent`, `fmt_date`, `fmt_month_year`, `month_name` (див. нижче).
Дату всередині перекладу можна задати прямо в шаблоні: `{d:%Y-%m-%d}` — форматом керує перекладач."""
import json
import locale
import logging
import os
import re
import sys

log = logging.getLogger("foilcast")

LANGS = ("uk", "en", "zh-CN")
DEFAULT_LANG = "uk"                  # мова ВИХІДНИХ текстів у коді
FALLBACK_LANG = "en"                 # мова за замовчуванням, коли мова системи не підтримується
LANG_NAMES = {"uk": "Українська", "en": "English", "zh-CN": "中文（简体）"}
PSEUDO = "qps"                       # псевдолокаль для тестів (вмикається лише явно)
CHANNELS = ("report", "ui")
_LOCALES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "locales")
_ALIASES = {"zh": "zh-CN", "zh_cn": "zh-CN", "zh-cn": "zh-CN", "zh_hans": "zh-CN", "zh-hans": "zh-CN", "zh-sg": "zh-CN",
            "zh_sg": "zh-CN", "cn": "zh-CN", "ua": "uk", "uk-ua": "uk", "uk_ua": "uk", "ukr": "uk", "en-us": "en",
            "en_us": "en", "en-gb": "en", "en_gb": "en", "eng": "en"}

_state = {"report": None, "ui": None}
_cache = {}                          # {мова: {вихідний текст: переклад}}
_plurals = {}                        # {мова: {ідентифікатор: {форма: текст}}}
_warned = set()


# ------------------------------------------------------------------------------------------------ мови
def normalize_lang(code, allow_pseudo=False):
    """'zh', 'zh_CN', 'UK', 'ua', 'en-US' … -> 'zh-CN' | 'uk' | 'en'. Невідомий код -> ValueError."""
    c = str(code or "").strip().lower().replace(" ", "")
    if allow_pseudo and c == PSEUDO:
        return PSEUDO
    c = _ALIASES.get(c, c).lower()
    for l in LANGS:
        if l.lower() == c:
            return l
    raise ValueError(f"unknown language '{code}' (supported: {', '.join(LANGS)})")


def _map_system_tag(tag):
    """Тег локалі ('uk_UA.UTF-8', 'zh-Hans-CN', 'en_US') -> підтримувана мова або None."""
    t = str(tag or "").strip().lower().replace("_", "-").split(".")[0].split("@")[0]
    if not t or t in ("c", "posix"):
        return None
    base = t.split("-")[0]
    if base == "uk":
        return "uk"
    if base == "en":
        return "en"
    if base == "zh":
        # спрощена китайська; традиційна (TW/HK/MO, Hant) не підтримується -> en
        return None if any(x in t for x in ("tw", "hk", "mo", "hant")) else "zh-CN"
    return None


def detect_system_language():
    """-> (мова, звідки). Порядок: FOILCAST_LANG → мова інтерфейсу Windows → LC_ALL/LC_MESSAGES/LANG → locale → en."""
    env = os.environ.get("FOILCAST_LANG", "").strip()
    if env and env.lower() != "auto":
        try:
            return normalize_lang(env), "FOILCAST_LANG"
        except ValueError:
            log.warning("FOILCAST_LANG='%s' не підтримується; ігнорується", env)
    if sys.platform == "win32":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(85)
            if ctypes.windll.kernel32.GetUserDefaultLocaleName(buf, 85):
                m = _map_system_tag(buf.value)
                if m:
                    return m, "Windows"
        except Exception:                                       # noqa: BLE001
            pass
    for var in ("LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"):
        v = os.environ.get(var, "")
        for part in v.split(":"):
            m = _map_system_tag(part)
            if m:
                return m, var
    try:
        m = _map_system_tag((locale.getlocale()[0] or ""))
        if m:
            return m, "locale"
    except Exception:                                           # noqa: BLE001
        pass
    return FALLBACK_LANG, "default"


def resolve(spec, allow_pseudo=False):
    """'auto' / '' / None -> мова системи; інакше нормалізований код."""
    if spec in (None, "", "auto"):
        return detect_system_language()[0]
    return normalize_lang(spec, allow_pseudo)


def set_language(spec, channel="both", allow_pseudo=None):
    """Задає мову каналу (report | ui | both). -> застосована мова."""
    if allow_pseudo is None:
        allow_pseudo = bool(os.environ.get("FOILCAST_PSEUDO"))
    lang = resolve(spec, allow_pseudo)
    for ch in (CHANNELS if channel == "both" else (channel,)):
        if ch not in CHANNELS:
            raise ValueError(f"unknown channel '{ch}'")
        _state[ch] = lang
    return lang


def get_language(channel="report"):
    if _state[channel] is None:
        _state[channel] = resolve("auto")
    return _state[channel]


def report_lang():
    return get_language("report")


def ui_lang():
    return get_language("ui")


# ------------------------------------------------------------------------------------------------ назви з профілю (токени @@ІМ'Я@@)
# Тексти в коді й каталогах не містять назв конкретних компаній чи систем: там стоять токени `@@INT_SUPPLIER@@`, `@@COMPANY@@`, `@@ERP@@` …
# Значення задає профіль (`business.names`) і підставляються під час запуску; без профілю — нейтральні назви нижче.
DEFAULT_NAMES = {
    "INT": "Intermediary", "INT_UP": "INTERMEDIARY", "INT_SUPPLIER": "Manufacturer", "INT_PAIR": "Company - Intermediary",
    "INT_MARKUP": "Intermediary markup", "INT_TOTAL": "Total payable to the intermediary", "INT_PAY_TOTAL": "Total we pay the intermediary",
    "COMPANY": "Company", "ERP": "ERP",
}
_NAMES = dict(DEFAULT_NAMES)
_TOKEN = re.compile(r"@@([A-Z][A-Z0-9_]*)@@")


def set_names(names=None):
    """Задає назви для токенів (`business.names` профілю); відсутні лишаються нейтральними. -> поточний словник."""
    _NAMES.clear()
    _NAMES.update(DEFAULT_NAMES)
    for k, v in (names or {}).items():
        if isinstance(k, str) and not k.startswith("_") and (isinstance(v, str) or (isinstance(v, dict) and v and all(
                isinstance(x, str) for x in v.values()))):
            _NAMES[k] = v                # рядок або словник «мова: назва» (uk / en / zh-CN)
    return dict(_NAMES)


def get_names(lang=None):
    """Поточні назви (плоский словник для мови; за замовчуванням — мови звіту)."""
    lg = lang or get_language("report")
    return {k: _name_value(v, lg) for k, v in _NAMES.items()}


def _name_value(v, lang):
    if isinstance(v, dict):
        return v.get(lang) or v.get(FALLBACK_LANG) or v.get(DEFAULT_LANG) or next(iter(v.values()))
    return v


def apply_names(text, lang=None):
    """Підставляє значення токенів `@@ІМ'Я@@` (мовою звіту, якщо назва задана словником); невідомий токен лишається як є."""
    if not isinstance(text, str) or "@@" not in text:
        return text
    lg = lang or get_language("report")
    if lg == PSEUDO:
        lg = FALLBACK_LANG
    return _TOKEN.sub(lambda m: _name_value(_NAMES[m.group(1)], lg) if m.group(1) in _NAMES else m.group(0), text)


def apply_names_workbook(wb):
    """Підстановка назв у ВСІХ текстових клітинках книги openpyxl (страховка для тексту, записаного поза `_L`). -> кількість замін."""
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and "@@" in v and not v.startswith("="):
                    c.value = apply_names(v)
                    n += 1
                elif isinstance(v, str) and "@@" in v:             # формула: назви в рядкових літералах
                    c.value = apply_names(v)
                    n += 1
                if c.comment is not None and "@@" in (c.comment.text or ""):
                    c.comment.text = apply_names(c.comment.text)
    return n


def name_variants(text):
    """Усі варіанти тексту з токенами для всіх мов (для розпізнавання заголовків у звітах, створених іншою мовою)."""
    out = []
    for lg in LANGS:
        v = apply_names(text, lg)
        if v not in out:
            out.append(v)
    return out


def tokens_of(text):
    return sorted(_TOKEN.findall(text or ""))


# ------------------------------------------------------------------------------------------------ каталоги
def _file(lang):
    return os.path.join(_LOCALES, "strings", lang.replace("-", "_") + ".json")


def catalog(lang):
    """{вихідний текст: переклад} для мови (порожні переклади пропущено). uk -> {} (джерело = ключ)."""
    lang = normalize_lang(lang, True)
    if lang in (DEFAULT_LANG, PSEUDO):
        return {}
    if lang not in _cache:
        data = {}
        try:
            with open(_file(lang), "r", encoding="utf-8-sig") as fh:
                data = json.load(fh)
        except FileNotFoundError:
            pass
        except (OSError, ValueError) as exc:
            log.warning("каталог %s не прочитано: %s", lang, exc)
        _cache[lang] = {k: v for k, v in data.items() if isinstance(v, str) and v.strip() and not k.startswith("_")}
    return _cache[lang]


def reload_catalogs():
    _cache.clear()
    _plurals.clear()


def plural_catalog(lang):
    """{ідентифікатор: {форма: текст}} з locales/plurals/<мова>.json."""
    lang = normalize_lang(lang)
    if lang not in _plurals:
        p = os.path.join(_LOCALES, "plurals", lang.replace("-", "_") + ".json")
        try:
            with open(p, "r", encoding="utf-8-sig") as fh:
                _plurals[lang] = {k: v for k, v in json.load(fh).items() if not k.startswith("_")}
        except (OSError, ValueError):
            _plurals[lang] = {}
    return _plurals[lang]


# ------------------------------------------------------------------------------------------------ переклад
_WS = re.compile(r"^(\s*)(.*?)(\s*)$", re.S)


def _keep_space(src, text):
    """Початкові/кінцеві пробіли й переноси перекладу — як у вихідного тексту (перекладачі їх часто гублять)."""
    a, _, b = _WS.match(src).groups()
    c = _WS.match(text).group(2)
    return a + c + b


def _pseudo(text):
    """Псевдолокаль: «⟦…⟧» + подовження ≈ 35 % (для перевірки «зашитого» тексту й розмірів вікон); поля {…} не чіпаються."""
    parts = re.split(r"(\{[^{}]*\})", text)
    body = "".join(p if p.startswith("{") and p.endswith("}") else p.replace("а", "ä").replace("e", "ë") for p in parts)
    return "⟦" + body + "·" * max(1, len(re.sub(r"\{[^{}]*\}", "", text)) // 3) + "⟧"


def translate_raw(msgid, lang):
    """Переклад без підстановки назв (токени `@@…@@` лишаються) і полів."""
    if lang == DEFAULT_LANG:
        return msgid
    if lang == PSEUDO:
        return _pseudo(msgid)
    t = catalog(lang).get(msgid)
    return msgid if t is None else _keep_space(msgid, t)


def translate(msgid, lang):
    """Переклад вихідного тексту `msgid` мовою `lang` + підстановка назв з профілю (без підстановки полів)."""
    return apply_names(translate_raw(msgid, lang))


def _tidy(out, msgid, params):
    """Порожнє значення поля (напр. вимкнений суфікс посередника) не лишає зайвих пробілів / розділювачів."""
    if not any(v == "" for v in params.values()):
        return out
    out = re.sub(r"[ \t]{2,}", " ", out)
    out = re.sub(r" +([,.;:)])", r"\1", out)
    out = re.sub(r"\( *\)", "", out)
    if not msgid[:1].isspace():
        out = out.lstrip(" ")
    if not msgid[-1:].isspace():
        out = out.rstrip(" ")
    return out


def _format(text, params, msgid, lang):
    try:
        return _tidy(text.format(**params), msgid, params)
    except (KeyError, IndexError, ValueError, AttributeError) as exc:
        key = (lang, msgid)
        if key not in _warned:
            _warned.add(key)
            log.warning("i18n: переклад [%s] не відповідає полям %s: %s — показано вихідний текст", lang, sorted(params), exc)
        try:
            return msgid.format(**params)
        except Exception:                                        # noqa: BLE001
            return msgid


def _tr(msgid, channel, params, /):
    lang = get_language(channel)
    text = translate_raw(msgid, lang)
    return apply_names(_format(text, params, msgid, lang) if params else text)      # назви — і в значеннях полів (SUP_SUFFIX …)


def _L(msgid, /, **params):
    """Текст звіту / повідомлення engine мовою ЗВІТУ."""
    return _tr(msgid, "report", params)


def _U(msgid, /, **params):
    """Текст інтерфейсу мовою ІНТЕРФЕЙСУ."""
    return _tr(msgid, "ui", params)


def src(msgid, /, **params):
    """Позначка «цей текст потрібно перекласти пізніше» без перекладу зараз (для констант рівня модуля); повертає вихідний текст."""
    return msgid.format(**params) if params else msgid


def t_lang(msgid, lang, /, **params):
    """Переклад явно вказаною мовою (шаблони, експорт, тести)."""
    lang = normalize_lang(lang, True)
    text = translate_raw(msgid, lang)
    return apply_names(_format(text, params, msgid, lang) if params else text)


# ------------------------------------------------------------------------------------------------ множини
# ------------------------------------------------------------------------------------------------ публічне API (план фази 5, п. 1)
def tr(key, /, **params):
    """Переклад мовою ЗВІТУ: `key` — український вихідний текст (msgid) або ключ терміна; іменовані параметри `{name}`.
    Те саме, що `_L` (коротке ім'я для коду engine). Не Qt `tr`: працює без PySide6."""
    return _tr(key, "report", params)


def tr_ui(key, /, **params):
    """Переклад мовою ІНТЕРФЕЙСУ (вікна, діалоги). Те саме, що `_U`."""
    return _tr(key, "ui", params)


def tr_n(key, n, /, **params):
    """Множина мовою звіту: `key` — ключ каталогу plurals (uk — 3 форми, en — 2, zh — 1); `{n}` підставляється."""
    return _LN(key, n, **params)


def tr_ui_n(key, n, /, **params):
    """Множина мовою інтерфейсу."""
    return _UN(key, n, **params)


def plural_form(n, lang):
    """Категорія множини CLDR: uk — one/few/many/other; en — one/other; zh-CN — other."""
    lang = normalize_lang(lang, True)
    if lang == "zh-CN":
        return "other"
    try:
        f = float(n)
    except (TypeError, ValueError):
        return "other"
    if f != int(f):
        return "other"
    i = abs(int(f))
    if lang == "en" or lang == PSEUDO:
        return "one" if i == 1 else "other"
    m10, m100 = i % 10, i % 100
    if m10 == 1 and m100 != 11:
        return "one"
    if 2 <= m10 <= 4 and not 12 <= m100 <= 14:
        return "few"
    return "many"


def _tn_lang(key, n, lang, params):
    forms = plural_catalog(lang if lang != PSEUDO else "en").get(key) or plural_catalog(DEFAULT_LANG).get(key) or {}
    cat = plural_form(n, lang)
    text = forms.get(cat) or forms.get("other") or forms.get("many") or forms.get("one") or key
    params = dict(params)
    params.setdefault("n", fmt_number(n, 0 if float(n) == int(float(n)) else 2, lang) if isinstance(n, (int, float)) else n)
    if lang == PSEUDO:
        text = _pseudo(text)
    return _format(text, params, key, lang)


def _LN(key, n, /, **params):
    """Форма множини за ідентифікатором (мова звіту): `_LN("plural.items", 5)` -> «5 позицій» / «5 items» / «5 个物料»."""
    return _tn_lang(key, n, get_language("report"), params)


def _UN(key, n, /, **params):
    return _tn_lang(key, n, get_language("ui"), params)


def tn_lang(key, n, lang, /, **params):
    return _tn_lang(key, n, normalize_lang(lang, True), params)


# ------------------------------------------------------------------------------------------------ формати за мовою
MONTHS = {
    "uk": ("Січень", "Лютий", "Березень", "Квітень", "Травень", "Червень", "Липень", "Серпень", "Вересень", "Жовтень", "Листопад",
           "Грудень"),
    "en": ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"),
    "zh-CN": tuple(f"{i}月" for i in range(1, 13)),
}
MONTHS_GEN = {   # родовий відмінок для «5 грудня 2026»
    "uk": ("січня", "лютого", "березня", "квітня", "травня", "червня", "липня", "серпня", "вересня", "жовтня", "листопада", "грудня"),
}
CUR_SYMBOL = {"USD": "$", "EUR": "€", "UAH": "₴", "CNY": "¥", "GBP": "£", "PLN": "zł"}
_NBSP = "\u00a0"


def _lg(lang):
    return normalize_lang(lang, True) if lang else get_language("report")


def month_name(m, lang=None):
    lg = _lg(lang)
    return MONTHS["en" if lg == PSEUDO else lg][int(m) - 1]


def fmt_month_year(y, m, lang=None):
    """uk «Січень 2026»; en «January 2026»; zh «2026年1月»."""
    lg = _lg(lang)
    if lg == "zh-CN":
        return f"{int(y)}年{int(m)}月"
    return f"{month_name(m, lg)} {int(y)}"


def month_label(names, y, m, lang=None):
    """Підпис місяця для колонок і заголовків: uk/en — «<назва> <рік>» (назви з налаштувань, уже локалізовані); zh-CN — «2026年1月»."""
    lg = _lg(lang) if lang else get_language("report")
    if lg == "zh-CN":
        return f"{int(y)}年{int(m)}月"
    try:
        return f"{names[int(m) - 1]} {int(y)}"
    except (IndexError, TypeError):
        return f"{month_name(m, lg)} {int(y)}"


def fmt_number(x, decimals=0, lang=None):
    """uk: «1 234,50» (нерозривний пробіл); en / zh-CN: «1,234.50». None -> ''."""
    if x is None:
        return ""
    lg = _lg(lang)
    s = f"{float(x):,.{int(decimals)}f}"
    if lg == "uk":
        return s.replace(",", "\0").replace(".", ",").replace("\0", _NBSP)
    return s


def list_sep(channel="report"):
    """Роздільник елементів переліку в одному реченні: uk / en — «, », zh-CN — «，»."""
    return "，" if get_language(channel) == "zh-CN" else ", "


def thousands_sep(channel="report"):
    """Пара для `.replace(*thousands_sep())`: uk — розділювач розрядів «,» -> пробіл (як було), en / zh-CN — без змін."""
    return (",", " ") if get_language(channel) == "uk" else (",", ",")


def fmt_percent(x, decimals=0, lang=None):
    if x is None:
        return ""
    return fmt_number(x, decimals, lang) + ("" if _lg(lang) == "zh-CN" else _NBSP if _lg(lang) == "uk" else "") + "%"


def fmt_money(x, currency="USD", decimals=2, lang=None):
    """uk: «1 234,50 $»; en: «$1,234.50»; zh-CN: «$1,234.50» (символ перед сумою)."""
    if x is None:
        return ""
    lg = _lg(lang)
    sym = CUR_SYMBOL.get(str(currency).upper(), str(currency).upper())
    body = fmt_number(x, decimals, lg)
    if lg == "uk":
        return f"{body}{_NBSP}{sym}"
    return f"{'-' if body.startswith('-') else ''}{sym}{body.lstrip('-')}"


def fmt_date(d, lang=None, style="short"):
    """short: uk 05.12.2026; en 2026-12-05; zh 2026年12月5日. long: uk «5 грудня 2026»; en «5 December 2026»; zh як short.
    d — date / datetime; None -> ''."""
    if d is None:
        return ""
    lg = _lg(lang)
    if lg == "zh-CN":
        return f"{d.year}年{d.month}月{d.day}日"
    if style == "long":
        if lg == "uk":
            return f"{d.day} {MONTHS_GEN['uk'][d.month - 1]} {d.year}"
        return f"{d.day} {MONTHS['en'][d.month - 1]} {d.year}"
    return f"{d.day:02d}.{d.month:02d}.{d.year}" if lg == "uk" else f"{d.year}-{d.month:02d}-{d.day:02d}"


def xl_date(lang=None):
    """Формат дати для клітинок Excel: uk — DD.MM.YYYY; en / zh-CN — YYYY-MM-DD (однозначний, не залежить від регіональних налаштувань)."""
    return "DD.MM.YYYY" if _lg(lang) == "uk" else "YYYY-MM-DD"


def xl_datetime(lang=None):
    return xl_date(lang) + " HH:MM"


def strf_date(lang=None, with_year=True):
    """Шаблон strftime для дати: uk «%d.%m.%Y», en / zh-CN «%Y-%m-%d»; без року — «%d.%m» / «%m-%d»."""
    if _lg(lang) == "uk":
        return "%d.%m.%Y" if with_year else "%d.%m"
    return "%Y-%m-%d" if with_year else "%m-%d"


def fmt_datetime(d, lang=None):
    return f"{fmt_date(d, lang)} {d.hour:02d}:{d.minute:02d}" if d is not None else ""


def fmt_qty(x, unit="kg", decimals=0, lang=None):
    lg = _lg(lang)
    u = {"kg": {"uk": "кг", "en": "kg", "zh-CN": "公斤"}, "t": {"uk": "т", "en": "t", "zh-CN": "吨"}}.get(unit, {})
    return f"{fmt_number(x, decimals, lg)} {u.get('en' if lg == PSEUDO else lg, unit)}".strip()


# ------------------------------------------------------------------------------------------------ налаштування (відображувані тексти)
SKIP_LOCALIZE_KEYS = frozenset({"sources", "unit_kg", "group_root", "group_separator", "thickness_regex", "width_regex",
                                  "exceptions_sheet", "exceptions_file"})


def unapply_names(text):
    """Зворотна підстановка: значення багатомовних назв (будь-якою мовою) → токени `@@ІМ'Я@@`. Потрібна, щоб текст, збережений
    у settings.json однією мовою (напр. «Acme - виробник»), не лишався неперекладеним у звіті іншою мовою."""
    if not isinstance(text, str) or not text:
        return text
    pairs = []
    for k, v in _NAMES.items():
        if isinstance(v, dict):
            pairs += [(str(x), k) for x in v.values() if x]
    for val, k in sorted(pairs, key=lambda p: -len(p[0])):
        if val in text:
            text = text.replace(val, "@@%s@@" % k)
    return text


def localize_tree(obj, lang=None, _skip=True):
    """Повертає копію дерева налаштувань, у якій РЯДКИ, що збігаються з вихідним текстом каталогу, замінено перекладом, а токени назв
    (`@@INT_SUPPLIER@@` …) — значеннями з профілю. Користувацькі значення (відмінні від типових) не чіпаються автоматично; заголовки
    вхідних файлів (`sources`) і службові ключі пропускаються. Для uk — лише підстановка назв."""
    lg = _lg(lang)
    cat = catalog(lg) if lg not in (DEFAULT_LANG, PSEUDO) else None

    def walk(o, top):
        if isinstance(o, dict):
            return {k: (v if (top and k in SKIP_LOCALIZE_KEYS) else walk(v, False)) for k, v in o.items()}
        if isinstance(o, list):
            return [walk(x, False) for x in o]
        if isinstance(o, str) and o:
            o = unapply_names(o)
            if lg == PSEUDO:
                return apply_names(_pseudo(o), lg) if re.search("[А-Яа-яІіЇїЄєҐґ]", o) else apply_names(o, lg)
            if cat is None:
                return apply_names(o, lg)
            t = cat.get(o)
            return apply_names(o if t is None else _keep_space(o, t), lg)
        return o
    return walk(obj, _skip)


def sources_labels(sources, lang=None):
    """Підписи джерел (`sources.<id>.label`) — відображувані тексти, на відміну від заголовків колонок вхідних файлів."""
    lg = _lg(lang)
    if lg == DEFAULT_LANG:
        return sources
    for cfg in sources.values():
        if isinstance(cfg, dict) and isinstance(cfg.get("label"), str):
            cfg["label"] = translate(cfg["label"], lg)
    return sources


# ------------------------------------------------------------------------------------------------ ліниві константи рівня модуля
class _LazyBase:
    __slots__ = ("_data", "_channel")

    def __init__(self, data, channel="report"):
        self._data, self._channel = data, channel

    def _conv(self, v):
        if isinstance(v, str):
            return translate(v, get_language(self._channel))
        if isinstance(v, (dict, list, tuple)):
            if not lazy_texts(v):               # без українського тексту (шляхи параметрів, ключі, числа) — як є: лишається придатним ключем
                return v
            return lazy(v, self._channel)
        return v


class LazyDict(_LazyBase):
    """Словник констант із вихідними українськими текстами: значення перекладаються ПРИ ДОСТУПІ мовою каналу (мова може змінитися
    після імпорту модуля). Підтримує __getitem__, get, in, ключі, значення, елементи, len, повторювані проходи."""
    __slots__ = ()

    def __getitem__(self, k):
        return self._conv(self._data[k])

    def get(self, k, default=None):
        return self._conv(self._data[k]) if k in self._data else default

    def __contains__(self, k):
        return k in self._data

    def __iter__(self):
        return iter(self._data)

    def __len__(self):
        return len(self._data)

    def keys(self):
        return self._data.keys()

    def values(self):
        return [self._conv(v) for v in self._data.values()]

    def items(self):
        return [(k, self._conv(v)) for k, v in self._data.items()]

    def __repr__(self):
        return f"LazyDict({self._data!r})"


class LazySeq(_LazyBase):
    """Послідовність (список / кортеж) констант: елементи-рядки перекладаються при доступі; вкладені кортежі — теж."""
    __slots__ = ()

    def __getitem__(self, i):
        v = self._data[i]
        if isinstance(i, slice):
            return [self._conv(x) for x in v]
        return self._conv(v)

    def __len__(self):
        return len(self._data)

    def __iter__(self):
        return (self._conv(x) for x in self._data)

    def __contains__(self, x):
        return any(self._conv(v) == x or v == x for v in self._data)

    def __repr__(self):
        return f"LazySeq({self._data!r})"


def lazy(data, channel="report"):
    """Обгортка для констант рівня модуля, що містять тексти: `X = lazy({...})` / `lazy((...))`. Вихідні тексти потрапляють у
    каталог через tools/i18n_extract.py."""
    if isinstance(data, dict):
        return LazyDict(data, channel)
    if isinstance(data, (list, tuple)):
        return LazySeq(data, channel)
    raise TypeError("lazy() очікує dict / list / tuple")


def lazy_texts(data):
    """Усі рядки з кирилицею у структурі (для витягання в каталог)."""
    out = []
    cy = re.compile("[А-Яа-яІіЇїЄєҐґ]")

    def walk(o):
        if isinstance(o, str):
            if cy.search(o):
                out.append(o)
        elif isinstance(o, dict):
            for v in o.values():
                walk(v)
        elif isinstance(o, (list, tuple)):
            for v in o:
                walk(v)
    walk(data)
    return out
