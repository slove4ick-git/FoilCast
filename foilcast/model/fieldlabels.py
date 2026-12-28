"""Назви й описи полів канонічної моделі трьома мовами (uk / en / zh-CN) для шаблонів, майстра імпорту й вводу даних.

Каталоги: foilcast/locales/fields/<мова>.json (ключі однакові в усіх мовах — перевіряє тест). Розпізнавання заголовків працює
за ВСІМА мовами одразу (нейтральний профіль містить усі підписи як аліаси), тому користувач може писати колонки будь-якою з них.
Китайські назви — ЧЕРНЕТКА: потребують перевірки носієм мови."""
import json
import os
from foilcast.i18n import _L

_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "locales", "fields")
LANGS = ("uk", "en", "zh-CN")
DEFAULT_LANG = "en"
_CAT = {}
_ALIASES = {"zh": "zh-CN", "zh_cn": "zh-CN", "zh-cn": "zh-CN", "zh_hans": "zh-CN", "zh-hans": "zh-CN", "cn": "zh-CN",
            "ua": "uk", "uk-ua": "uk", "ukr": "uk", "en-us": "en", "en-gb": "en", "eng": "en"}


def normalize_lang(code):
    """'zh', 'zh_CN', 'UK', 'ua' … -> 'zh-CN' | 'uk' | 'en'. Невідомий код -> ValueError."""
    c = str(code or "").strip().lower().replace(" ", "")
    c = _ALIASES.get(c, c).lower()
    if c == "qps":                           # псевдолокаль (лише тести): назви полів беруться англійські
        return "en"
    for l in LANGS:
        if l.lower() == c:
            return l
    raise ValueError(_L("невідома мова «{code}» (є: {p1})", code=code, p1=', '.join(LANGS)))


def _load():
    if _CAT:
        return
    for lang in LANGS:
        p = os.path.join(_DIR, lang.replace("-", "_") + ".json")
        with open(p, "r", encoding="utf-8-sig") as fh:
            _CAT[lang] = {k: v for k, v in json.load(fh).items() if not k.startswith("_")}


def catalog(lang):
    _load()
    return _CAT[normalize_lang(lang)]


def _get(lang, key, default=""):
    _load()
    lang = normalize_lang(lang)
    return _CAT[lang].get(key, _CAT[DEFAULT_LANG].get(key, default))


def label(entity, field, lang):
    return _get(lang, f"label.{entity}.{field}", field)


def desc(entity, field, lang):
    return _get(lang, f"desc.{entity}.{field}", "")


def entity_title(entity, lang):
    return _get(lang, f"entity.{entity}", entity)


def entity_desc(entity, lang):
    return _get(lang, f"entity_desc.{entity}", "")


def type_text(typ, lang):
    return _get(lang, f"type.{typ}", typ)


def doc(key, lang):
    return _get(lang, f"doc.{key}", "")


def sample(key, lang):
    return _get(lang, f"sample.{key}", key)


def all_labels(entity, field):
    """Канонічне ім'я першим, далі підписи всіх мов (без повторів, порівняння без регістру) — аліаси заголовка в профілі."""
    _load()
    out = [field]
    seen = {_norm(field)}
    for lang in LANGS:
        t = _CAT[lang].get(f"label.{entity}.{field}")
        if t and _norm(t) not in seen:
            seen.add(_norm(t))
            out.append(t)
    return out


def _norm(s):
    return " ".join(str(s).casefold().split())


def label_to_field(entity, header):
    """Заголовок (будь-якою мовою або канонічне ім'я) -> ім'я поля сутності або None (точний збіг без регістру)."""
    from . import schema
    h = _norm(header)
    for f in schema.ENTITIES[entity].fields:
        if h in {_norm(x) for x in all_labels(entity, f.name)}:
            return f.name
    return None


_SYN = {}


def synonyms(entity, field):
    """Додаткові назви колонок з інших систем (locales/fields/synonyms.json) для автопідказки майстра імпорту."""
    if not _SYN:
        p = os.path.join(_DIR, "synonyms.json")
        try:
            with open(p, "r", encoding="utf-8-sig") as fh:
                _SYN.update(json.load(fh).get("synonyms", {}))
        except OSError:
            _SYN["_loaded"] = []
    return list(_SYN.get(f"{entity}.{field}", []))
