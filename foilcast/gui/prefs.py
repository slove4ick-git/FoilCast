"""Налаштування вигляду й зручності (тема, масштаб, останні файли й папки). Бізнес-правила — settings.json.

Файл ui_settings.json поруч із програмою; пишеться лише коли користувач щось змінює або запускає обробку.
"""
import json
import logging
import os
import hashlib
import re

from foilcast.engine.settings import app_root

FILE = "ui_settings.json"
DEFAULTS = {"theme": "system", "scale": 100, "last_files": {}, "out_dir": "", "last_dir": "", "last_runs": {},
            # 4.0: «Матеріал» (раніше не зберігався), формат вхідних даних, режим без заявок, мова шаблонів, папка введених даних
            "profile": "foil", "input_profile": "example_ua_two_row", "orders_off": False, "ui_lang": "uk", "data_dir": "",
            # 5.0: мови (auto = мова системи; uk | en | zh-CN). ui_lang — мова шаблонів і експорту (поле з 4.0), тут не плутати
            "ui_language": "auto", "report_language": "auto"}
log = logging.getLogger("foilcast")


def path():
    return os.path.join(app_root(), FILE)


def load():
    data = json.loads(json.dumps(DEFAULTS))
    p = path()
    if os.path.isfile(p):
        try:
            with open(p, "r", encoding="utf-8-sig") as fh:
                raw = json.load(fh)
            if isinstance(raw, dict):
                if raw.get("theme") in ("system", "light", "dark"):
                    data["theme"] = raw["theme"]
                if isinstance(raw.get("scale"), int) and 50 <= raw["scale"] <= 300:
                    data["scale"] = raw["scale"]
                if isinstance(raw.get("last_files"), dict):
                    data["last_files"] = {k: v for k, v in raw["last_files"].items() if isinstance(v, str)}
                if isinstance(raw.get("profile"), str) and re.match(r"^[a-z0-9_]{1,40}$", raw["profile"]):
                    data["profile"] = raw["profile"]   # 1.21.0: Матеріал (Фольга / Лаки)
                for k in ("out_dir", "last_dir", "data_dir"):
                    if isinstance(raw.get(k), str):
                        data[k] = raw[k]
                if isinstance(raw.get("input_profile"), str) and re.match(r"^[a-z0-9_]{1,40}$", raw["input_profile"]):
                    data["input_profile"] = raw["input_profile"]
                if isinstance(raw.get("orders_off"), bool):
                    data["orders_off"] = raw["orders_off"]
                if raw.get("ui_lang") in ("uk", "en", "zh-CN"):
                    data["ui_lang"] = raw["ui_lang"]
                for k in ("ui_language", "report_language"):
                    if raw.get(k) in ("auto", "uk", "en", "zh-CN"):
                        data[k] = raw[k]
                if isinstance(raw.get("last_runs"), dict):
                    data["last_runs"] = {k: v for k, v in raw["last_runs"].items()
                                         if isinstance(k, str) and isinstance(v, str)}
        except Exception as exc:
            log.warning("ui_settings.json не прочитано: %s — типовий вигляд", exc)
    return data


def run_signature(paths):
    """SHA-256 of the selected source files, in role-independent stable order."""
    digest = hashlib.sha256()
    for role in ("zalyshky", "spysano", "dovidnyk", "zayavky", "zayavky_lak"):
        path = paths.get(role)
        if not path:
            continue
        digest.update(role.encode("utf-8"))
        try:
            with open(path, "rb") as fh:
                while True:
                    chunk = fh.read(1024 * 1024)
                    if not chunk:
                        break
                    digest.update(chunk)
        except OSError:
            continue
    return digest.hexdigest()


def save(data):
    p = path()
    tmp = p + ".tmp"
    try:
        out = {k: data.get(k, DEFAULTS[k]) for k in DEFAULTS}
        out["scale"] = int(out["scale"])
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=2)
        os.replace(tmp, p)
        return True
    except OSError as exc:
        log.warning("ui_settings.json не збережено: %s", exc)
        return False
