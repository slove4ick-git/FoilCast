"""1.20.0: тести працюють на settings.json пакета, але з ТИПОВИМ розділом purchase_forecast.

Причина: користувацькі значення прогнозу (напр. method=ly_season, outlier_cap, backtest 12) законно змінюють
результат і давали FAIL у перевірках, що очікують типові налаштування (Windows, 01_install → selftest 334/340).
Тимчасовий файл задається через змінну оточення FOILCAST_SETTINGS_PATH (лише для процесу тестів; програма її не задає).
"""
import json
import os
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def isolate():
    os.environ.setdefault("FOILCAST_LANG", "uk")
    import sys as _s
    _s.path.insert(0, ROOT)
    from foilcast.engine import settings as _S                  # 6.0: назви профілю вхідного формату (example_ua_two_row за замовчуванням)
    _S.activate_profile()          # 5.0: тести очікують тексти українською (мова за замовчуванням — системна)
    if os.environ.get("FOILCAST_SETTINGS_PATH"):
        return os.environ["FOILCAST_SETTINGS_PATH"]
    import sys
    sys.path.insert(0, ROOT)
    from foilcast.engine.settings import DEFAULTS
    src = os.path.join(ROOT, "tests", "fixtures", "settings_full.json")        # 6.0: settings.json пакета — мінімальний; тести — на повному зліпку
    data = {}
    if os.path.isfile(src):
        with open(src, encoding="utf-8-sig") as fh:
            data = json.load(fh)
    data["purchase_forecast"] = json.loads(json.dumps(DEFAULTS["purchase_forecast"]))
    data["problems_visibility"] = {}
    # 1.21.0: тести — з типовим шаблоном виключень (ваш templates/exceptions.xlsx може виключати тестові папки)
    from foilcast.engine import exceptions as _ex
    d = tempfile.mkdtemp(prefix="foilcast_settings_")
    exf = os.path.join(d, "exceptions_default.xlsx")
    _ex.write_template(exf)
    # без рядків «Строки за папками»: тести строків постачальника не мають залежати від прикладів шаблону
    import openpyxl as _ox
    _wb = _ox.load_workbook(exf)
    if _ex.LEAD_SHEET in _wb.sheetnames:
        _ws = _wb[_ex.LEAD_SHEET]
        _ws.delete_rows(2, _ws.max_row)
    _wb.save(exf)
    data["exceptions_file"] = exf
    data["profile"] = "foil"
    p = os.path.join(d, "settings.json")
    with open(p, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    os.environ["FOILCAST_SETTINGS_PATH"] = p
    return p
