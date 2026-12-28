"""Створити еталон (D3) зі справжніх файлів: знеособлена копія + digest.json у tests/reference.

python tools/make_reference.py [--input ПАПКА] [--zalyshky Z --spysano S --dovidnyk D --zayavky ZA] [--factor 1.37]
Без шляхів — найновіші файли з папки input (як «Один клік»). Ключ «справжній код ↔ анонімний» — у output/,
у еталон і в архів програми не потрапляє.
"""
import argparse
import datetime as dt
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from foilcast.engine import autofind, reference  # noqa: E402


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    ap = argparse.ArgumentParser(description="Створити еталон FoilCast (знеособлена копія реальних файлів)")
    ap.add_argument("--input", default=os.path.join(ROOT, "input"))
    for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        ap.add_argument(f"--{sid}")
    ap.add_argument("--factor", type=float, default=1.37, help="множник сум (знеособлення цін)")
    a = ap.parse_args(argv)
    paths = {sid: getattr(a, sid) for sid in ("zalyshky", "spysano", "dovidnyk", "zayavky") if getattr(a, sid)}
    if not paths:
        found = autofind.find_latest(a.input)
        paths = found["roles"]
        print(f"Папка {a.input}: " + (", ".join(f"{k} ← {os.path.basename(v)}" for k, v in paths.items()) or "—"))
    key = os.path.join(ROOT, "output", f"reference_key_{dt.datetime.now():%Y%m%d_%H%M%S}.csv")
    try:
        r = reference.create(paths, key_path=key, money_factor=a.factor)
    except Exception as exc:  # noqa: BLE001
        print(f"ПОМИЛКА: {exc}", file=sys.stderr)
        return 1
    print(f"Еталон створено: {r['ref_dir']}\n  дата звіту {r['today']:%d.%m.%Y}; кодів {r['codes']}; позицій "
          f"{r['items']}; платежів {r['payments']}; рядків прогнозу {r['forecast']}\n"
          f"  ключ відповідності кодів (НЕ передавати): {key}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
