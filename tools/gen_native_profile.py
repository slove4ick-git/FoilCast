"""Генерує foilcast/profiles/foilcast_native.json зі схеми (foilcast/model/schema.py).

    python tools/gen_native_profile.py          -> записати файл
    python tools/gen_native_profile.py --check  -> код 0, якщо файл збігається зі схемою (для CI/тестів)
"""
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from foilcast.model import schema  # noqa: E402

PATH = os.path.join(ROOT, "foilcast", "profiles", f"{schema.NATIVE_PROFILE_ID}.json")


def render():
    return json.dumps(schema.native_profile(), ensure_ascii=False, indent=1) + "\n"


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    a = list(sys.argv[1:] if argv is None else argv)
    text = render()
    if "--check" in a:
        cur = open(PATH, encoding="utf-8").read() if os.path.isfile(PATH) else None
        ok = cur == text
        print("foilcast_native.json " + ("збігається зі схемою" if ok else "НЕ збігається зі схемою — запустіть tools/gen_native_profile.py"))
        return 0 if ok else 1
    with open(PATH, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    print("записано", PATH)
    return 0


if __name__ == "__main__":
    sys.exit(main())
