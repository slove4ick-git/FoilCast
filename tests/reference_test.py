"""D3: перевірка на еталоні (знеособлена копія ваших реальних файлів, tests/reference).

PASS — результати збігаються з еталоном; FAIL — перелік відмінностей (регресія або задумана зміна логіки —
тоді створіть еталон заново); NOT RUN — еталон ще не створено. Код виходу 1 лише для FAIL.
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()

from foilcast.engine import reference  # noqa: E402


def main():
    r = reference.compare()
    if r["status"] == "NOT RUN":
        print(f"NOT RUN еталон: {r['why']}")
        return 0
    m = r["meta"]
    print(f"{r['status']} еталон (створено {m.get('created')}, версією {m.get('version')}, дата звіту {m.get('today')}, "
          f"кодів {m.get('codes')})")
    for d in r["diffs"]:
        print("   ≠ " + d)
    if r["status"] == "FAIL":
        print("Якщо відмінності — задумана зміна логіки, створіть еталон заново: 05_create_reference.bat")
    return 1 if r["status"] == "FAIL" else 0


if __name__ == "__main__":
    sys.exit(main())
