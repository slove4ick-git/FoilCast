"""Генерує CHANGELOG.md з engine/history.py (єдине джерело історії версій)."""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from foilcast.engine.history import as_markdown  # noqa: E402

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass

with open(os.path.join(ROOT, "CHANGELOG.md"), "w", encoding="utf-8", newline="\n") as fh:
    fh.write(as_markdown())
print("CHANGELOG.md оновлено")
