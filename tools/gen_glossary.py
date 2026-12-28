"""Генерує docs/GLOSSARY.md — таблицю назв полів трьома мовами (для перевірки перекладів носіями мови).

    python tools/gen_glossary.py          -> записати файл
    python tools/gen_glossary.py --check  -> код 0, якщо файл збігається з каталогами foilcast/locales/fields
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from foilcast.model import fieldlabels as FL, schema  # noqa: E402

PATH = os.path.join(ROOT, "docs", "GLOSSARY.md")


def render():
    out = ["# Field name glossary (uk / en / zh-CN)", "",
           "Generated from `foilcast/locales/fields/*.json` by `tools/gen_glossary.py` — edit the JSON catalogs, not this file.", "",
           "**Chinese (zh-CN) names are a first draft and need review by a native speaker.** Corrections are welcome as pull requests",
           "to `foilcast/locales/fields/zh_CN.json` (the key set must stay identical in all languages; `python tests/phase4_test.py`",
           "checks it). A column header in a data file may use ANY of the three languages or the canonical field name.", ""]
    for ent in schema.ENTITIES.values():
        out += [f"## {ent.id} — {FL.entity_title(ent.id, 'en')}", "",
                "| Field | Required | Українська | English | 中文 |", "|---|---|---|---|---|"]
        for f in ent.fields:
            out.append(f"| `{f.name}` | {'yes' if f.required else ''} | {FL.label(ent.id, f.name, 'uk')} | "
                       f"{FL.label(ent.id, f.name, 'en')} | {FL.label(ent.id, f.name, 'zh-CN')} |")
        out.append("")
    return "\n".join(out)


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
        print("docs/GLOSSARY.md " + ("збігається з каталогами" if ok else "НЕ збігається — запустіть tools/gen_glossary.py"))
        return 0 if ok else 1
    with open(PATH, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    print("записано", PATH)
    return 0


if __name__ == "__main__":
    sys.exit(main())
