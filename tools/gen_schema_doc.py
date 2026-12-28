"""Генерує docs/SCHEMA.md зі схеми (foilcast/model/schema.py): таблиці полів канонічної моделі.

    python tools/gen_schema_doc.py          -> записати файл
    python tools/gen_schema_doc.py --check  -> код 0, якщо файл збігається зі схемою
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from foilcast.model import schema  # noqa: E402

PATH = os.path.join(ROOT, "docs", "SCHEMA.md")
TYPES = {
    "code": "text (code; leading zeros kept)", "text": "text", "number": "number", "qty": "number, quantity (kg)",
    "price": "number, price per unit", "money": "number, amount", "percent": "number, %", "int": "integer",
    "date": "date", "currency": "currency (ISO 4217)", "unit": "unit of measure", "flag": "flag (any non-empty value)",
}


TITLES = {"items": "Item reference", "stock": "Stock balances", "consumption": "Consumption (write-offs)",
          "orders": "Supplier orders and payments"}


def render():
    out = ["# FoilCast canonical data model", "",
           "Generated from `foilcast/model/schema.py` by `tools/gen_schema_doc.py` — do not edit by hand.", "",
           "A table (CSV/XLSX sheet, JSON array of records) has one column per field; the header is the **field name**",
           "(profile `foilcast_native`). `Required` fields must be present; empty optional fields may be omitted.",
           "Entities map to the four engine inputs: `items` = item reference, `stock` = stock balances,",
           "`consumption` = write-offs, `orders` = supplier orders and payments.", ""]
    for ent in schema.ENTITIES.values():
        out += [f"## {ent.id} — {TITLES[ent.id]}", "", f"Engine role: `{ent.role}`.", "",
                "| Field | Type | Required | Engine id | Notes |", "|---|---|---|---|---|"]
        for f in ent.fields:
            out.append(f"| `{f.name}` | {TYPES.get(f.type, f.type)} | {'yes' if f.required else ''} | `{f.engine_id}` | "
                       f"{f.doc.replace('|', '/')} |")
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
        print("docs/SCHEMA.md " + ("збігається зі схемою" if ok else "НЕ збігається — запустіть tools/gen_schema_doc.py"))
        return 0 if ok else 1
    with open(PATH, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    print("записано", PATH)
    return 0


if __name__ == "__main__":
    sys.exit(main())
