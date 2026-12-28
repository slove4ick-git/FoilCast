"""Інвентаризація кириличних рядкових літералів (фаза 2, крок 1).

    python tools/inventory_literals.py            -> друкує зведення
    python tools/inventory_literals.py --write    -> оновлює docs/I18N_INVENTORY.md (підсумок; повний перелік не публікується)
    python tools/inventory_literals.py --json F   -> повний перелік літералів у файл F (для роботи; не комітити)

Категорії (за планом):
  logic_key    — текст, за яким програма ПРИЙМАЄ РІШЕННЯ (порівняння, індекс/ключ, startswith, in …);
                 ЦЕ ЄДИНА категорія, яку фаза 2 мусить перевести на ідентифікатори;
  sheet_name   — назва аркуша (create_sheet, wb[...], ws.title);
  input_header — заголовки вхідних файлів (шаблони й карти колонок);
  ui           — тексти інтерфейсу (пакет foilcast/gui);
  message      — повідомлення про помилки/попередження/журнал (Problem, raise, warnings, logging);
  report       — решта тексту звітів і книг (клітинки, заголовки, підказки);
  config       — значення за замовчуванням у settings.py (DEFAULTS) та термінах;
  docstring    — документаційні рядки (не локалізуються, лише рахуються окремо).

Класифікація ЕВРИСТИЧНА (AST + положення в коді): це оцінка обсягу, а не точний облік. Зведення відтворюване.
"""
import ast
import collections
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PKG = os.path.join(ROOT, "foilcast")
CY = re.compile("[А-Яа-яІіЇїЄєҐґ]")
LOGIC_CALLS = {"get", "index", "startswith", "endswith", "pop", "setdefault", "count", "split"}
MESSAGE_CALLS = {"Problem", "ProcessingError", "UpdateError", "ValueError", "RuntimeError", "FileNotFoundError",
                 "warn", "warning", "error", "info", "debug", "exception", "critical", "showMessage", "information",
                 "critical", "question"}
MESSAGE_NAMES = ("warn", "problem", "error", "log", "msg")
HEADER_FILES = ("zayavky_file.py", "readers.py", "detect.py")
CATEGORIES = ("logic_key", "sheet_name", "input_header", "ui", "message", "report", "config", "docstring")


def _is_cy(node):
    return isinstance(node, ast.Constant) and isinstance(node.value, str) and CY.search(node.value)


def _has_cy(node):
    return any(_is_cy(x) for x in ast.walk(node))


def _parents(tree):
    par = {}
    for n in ast.walk(tree):
        for c in ast.iter_child_nodes(n):
            par[c] = n
    return par


def _docstrings(tree):
    ids = set()
    for n in ast.walk(tree):
        if isinstance(n, (ast.Module, ast.FunctionDef, ast.ClassDef, ast.AsyncFunctionDef)):
            b = getattr(n, "body", [])
            if b and isinstance(b[0], ast.Expr) and isinstance(getattr(b[0], "value", None), ast.Constant) \
                    and isinstance(b[0].value.value, str):
                ids.add(id(b[0].value))
    return ids


def _call_name(call):
    f = call.func
    if isinstance(f, ast.Attribute):
        return f.attr
    if isinstance(f, ast.Name):
        return f.id
    return ""


def classify(node, par, rel):
    """Категорія літерала/f-рядка `node` у файлі `rel` (POSIX відносно foilcast/)."""
    base = os.path.basename(rel)
    p = par.get(node)
    # --- logic_key: положення в порівнянні / ключі / виклики-«шукачі»
    cur = node
    for _ in range(4):
        q = par.get(cur)
        if q is None:
            break
        if isinstance(q, ast.Compare) and not any(isinstance(x, ast.JoinedStr) for x in [node]):
            if cur is q.left or cur in q.comparators or any(cur is e for c in q.comparators
                                                             if isinstance(c, (ast.Tuple, ast.List, ast.Set))
                                                             for e in c.elts):
                if all(isinstance(o, (ast.Eq, ast.NotEq, ast.In, ast.NotIn, ast.Is, ast.IsNot)) for o in q.ops):
                    return "logic_key"
        if isinstance(q, ast.Subscript) and cur is q.slice:
            return "logic_key"
        if isinstance(q, ast.Dict) and any(cur is k for k in q.keys if k is not None):
            return "logic_key"
        if isinstance(q, ast.Call) and isinstance(q.func, ast.Attribute) and q.func.attr in LOGIC_CALLS \
                and q.args and cur is q.args[0]:
            return "logic_key"
        if isinstance(q, (ast.Tuple, ast.List, ast.Set)):
            cur = q
            continue
        break
    # --- sheet_name
    if isinstance(p, ast.Call) and _call_name(p) in ("create_sheet",) and p.args and p.args[0] is node:
        return "sheet_name"
    if isinstance(p, ast.Assign) and any(isinstance(t, ast.Attribute) and t.attr == "title" for t in p.targets):
        return "sheet_name"
    # --- message: Problem(...)/raise/warnings.append/log
    cur = node
    for _ in range(6):
        q = par.get(cur)
        if q is None:
            break
        if isinstance(q, ast.Raise):
            return "message"
        if isinstance(q, ast.Call):
            nm = _call_name(q)
            if nm in MESSAGE_CALLS:
                return "message"
            if nm in ("append", "add", "extend") and isinstance(q.func, ast.Attribute):
                tgt = ast.unparse(q.func.value).lower()
                if any(w in tgt for w in MESSAGE_NAMES):
                    return "message"
        cur = q
    # --- по місцю
    if rel.startswith("gui/"):
        return "ui"
    if base in ("settings.py", "terms.py"):
        return "config"
    if base in HEADER_FILES:
        return "input_header"
    return "report"


def scan():
    rows = []
    for d, dirs, files in os.walk(PKG):
        dirs[:] = sorted(x for x in dirs if x != "__pycache__")
        for f in sorted(files):
            if not f.endswith(".py"):
                continue
            path = os.path.join(d, f)
            rel = os.path.relpath(path, PKG).replace(os.sep, "/")
            with open(path, encoding="utf-8") as fh:
                src = fh.read()
            tree = ast.parse(src)
            par = _parents(tree)
            docs = _docstrings(tree)
            seen_fstr = set()
            for n in ast.walk(tree):
                if isinstance(n, ast.JoinedStr):
                    if _has_cy(n):
                        txt = "".join(v.value for v in n.values if isinstance(v, ast.Constant))
                        rows.append((rel, n.lineno, classify(n, par, rel), txt))
                    for x in ast.walk(n):
                        seen_fstr.add(id(x))
            for n in ast.walk(tree):
                if _is_cy(n) and id(n) not in seen_fstr:
                    cat = "docstring" if id(n) in docs else classify(n, par, rel)
                    rows.append((rel, n.lineno, cat, n.value))
    rows.sort(key=lambda r: (r[0], r[1], r[3]))
    return rows


def summary(rows):
    per = collections.defaultdict(collections.Counter)
    for rel, _, cat, _ in rows:
        per[rel][cat] += 1
    return per


def markdown(rows):
    per = summary(rows)
    tot = collections.Counter(c for _, _, c, _ in rows)
    out = ["# Інвентаризація кириличних літералів (фаза 2)", "",
           "Згенеровано `tools/inventory_literals.py` (AST). Класифікація **евристична** — це оцінка обсягу, не точний облік.",
           "Фаза 2 переводить на ідентифікатори лише категорію `logic_key` (текст, за яким програма ухвалює рішення).",
           "Тексти `ui`, `message`, `report` виносяться в каталоги мов у фазі 5; `input_header` — у профілі (фаза 2/3).", "",
           "## Разом", "", "| Категорія | Літералів |", "|---|---:|"]
    for c in CATEGORIES:
        out.append(f"| {c} | {tot[c]} |")
    out.append(f"| **усього** | **{sum(tot.values())}** |")
    out += ["", "## За файлами", "", "| Файл | " + " | ".join(CATEGORIES) + " |", "|---|" + "---:|" * len(CATEGORIES)]
    for rel in sorted(per):
        out.append(f"| {rel} | " + " | ".join(str(per[rel][c] or "") for c in CATEGORIES) + " |")
    out += ["", "## Усі `logic_key` (повний перелік)", "", "| Файл:рядок | Текст |", "|---|---|"]
    for rel, ln, cat, txt in rows:
        if cat == "logic_key":
            out.append(f"| {rel}:{ln} | `{txt[:90].replace('|', '/')}` |")
    return "\n".join(out) + "\n"


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    a = list(sys.argv[1:] if argv is None else argv)
    rows = scan()
    tot = collections.Counter(c for _, _, c, _ in rows)
    print("Літералів із кирилицею: %d" % len(rows))
    for c in CATEGORIES:
        print(f"  {c:13} {tot[c]}")
    if "--write" in a:
        os.makedirs(os.path.join(ROOT, "docs"), exist_ok=True)
        with open(os.path.join(ROOT, "docs", "I18N_INVENTORY.md"), "w", encoding="utf-8", newline="\n") as fh:
            fh.write(markdown(rows))
        print("docs/I18N_INVENTORY.md оновлено")
    if "--json" in a:
        out = a[a.index("--json") + 1]
        with open(out, "w", encoding="utf-8", newline="\n") as fh:
            json.dump([{"file": r, "line": l, "category": c, "text": t} for r, l, c, t in rows], fh,
                      ensure_ascii=False, indent=0)
        print(f"повний перелік: {out}")
    if "--logic" in a:
        for rel, ln, cat, txt in rows:
            if cat == "logic_key":
                print(f"{rel}:{ln}: {txt[:100]!r}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
