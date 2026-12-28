"""ОДНОРАЗОВА міграція (фаза 5): кириличні рядки, що ПОКАЗУЮТЬСЯ користувачу, обгортаються в `_L("…")` (engine, CLI, модель)
або `_U("…")` (пакет gui). Лишається ВИХІДНИЙ український текст — це ключ каталогу перекладів (стиль gettext).

    python tools/i18n_migrate.py [--write] [--report]

Правила (що НЕ чіпається): рядки рівня модуля/класу (константи; для них — ручні «ліниві» таблиці), аргументи за замовчуванням,
докстрінги, виклики журналу (log.*), порівняння / ключі / аргументи `startswith|split|replace|get|…`, шаблони регулярних виразів,
файли зі списку SKIP_FILES (діагностика, застарілий файл заявок, таблиці розбору). f-рядки перетворюються на шаблон із
іменованими полями: f"{n} рядків у {code}" -> _L("{n} рядків у {code}", n=n, code=code) (специфікатори й !r зберігаються).
Інструмент ідемпотентний: уже обгорнуті рядки пропускаються. Після міграції для витягання повного набору текстів і перевірки
покриття використовується tools/i18n_extract.py."""
import ast
import collections
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PKG = os.path.join(ROOT, "foilcast")
CY = re.compile("[А-Яа-яІіЇїЄєҐґ]")
SKIP_FILES = {
    "engine/exceptions.py": "шаблон виключень: українська таблиця бізнес-правил оригінальної установки (фаза 6: нейтральні профілі)",
    "engine/zayavky_file.py": "застарілий книжковий файл заявок оригінальної системи (українські заголовки — частина формату)",
    "engine/selfcheck.py": "діагностика для підтримки (--selftest)",
    "engine/reference.py": "службовий інструмент еталона",
    "updater.py": "окремий одно-файловий EXE без залежностей від пакета",
    "engine/history.py": "історія версій (англійською)",
    "logsetup.py": "журнал",
    "i18n.py": "сам модуль",
    "model/values.py": "таблиці розбору (назви місяців, одиниці) — дані, не текст інтерфейсу",
    "engine/terms.py": "каталог термінів за ідентифікаторами",
    "model/schema.py": "службові описи схеми",
}
LOG_NAMES = {"log", "logger", "logging", "LOG"}
LOG_ATTRS = {"debug", "info", "warning", "warn", "error", "exception", "critical"}
LOGIC_ATTRS = {"startswith", "endswith", "split", "rsplit", "replace", "find", "rfind", "index", "count", "get", "pop", "setdefault",
               "strip", "lstrip", "rstrip", "casefold", "lower", "upper", "partition", "rpartition", "__contains__", "translate"}
RE_ATTRS = {"compile", "match", "search", "sub", "subn", "findall", "finditer", "fullmatch", "escape"}


def is_cy(n):
    return isinstance(n, ast.Constant) and isinstance(n.value, str) and bool(CY.search(n.value))


def has_cy_part(js):
    return any(is_cy(v) for v in js.values)


class Migrator:
    def __init__(self, path, rel, src):
        self.path, self.rel, self.src = path, rel, src
        self.lines = src.split("\n")
        self.tree = ast.parse(src)
        self.parents = {}
        for n in ast.walk(self.tree):
            for c in ast.iter_child_nodes(n):
                self.parents[c] = n
        self.channel = "_U" if rel.startswith("gui/") else "_L"
        # початок кожного рядка в символах (ast рахує UTF-8 байти)
        self.starts, pos = [], 0
        for ln in self.lines:
            self.starts.append(pos)
            pos += len(ln) + 1
        self.skipped = collections.Counter()
        self.done = 0
        self.leftover_module = []

    # ---------- позиції
    def off(self, lineno, col_bytes):
        line = self.lines[lineno - 1]
        return self.starts[lineno - 1] + len(line.encode("utf-8")[:col_bytes].decode("utf-8", "ignore"))

    def span(self, node):
        return self.off(node.lineno, node.col_offset), self.off(node.end_lineno, node.end_col_offset)

    # ---------- придатність
    def ancestors(self, node):
        out = []
        while node in self.parents:
            node = self.parents[node]
            out.append(node)
        return out

    def eligible(self, node):
        """-> (True, '') або (False, причина)."""
        chain, child, anc = [], node, self.ancestors(node)
        # 1) докстрінг / «голий» рядок
        p = self.parents.get(node)
        if isinstance(p, ast.Expr):
            return False, "docstring"
        # 2) прямі «логічні» положення
        c = node
        p = self.parents.get(c)
        while isinstance(p, (ast.Tuple, ast.List, ast.Set)):
            c, p = p, self.parents.get(p)
        if isinstance(p, ast.Compare):
            return False, "compare"
        if isinstance(p, ast.Subscript) and p.slice is c:
            return False, "subscript"
        if isinstance(p, ast.Dict) and any(k is c for k in p.keys):
            return False, "dict-key"
        if isinstance(p, ast.Call) and isinstance(p.func, ast.Attribute):
            if p.func.attr in LOGIC_ATTRS and c is not p.func.value:
                return False, "logic-call"
            if p.func.attr in RE_ATTRS:
                return False, "regex"
        if isinstance(p, ast.keyword) and p.arg in ("pattern", "regex", "key"):
            return False, "kwarg-logic"
        if isinstance(p, ast.Assert):
            return False, "assert"
        # 3) журнал / регулярні вирази / область видимості
        in_func = False
        child = node
        for a in anc:
            if isinstance(a, ast.Call) and isinstance(a.func, ast.Attribute) and a.func.attr in LOG_ATTRS \
                    and isinstance(a.func.value, ast.Name) and a.func.value.id in LOG_NAMES:
                return False, "log"
            if isinstance(a, ast.Call) and isinstance(a.func, ast.Attribute) and a.func.attr in RE_ATTRS \
                    and isinstance(a.func.value, ast.Name) and a.func.value.id == "re":
                return False, "regex"
            if isinstance(a, (ast.FunctionDef, ast.AsyncFunctionDef)):
                in_func = child in a.body or any(child is s or self._within(child, s) for s in a.body)
                break
            if isinstance(a, ast.Lambda):
                in_func = child is a.body
                if in_func:
                    # лямбда на рівні модуля виконується пізніше, але може бути в константі; рахуємо як виклик
                    pass
                break
            if isinstance(a, ast.ClassDef):
                in_func = False
                break
            child = a
        if not in_func:
            return False, "module-level"
        return True, ""

    def _within(self, node, stmt):
        n = node
        while n is not None:
            if n is stmt:
                return True
            n = self.parents.get(n)
        return False

    # ---------- побудова виклику
    @staticmethod
    def py_literal(value, indent=8, width=96):
        """Рядковий літерал Python у подвійних лапках; довгі — розбиті неявною конкатенацією (значення не змінюється)."""
        def lit(s):
            return json.dumps(s, ensure_ascii=False)
        if len(value) + indent <= width or "\n" in value and len(value) < 60:
            return lit(value)
        chunks, cur = [], ""
        for w in re.findall(r"\S+\s*|\s+", value):
            if cur and len(cur) + len(w) > width - indent - 4:
                chunks.append(cur)
                cur = ""
            cur += w
        if cur:
            chunks.append(cur)
        if len(chunks) == 1:
            return lit(value)
        pad = "\n" + " " * (indent + 4)
        return pad.join(lit(c) for c in chunks)

    def rewrite_expr(self, node):
        """Текст виразу `node` із уже вставленими викликами для вкладених придатних рядків."""
        s, e = self.span(node)
        text = self.src[s:e]
        edits = []
        for sub in self.top_nodes(node, skip_self=True):
            r = self.render(sub)
            if r is not None:
                ss, ee = self.span(sub)
                edits.append((ss - s, ee - s, r))
        for a, b, r in sorted(edits, reverse=True):
            text = text[:a] + r + text[b:]
        return text

    def top_nodes(self, root, skip_self=False):
        """Найвищі придатні вузли (Constant/JoinedStr із кирилицею) у піддереві."""
        out = []

        def visit(n, is_root):
            if not (skip_self and is_root):
                if isinstance(n, ast.JoinedStr) and has_cy_part(n):
                    if self.eligible(n)[0]:
                        out.append(n)
                        return
                elif is_cy(n) and not isinstance(self.parents.get(n), ast.JoinedStr):
                    if self.eligible(n)[0]:
                        out.append(n)
                        return
            for c in ast.iter_child_nodes(n):
                visit(c, False)
        visit(root, True)
        return out

    def render(self, node):
        if isinstance(node, ast.Constant):
            return f"{self.channel}({self.py_literal(node.value)})"
        # JoinedStr
        parts, params, used, names = [], [], {}, set()
        simple = all(isinstance(v, ast.Constant) for v in node.values)
        if simple:
            return f"{self.channel}({self.py_literal(''.join(v.value for v in node.values))})"
        for v in node.values:
            if isinstance(v, ast.Constant):
                parts.append(v.value.replace("{", "{{").replace("}", "}}"))
                continue
            expr_text = self.rewrite_expr(v.value)
            key = re.sub(r"\s+", " ", expr_text)
            if key in used:
                name = used[key]
            else:
                name = self.param_name(v.value, names)
                used[key] = name
                names.add(name)
                params.append((name, expr_text))
            spec = ""
            if v.format_spec is not None:
                if not all(isinstance(x, ast.Constant) for x in v.format_spec.values):
                    self.skipped["nested-spec"] += 1
                    return None
                spec = ":" + "".join(x.value for x in v.format_spec.values).replace("{", "{{").replace("}", "}}")
            conv = {-1: "", 115: "!s", 114: "!r", 97: "!a"}[v.conversion]
            parts.append("{" + name + conv + spec + "}")
        template = "".join(parts)
        args = ", ".join(f"{n}={e}" for n, e in params)
        return f"{self.channel}({self.py_literal(template)}, {args})"

    @staticmethod
    def param_name(expr, taken):
        base = None
        if isinstance(expr, ast.Name):
            base = expr.id
        elif isinstance(expr, ast.Attribute):
            parts, n = [], expr
            while isinstance(n, ast.Attribute):
                parts.append(n.attr)
                n = n.value
            if isinstance(n, ast.Name):
                parts.append(n.id)
                base = "_".join(reversed(parts))
        if base is None or not base.isidentifier() or base in ("msgid", "self", "cls") or base.startswith("__"):
            base = "p"
        name, i = base, 1
        while name in taken or name == "p" and name in taken:
            i += 1
            name = f"{base}{i}"
        if base == "p" and name == "p":
            name = "p1"
            i = 1
            while name in taken:
                i += 1
                name = f"p{i}"
        return name

    # ---------- запуск
    def run(self):
        edits = []
        for node in self.top_nodes(self.tree):
            r = self.render(node)
            if r is None:
                continue
            s, e = self.span(node)
            edits.append((s, e, r))
            self.done += 1
        # залишки: придатні/ні — підрахунок причин
        for n in ast.walk(self.tree):
            if (isinstance(n, ast.JoinedStr) and has_cy_part(n)) or (is_cy(n) and not isinstance(self.parents.get(n), ast.JoinedStr)):
                ok, why = self.eligible(n)
                if not ok:
                    self.skipped[why] += 1
                    if why == "module-level":
                        self.leftover_module.append(n.lineno)
        if not edits:
            return self.src
        out = self.src
        for s, e, r in sorted(edits, reverse=True):
            out = out[:s] + r + out[e:]
        return self.add_import(out)

    def add_import(self, text):
        names = self.channel
        imp = f"from foilcast.i18n import {names}"
        if imp in text:
            return text
        tree = ast.parse(text)
        last = None
        started = False
        for n in tree.body:
            if isinstance(n, (ast.Import, ast.ImportFrom)):
                last = n
                started = True
            elif started and not isinstance(n, (ast.Import, ast.ImportFrom)):
                if isinstance(n, ast.Expr) or isinstance(n, ast.Assign) and False:
                    continue
                break
            elif isinstance(n, ast.Expr) and isinstance(getattr(n, "value", None), ast.Constant):
                continue                                    # докстрінг модуля
        lines = text.split("\n")
        at = last.end_lineno if last is not None else 0
        lines.insert(at, imp)
        return "\n".join(lines)


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    a = list(sys.argv[1:] if argv is None else argv)
    write = "--write" in a
    total = collections.Counter()
    leftovers = {}
    for d, dirs, files in os.walk(PKG):
        dirs[:] = sorted(x for x in dirs if x != "__pycache__")
        for f in sorted(files):
            if not f.endswith(".py"):
                continue
            path = os.path.join(d, f)
            rel = os.path.relpath(path, PKG).replace(os.sep, "/")
            if rel in SKIP_FILES:
                continue
            with open(path, encoding="utf-8") as fh:
                src = fh.read()
            m = Migrator(path, rel, src)
            new = m.run()
            total["files"] += 1
            total["wrapped"] += m.done
            for k, v in m.skipped.items():
                total["skip:" + k] += v
            if m.leftover_module:
                leftovers[rel] = m.leftover_module
            if m.done:
                try:
                    compile(new, path, "exec")
                except SyntaxError as exc:
                    print(f"!! {rel}: синтаксична помилка після міграції: {exc}")
                    return 2
                print(f"{rel}: обгорнуто {m.done}")
                if write:
                    with open(path, "w", encoding="utf-8", newline="\n") as fh:
                        fh.write(new)
    print("\n".join(f"{k}: {v}" for k, v in sorted(total.items())))
    print("рівень модуля (потребують ручних лінивих таблиць):", {k: len(v) for k, v in leftovers.items()})
    return 0


if __name__ == "__main__":
    sys.exit(main())
