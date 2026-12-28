"""Витягання вихідних текстів для перекладу + синхронізація каталогів + покриття.

    python tools/i18n_extract.py --stats            покриття перекладів по мовах і по файлах
    python tools/i18n_extract.py --sync             додати в каталоги нові тексти (порожній переклад), позначити застарілі
    python tools/i18n_extract.py --tsv FILE         таблиця для перекладача: джерело, en, zh-CN, файли (TSV, UTF-8 з BOM)
    python tools/i18n_extract.py --check            код 0, якщо немає застарілих і нових (для CI)

Тексти беруться з AST: перший аргумент викликів `_L(…)`, `_U(…)`; усі кириличні рядки всередині `lazy(…)`; кириличні рядки значень
словника DEFAULTS у engine/settings.py (ключі, що починаються з «_», і рядки з позначкою `i18n:skip` — ні). Ключ каталогу —
вихідний текст. Порожній переклад = ще не перекладено (показується вихідний текст)."""
import ast
import collections
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PKG = os.path.join(ROOT, "foilcast")
STRINGS = os.path.join(PKG, "locales", "strings")
CY = re.compile("[А-Яа-яІіЇїЄєҐґ]")
LANGS = ("en", "zh-CN")
SKIP_DIRS = {"__pycache__"}


def _texts_in(node, out, skip_lines=()):
    for n in ast.walk(node):
        if isinstance(n, ast.Constant) and isinstance(n.value, str) and CY.search(n.value):
            if not any(l in skip_lines for l in range(n.lineno, n.end_lineno + 1)):
                out.append(n.value)


def _dict_strings(node, out, skip_lines):
    """Рядки-значення словника (рекурсивно), без ключів «_…» і без позначених рядків."""
    if isinstance(node, ast.Dict):
        for k, v in zip(node.keys, node.values):
            if isinstance(k, ast.Constant) and isinstance(k.value, str) and k.value.startswith("_"):
                continue
            _dict_strings(v, out, skip_lines)
    elif isinstance(node, (ast.List, ast.Tuple)):
        for v in node.elts:
            _dict_strings(v, out, skip_lines)
    elif isinstance(node, ast.Constant) and isinstance(node.value, str) and CY.search(node.value):
        if not any(l in skip_lines for l in range(node.lineno, node.end_lineno + 1)):
            out.append(node.value)


def collect():
    """-> {вихідний текст: [файли]} (порядок першої появи)."""
    found = collections.OrderedDict()
    for d, dirs, files in os.walk(PKG):
        dirs[:] = sorted(x for x in dirs if x not in SKIP_DIRS)
        for f in sorted(files):
            if not f.endswith(".py"):
                continue
            path = os.path.join(d, f)
            rel = os.path.relpath(path, PKG).replace(os.sep, "/")
            with open(path, encoding="utf-8") as fh:
                src = fh.read()
            skip = {i for i, line in enumerate(src.split("\n"), 1) if "i18n:skip" in line}
            tree = ast.parse(src)
            texts = []
            for n in ast.walk(tree):
                if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in ("_L", "_U") and n.args:
                    a0 = n.args[0]
                    if isinstance(a0, ast.Constant) and isinstance(a0.value, str):
                        texts.append(a0.value)
                elif isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id == "lazy" and n.args:
                    _texts_in(n.args[0], texts, skip)
                elif isinstance(n, ast.Assign) and rel == "engine/settings.py" and any(
                        isinstance(t, ast.Name) and t.id == "DEFAULTS" for t in n.targets):
                    _dict_strings(n.value, texts, skip)
            for t in texts:
                if CY.search(t) or "{" in t:
                    found.setdefault(t, [])
                    if rel not in found[t]:
                        found[t].append(rel)
    # 6.0: тексти бізнес-налаштувань вбудованих профілів (foilcast/profiles/*.json -> business.settings), що показуються користувачеві
    pdir = os.path.join(PKG, "profiles")
    for f in sorted(os.listdir(pdir)) if os.path.isdir(pdir) else ():
        if not f.endswith(".json"):
            continue
        with open(os.path.join(pdir, f), encoding="utf-8") as fh:
            prof = json.load(fh)
        biz = (prof.get("business") or {}).get("settings") or {}
        # 0.10.0: назви джерел профілю (sources.*.label) показуються у «Проблемах» мовою звіту
        texts = [s["label"] for s in (prof.get("sources") or {}).values()
                 if isinstance(s, dict) and isinstance(s.get("label"), str) and CY.search(s["label"])]

        def walk(o):
            if isinstance(o, str):
                if CY.search(o):
                    texts.append(o)
            elif isinstance(o, dict):
                for k, v in o.items():
                    if not str(k).startswith("_") and k not in ("group_root", "group_separator", "thickness_regex", "width_regex", "symbols", "supported"):
                        walk(v)
            elif isinstance(o, list):
                for v in o:
                    walk(v)
        walk(biz)
        for t in texts:
            found.setdefault(t, [])
            if "profiles/" + f not in found[t]:
                found[t].append("profiles/" + f)
    return found


def load(lang):
    p = os.path.join(STRINGS, lang.replace("-", "_") + ".json")
    if not os.path.isfile(p):
        return {}
    with open(p, encoding="utf-8-sig") as fh:
        return json.load(fh)


def save(lang, data):
    os.makedirs(STRINGS, exist_ok=True)
    p = os.path.join(STRINGS, lang.replace("-", "_") + ".json")
    with open(p, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return p


def plan(found):
    """-> {мова: (відсутні, застарілі, перекладено)}."""
    out = {}
    for lang in LANGS:
        cat = load(lang)
        keys = set(found)
        missing = [k for k in found if not (isinstance(cat.get(k), str) and cat[k].strip())]
        stale = [k for k in cat if not k.startswith("_") and k not in keys]
        out[lang] = (missing, stale, len(found) - len(missing))
    return out


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    a = list(sys.argv[1:] if argv is None else argv)
    found = collect()
    pl = plan(found)
    if "--sync" in a:
        for lang in LANGS:
            cat = load(lang)
            new = collections.OrderedDict()
            if isinstance(cat.get("_meta"), dict):                       # опис каталогу (статус перекладу) зберігається першим
                new["_meta"] = cat["_meta"]
            for k in found:
                new[k] = cat.get(k, "")
            for k, v in cat.items():                                     # застарілі — в кінець з позначкою
                if k not in found and not k.startswith("_"):
                    new["_obsolete: " + k] = v
            save(lang, new)
        print(f"синхронізовано: {len(found)} текстів")
    if "--tsv" in a:
        out = a[a.index("--tsv") + 1]
        with open(out, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write("source_uk\ten\tzh-CN\tfiles\n")
            en, zh = load("en"), load("zh-CN")
            for k, fs in found.items():
                esc = lambda s: str(s).replace("\t", " ").replace("\n", "\\n")
                fh.write(f"{esc(k)}\t{esc(en.get(k, ''))}\t{esc(zh.get(k, ''))}\t{','.join(fs[:3])}\n")
        print("записано", out)
    if "--stats" in a or len(a) == 0:
        print(f"вихідних текстів: {len(found)}")
        try:
            import zh_review
            st = zh_review.status(found)
            print(f"  zh-CN: перевірено носієм мови {st['reviewed']} з {st['total']} ({st['pct']:.1f} %); змінено після перевірки: {st['stale']}")
        except Exception as exc:                                         # noqa: BLE001
            print(f"  zh-CN: статус перевірки носієм не прочитано ({exc})")
        for lang, (missing, stale, done) in pl.items():
            print(f"  {lang}: перекладено {done} ({100 * done / max(1, len(found)):.1f} %), немає {len(missing)}, застарілих {len(stale)}")
        per = collections.Counter()
        miss_en = set(pl["en"][0])
        for k, fs in found.items():
            if k in miss_en:
                per[fs[0]] += 1
        print("  без en за файлами (перші 12):", dict(per.most_common(12)))
    if "--check" in a:
        bad = any(stale for _m, stale, _d in pl.values()) or any(
            k not in load(l) for l in LANGS for k in found)
        print("каталоги " + ("не синхронізовані: python tools/i18n_extract.py --sync" if bad else "синхронізовані"))
        return 1 if bad else 0
    return 0


if __name__ == "__main__":
    sys.exit(main())
