"""Перевірка китайського перекладу носієм мови (план фази 5, п. 8): робоча книга Excel туди й назад. Без мережі.

    python tools/zh_review.py --export zh_review.xlsx        # книга для перекладача (усі тексти або лише неперевірені: --only-pending)
    python tools/zh_review.py --import zh_review.xlsx        # застосувати правки й позначки «OK» (перевіряє плейсхолдери й токени)
    python tools/zh_review.py --status                       # скільки текстів перевірено

Книга: аркуш «Review» — id, українська (джерело), English (для розуміння), 中文 (зараз), 修改 / Correction (нове), OK (x — перекладач
згоден), коментар, де використовується; аркуш «Glossary» — глосарій фінансових термінів; аркуш «README» — інструкція трьома мовами.

Стан перевірки — foilcast/locales/review/zh_CN.json: {id: {"status": "ok"|"fixed", "zh": перевірений текст, "date": …}}.
id — перші 12 символів SHA-1 українського тексту (стабільний, не залежить від порядку). Якщо після перевірки текст у каталозі
змінили — він знову вважається неперевіреним («stale»)."""
import datetime as dt
import hashlib
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
STATE = os.path.join(ROOT, "foilcast", "locales", "review", "zh_CN.json")
GLOSSARY = os.path.join(ROOT, "foilcast", "locales", "GLOSSARY.md")
_PH = re.compile(r"\{[^{}]*\}")
_TOK = re.compile(r"@@[A-Z0-9_]+@@")


def text_id(src):
    return hashlib.sha1(src.encode("utf-8")).hexdigest()[:12]


def load_state(path=STATE):
    if not os.path.isfile(path):
        return {}
    with open(path, encoding="utf-8") as fh:
        return {k: v for k, v in json.load(fh).items() if not k.startswith("_")}


def save_state(state, path=STATE):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    out = {"_comment": "Стан перевірки китайського перекладу носієм мови (tools/zh_review.py). id = sha1(український текст)[:12]."}
    out.update(dict(sorted(state.items())))
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=1)
        fh.write("\n")


def _found():
    import i18n_extract as X
    return X.collect()


def status(found=None, state=None, zh=None):
    """-> {total, reviewed, stale, pct}: перевірено = позначка є І текст у каталозі не змінювався після перевірки."""
    import i18n_extract as X
    found = found if found is not None else _found()
    state = state if state is not None else load_state()
    zh = zh if zh is not None else X.load("zh-CN")
    rev = stale = 0
    for k in found:
        s = state.get(text_id(k))
        if not s:
            continue
        if s.get("zh") == zh.get(k):
            rev += 1
        else:
            stale += 1
    n = len(found)
    return {"total": n, "reviewed": rev, "stale": stale, "pct": (100.0 * rev / n) if n else 0.0}


def check_translation(src, new):
    """Помилки нового перекладу: ті самі плейсхолдери {…} і токени @@…@@, що й у джерелі; не порожній. -> список."""
    errs = []
    if not new.strip():
        errs.append("порожній переклад")
    if sorted(_PH.findall(src)) != sorted(_PH.findall(new)):
        errs.append(f"плейсхолдери {sorted(_PH.findall(src))} ≠ {sorted(_PH.findall(new))}")
    if sorted(_TOK.findall(src)) != sorted(_TOK.findall(new)):
        errs.append(f"токени {sorted(_TOK.findall(src))} ≠ {sorted(_TOK.findall(new))}")
    return errs


HEAD = ["id", "Українська (джерело)", "English", "中文（当前）", "修改 / Correction", "OK（x）", "备注 / Comment", "Де / Where"]
README = [
    ("中文", "请逐行检查“中文（当前）”列。译文正确：在“OK”列填 x。需要修改：在“修改 / Correction”列写新译文（不要填 OK）。"
            "花括号 {…} 和 @@…@@ 是程序占位符，必须原样保留。术语请参照“Glossary”表。完成后把文件交回。"),
    ("English", "Check the column '中文（当前）' row by row. Correct: put x into 'OK'. Needs a change: write the new text into 'Correction'. "
                "Keep {…} and @@…@@ placeholders exactly. Use the 'Glossary' sheet for terms. Return the file when done."),
    ("Українська", "Перекладач перевіряє колонку «中文（当前）». Правильно — x у «OK»; потрібна правка — новий текст у «Correction». "
                   "Плейсхолдери {…} і @@…@@ не змінювати. Потім: python tools/zh_review.py --import <файл>."),
]


def export(path, only_pending=False):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    import i18n_extract as X
    found, state, en, zh = _found(), load_state(), X.load("en"), X.load("zh-CN")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Review"
    ws.append(HEAD)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", start_color="DDEBF7")
    n = 0
    for k, files in found.items():
        tid = text_id(k)
        s = state.get(tid)
        if only_pending and s and s.get("zh") == zh.get(k):
            continue
        ws.append([tid, k, en.get(k, ""), zh.get(k, ""), "", "", "", ", ".join(files[:3])])
        n += 1
    for col, w in zip("ABCDEFGH", (14, 60, 60, 60, 60, 8, 30, 30)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row[1:5]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
        row[4].fill = PatternFill("solid", start_color="FFF2CC")
        row[5].fill = PatternFill("solid", start_color="E2EFDA")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:H{n + 1}"
    g = wb.create_sheet("Glossary")
    with open(GLOSSARY, encoding="utf-8") as fh:
        for line in fh:
            if line.startswith("|") and not set(line.strip()) <= set("|-: "):
                g.append([c.strip() for c in line.strip().strip("|").split("|")])
    for col, w in zip("ABCD", (30, 30, 24, 70)):
        g.column_dimensions[col].width = w
    r = wb.create_sheet("README", 0)
    for lang, text in README:
        r.append([lang, text])
    r.column_dimensions["A"].width, r.column_dimensions["B"].width = 12, 120
    for row in r.iter_rows():
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)
    return n


def import_review(path, reviewer="", dry_run=False):
    """-> {"ok": n, "fixed": n, "errors": [(рядок, id, помилки)], "unknown": n}. Каталог zh_CN і стан перевірки оновлюються."""
    import openpyxl
    import i18n_extract as X
    found, state, zh = _found(), load_state(), X.load("zh-CN")
    by_id = {text_id(k): k for k in found}
    ws = openpyxl.load_workbook(path, read_only=True)["Review"]
    res = {"ok": 0, "fixed": 0, "errors": [], "unknown": 0}
    today = dt.date.today().isoformat()
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or not row[0]:
            continue
        tid = str(row[0]).strip()
        src = by_id.get(tid)
        if src is None:
            res["unknown"] += 1                          # текст зник із програми після експорту
            continue
        corr = str(row[4] or "").strip()
        ok = str(row[5] or "").strip().lower() in ("x", "х", "ok", "✓", "1", "yes", "是", "так")
        note = str(row[6] or "").strip()
        if corr:
            errs = check_translation(src, corr)
            if errs:
                res["errors"].append((i, tid, errs))
                continue
            zh[src] = corr
            state[tid] = {"status": "fixed", "zh": corr, "date": today, "reviewer": reviewer, "comment": note}
            res["fixed"] += 1
        elif ok:
            if not zh.get(src):
                res["errors"].append((i, tid, ["OK без перекладу"]))
                continue
            state[tid] = {"status": "ok", "zh": zh[src], "date": today, "reviewer": reviewer, "comment": note}
            res["ok"] += 1
    if not dry_run:
        X.save("zh-CN", zh)
        save_state(state)
    return res


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    a = list(sys.argv[1:] if argv is None else argv)
    if "--export" in a:
        p = a[a.index("--export") + 1]
        print(f"записано {export(p, '--only-pending' in a)} текстів: {p}")
    elif "--import" in a:
        p = a[a.index("--import") + 1]
        who = a[a.index("--reviewer") + 1] if "--reviewer" in a else ""
        r = import_review(p, who, "--dry-run" in a)
        print(f"OK: {r['ok']}, виправлено: {r['fixed']}, помилок: {len(r['errors'])}, невідомих id: {r['unknown']}")
        for row, tid, errs in r["errors"][:50]:
            print(f"  рядок {row} ({tid}): {'; '.join(errs)}")
        if r["errors"]:
            return 1
    st = status()
    print(f"zh-CN: перевірено носієм мови {st['reviewed']} з {st['total']} ({st['pct']:.1f} %); змінено після перевірки: {st['stale']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
