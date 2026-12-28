"""CLI: той самий engine.run_processing, що й GUI.

python -m foilcast.cli --zalyshky Z.xlsx --spysano S.xlsx --dovidnyk D.xlsx [--zayavky ZA.xlsx] [--out DIR]
              [--only-active] [--settings settings.json] [--subtotals formulas|values] [--today РРРР-ММ-ДД]
Коди виходу: 0 — успіх, 1 — помилка даних/налаштувань, 2 — неочікувана помилка, 3 — скасовано.
"""
import argparse
import logging
import os
import sys
import traceback

from foilcast.engine import VERSION, run_processing, ProcessingError, Cancelled
from foilcast.logsetup import setup_logging
from foilcast.i18n import _L


def _template(a):
    from foilcast.model import templates
    try:
        from foilcast import i18n as _i18n
        a.lang = a.lang or _i18n.report_lang()
        files = templates.export_template(a.template, a.lang, a.fmt, include_orders=not a.no_orders, examples=not a.blank)
    except ValueError as exc:
        print(_L("ПОМИЛКА: {exc}", exc=exc), file=sys.stderr)
        return 1
    print(_L("Шаблон ({a_lang}, {a_fmt}{p1}) створено:", a_lang=a.lang, a_fmt=a.fmt, p1=_L(", без прикладів") if a.blank else ''))
    for f in files:
        print("  " + f)
    if not a.blank:
        print(_L("Увага: рядки-приклади мають коди EX-…; перед формуванням звіту їх треба видалити."))
    return 0


def _pairs(items, p, what):
    out = {}
    for it in items or []:
        k, sep, v = it.partition("=")
        if not sep or not k or not v:
            p.error(_L("{what}: очікується ІМ'Я=ФАЙЛ, отримано «{it}»", what=what, it=it))
        out[k.strip()] = v.strip()
    return out


def _convert(a, p):
    from foilcast import i18n as _i18n
    from foilcast.importers import convert as conv
    if not a.to:
        p.error(_L("--convert потребує --to ПАПКА"))
    paths = _pairs(a.convert, p, "--convert")
    ov = {"input_profile": a.input_profile} if a.input_profile else {}
    imp = {k: v for k, v in (("encoding", a.encoding), ("delimiter", a.delimiter), ("decimal", a.decimal),
                             ("date_order", a.date_order)) if v}
    if imp:
        ov["import"] = imp
    try:
        files, probs = conv.convert(paths, a.to, a.lang or _i18n.report_lang(), a.fmt, ov)
    except Exception as exc:                          # noqa: BLE001 — зрозуміла помилка замість traceback
        print(_L("ПОМИЛКА: {exc}", exc=exc), file=sys.stderr)
        return 1
    print(_L("Створено:"))
    for f in files:
        print("  " + f)
    for pr in probs:
        if pr.kind not in ("ImportFormat",):
            print(f"! [{pr.kind}] {pr.text}")
    return 0


def _map(a, p):
    from foilcast.importers import mapping as M
    from foilcast.model import schema
    tables = _pairs(a.map, p, "--map")
    sources, bad = {}, False
    for ent, path in tables.items():
        if ent not in schema.ENTITIES:
            p.error(_L("--map: невідома таблиця «{ent}» (є: {p1})", ent=ent, p1=', '.join(schema.ENTITIES)))
        try:
            r = M.auto_map(path, ent, a.sheet, {"encoding": a.encoding or "auto", "delimiter": a.delimiter or "auto"})
        except ValueError as exc:
            print(_L("ПОМИЛКА ({ent}): {exc}", ent=ent, exc=exc), file=sys.stderr)
            return 1
        t = r["table"]
        print(_L("\n== {ent}: {p1} · аркуш «{t_sheet}» · заголовок: рядок {p2}{p3}", ent=ent, p1=os.path.basename(path), t_sheet=t.sheet, p2=t.header_row + 1, p3=f' (+{t.header_rows_count - 1})' if t.header_rows_count > 1 else ''))
        by_col = {ci: f for f, ci in r["assignment"].items()}
        for c in r["columns"]:
            f = by_col.get(c.index)
            sg = r["suggestions"].get(f) if f else None
            print(f"  {M.col_letter(c.index):>3}  {c.display[:34]:<34} -> {(f or '—'):<22}" + (f" ({sg.score:.2f}; {sg.reason})" if sg else ""))
        for e in r["errors"]:
            print(f"  ✖ {e}")
        for w_ in r["warnings"]:
            print(f"  ⚠ {w_}")
        bad = bad or bool(r["errors"])
        if not r["errors"]:
            role = schema.ENTITIES[ent].role
            sources[role] = M.build_source(ent, r["columns"], r["assignment"], t.header_row, t.header_rows_count,
                                           sheet=a.sheet or "")
            dr = M.dry_run(path, ent, sources[role], {"encoding": a.encoding or "auto", "delimiter": a.delimiter or "auto"})
            print(_L("  пробне читання: {p1}; рядків: {p2}", p1='OK' if dr['ok'] else _L("ПОМИЛКА ") + dr['error'], p2=dr['rows']))
            bad = bad or not dr["ok"]
    if a.save_profile:
        if bad or not sources:
            print(_L("\nПрофіль НЕ збережено: є помилки зіставлення."), file=sys.stderr)
            return 1
        try:
            prof = M.build_profile(a.save_profile, a.profile_title or a.save_profile, sources)
            path = M.save_profile(prof, overwrite=a.overwrite_profile)
        except ValueError as exc:
            print(_L("\nПОМИЛКА: {exc}", exc=exc), file=sys.stderr)
            return 1
        print(_L("\nПрофіль збережено: {path}\nВикористання: --input-profile {a_save_profile}", path=path, a_save_profile=a.save_profile))
    return 1 if bad else 0


def _inspect(path, sheet, options):
    from foilcast import importers
    r = importers.describe(path, sheet, options, preview_rows=12)
    print(_L("Файл: {path}  ({p1} байт)", path=path, p1=r['size']) if r["size"] is not None else _L("Файл: {path}", path=path))
    if r["error"]:
        print(_L("ПОМИЛКА: {p1}", p1=r['error']), file=sys.stderr)
        return 1
    print(_L("Формат за вмістом: {p1} (розширення {p2})", p1=r['family'], p2=r['extension'] or '—'))
    if r["mismatch"]:
        print(f"! {r['mismatch']}")
    if r["sheets"]:
        print(_L("Аркуші / таблиці: ") + ", ".join(r["sheets"]) + (_L("  (показано: {p1})", p1=r['sheet']) if r["sheet"] else ""))
    if r["encoding"]:
        print(_L("Кодування: {p1}", p1=r['encoding']) + (_L("; роздільник: {p1!r}", p1=r['delimiter']) if r["delimiter"] else ""))
    for n in r["notes"]:
        print(f"! {n}")
    hr = r["header_row"]
    print(_L("Імовірний заголовок: ") + (_L("рядок {p1}, рядків у заголовку: {p2}", p1=hr + 1, p2=r['header_rows_count']) if hr is not None else _L("не визначено")))
    print(_L("Колонок: {p1}. Початок таблиці:", p1=r['columns']))
    for i, row in enumerate(r["preview"], 1):
        print(f"{i:>3} | " + " | ".join(c[:24] for c in row))
    return 0


def main(argv=None):
    from foilcast import i18n as _i18n
    # 5.0: мова — до побудови довідки (тексти --help залежать від неї): --language > FOILCAST_LANG > система > en
    _pre = argparse.ArgumentParser(add_help=False, allow_abbrev=False)
    _pre.add_argument("--language")
    _known, _ = _pre.parse_known_args(argv)
    try:
        _i18n.set_language(_known.language or "auto", "both")
    except ValueError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    p = argparse.ArgumentParser(prog="FoilCast", description=_L("Зведення ТМЦ: Залишки + Списано + Довідник"))
    p.add_argument("--zalyshky", help=_L("файл «Залишки»"))
    p.add_argument("--spysano", help=_L("файл «Списано у виробництво»"))
    p.add_argument("--dovidnyk", help=_L("файл «Довідник ТМЦ»"))
    p.add_argument("--zayavky", help=_L("файл «Заявки та оплати» (необов'язковий)"))
    p.add_argument("--today", help=_L("дата «сьогодні» для правила поставки, РРРР-ММ-ДД (типово — системна)"))
    p.add_argument("--out", help=_L("папка результату (типово output поруч із програмою)"))
    p.add_argument("--settings", help=_L("шлях до settings.json"))
    p.add_argument("--only-active", action="store_true", help=_L("лише позиції із залишком або списанням"))
    p.add_argument("--subtotals", choices=["formulas", "values"])
    p.add_argument("--input-profile", metavar="ID",
                   help=_L("профіль вхідного формату (заголовки файлів): id із foilcast/profiles або "
            "<програма>/profiles; типово — з settings.json, інакше example_ua_two_row"))
    p.add_argument("--material", metavar="ID",
                   help=_L("матеріал профілю (business.materials; у профілі оригінальної установки — lak); типово — основний"))
    p.add_argument("--list-profiles", action="store_true", help=_L("показати доступні профілі вхідного формату й вийти"))
    p.add_argument("--encoding", metavar="ENC", help=_L("кодування CSV/JSON: auto (типово), utf-8, gb18030, cp1251, …"))
    p.add_argument("--delimiter", metavar="CH", help=_L("роздільник CSV: auto (типово), «,», «;», tab, «|»"))
    p.add_argument("--decimal", choices=["auto", ",", "."], help=_L("десятковий роздільник чисел у текстових файлах"))
    p.add_argument("--date-order", choices=["auto", "DMY", "MDY"], help=_L("порядок ДД/ММ у датах виду 05/06/2026"))
    p.add_argument("--language", metavar="LANG", help=_L("мова звіту й повідомлень: auto (мова системи) | uk | en | zh-CN"))
    p.add_argument("--template", metavar=_L("ПАПКА"), help=_L("створити шаблон вхідних даних у папці й вийти (див. --lang, --format, --blank, "
            "--no-orders); наявні файли не перезаписуються"))
    p.add_argument("--lang", default=None, metavar=_L("МОВА"), help=_L("мова заголовків шаблону/експорту: uk | en | zh-CN (типово — мова звіту)"))
    p.add_argument("--format", dest="fmt", default="xlsx", choices=["csv", "xlsx", "ods", "json"],
                   help=_L("формат шаблону/експорту (типово xlsx)"))
    p.add_argument("--blank", action="store_true", help=_L("шаблон без прикладів (лише заголовки)"))
    p.add_argument("--no-orders", action="store_true",
                   help=_L("режим «лише залишки і списання»: без заявок (у шаблоні немає таблиці заявок; файл "
            "заявок ігнорується)"))
    p.add_argument("--convert", metavar=_L("РОЛЬ=ФАЙЛ"), action="append",
                   help=_L("перетворити файл у нейтральний формат (повторюйте для кількох ролей; роль: zalyshky "
            "| spysano | dovidnyk | zayavky); результат — у папку --to; читання за "
            "--input-profile"))
    p.add_argument("--to", metavar=_L("ПАПКА"), help=_L("папка для --convert"))
    p.add_argument("--map", metavar=_L("ТАБЛИЦЯ=ФАЙЛ"), action="append",
                   help=_L("майстер зіставлення колонок: автопідказка для файла; таблиця: stock | consumption | "
            "items | orders (повторюйте); разом з --save-profile ID створює профіль у "
            "<програма>/profiles"))
    p.add_argument("--save-profile", metavar="ID", help=_L("зберегти профіль за результатом --map (id: a-z, 0-9, _)"))
    p.add_argument("--profile-title", metavar=_L("НАЗВА"), default="", help=_L("назва профілю для --save-profile"))
    p.add_argument("--overwrite-profile", action="store_true", help=_L("дозволити перезапис свого профілю (стара копія .bak_…)"))
    p.add_argument("--inspect", metavar=_L("ФАЙЛ"), help=_L("показати, як програма бачить файл (формат за вмістом, аркуші, кодування, "
            "роздільник, початок таблиці, імовірний заголовок), і вийти; нічого не змінює"))
    p.add_argument("--sheet", metavar=_L("АРКУШ"), default="", help=_L("аркуш / таблиця для --inspect"))
    p.add_argument("--unit-default", action="append", metavar=_L("РОЛЬ=ОДИНИЦЯ"),
                   help=_L("одиниця всього файла, якщо в ньому немає колонки одиниці: spysano=t (тонни -> кг, "
            "явно). Ролі: zalyshky, spysano, dovidnyk, zayavky"))
    p.add_argument("--export", metavar="html,csv|none",
                   help=_L("копії звіту без Excel поруч із книгою: html, csv, html,csv (типово з налаштувань) або none"))
    p.add_argument("--export-from", metavar=_L("ФАЙЛ"),
                   help=_L("створити HTML / CSV з готового result.xlsx і вийти (мова — --language, формати — --export)"))
    p.add_argument("--check-office", metavar=_L("ФАЙЛ"),
                   help=_L("перевірити result.xlsx у LibreOffice (якщо встановлено): перерахунок формул, збереження можливостей, і вийти"))
    p.add_argument("--version", action="store_true")
    a = p.parse_args(argv)
    if a.version:
        print(f"FoilCast {VERSION}")
        return 0
    if a.export_from or a.check_office:
        return _export_tools(a, p)
    if a.inspect:
        return _inspect(a.inspect, a.sheet, {"encoding": a.encoding or "auto", "delimiter": a.delimiter or "auto"})
    if a.template:
        return _template(a)
    if a.convert:
        return _convert(a, p)
    if a.map:
        return _map(a, p)
    if a.list_profiles:
        from foilcast.engine import profile
        for pid in profile.available():
            try:
                bad = profile.validate(profile.load(pid), pid)
                print(f"{pid}\t{profile.origin_of(pid)}\t{profile.load(pid).get('title', '')}"
                      + ("" if not bad else _L("\t[НЕПРИДАТНИЙ]")))
            except profile.ProfileError as exc:
                print(_L("{pid}\t{p1}\t[НЕПРИДАТНИЙ: {exc}]", pid=pid, p1=profile.origin_of(pid), exc=exc))
        return 0
    if not (a.zalyshky and a.spysano and a.dovidnyk):
        p.error(_L("потрібні --zalyshky, --spysano і --dovidnyk"))
    log = setup_logging()
    ov = {}
    if a.language:
        ov["language"] = {"report": a.language}
    if a.export:
        fm = _export_formats(a.export, p)
        ov["exports"] = {"html": "html" in fm, "csv": "csv" in fm}
    if a.only_active:
        ov["only_with_activity"] = True
    if a.subtotals:
        ov["subtotals"] = a.subtotals
    if a.today:
        ov["zayavky"] = {"today": a.today}
    if a.no_orders:
        ov["inputs"] = {"orders": "off"}
    if a.input_profile:
        ov["input_profile"] = a.input_profile
    if a.material:
        ov["profile"] = a.material
    imp = {k: v for k, v in (("encoding", a.encoding), ("delimiter", a.delimiter), ("decimal", a.decimal),
                             ("date_order", a.date_order)) if v}
    if imp:
        ov["import"] = imp
    for spec in a.unit_default or []:
        role, _, unit = spec.partition("=")
        if role not in ("zalyshky", "spysano", "dovidnyk", "zayavky") or not unit.strip():
            p.error(_L("--unit-default: очікується РОЛЬ=ОДИНИЦЯ (напр. spysano=t), отримано «{spec}»", spec=spec))
        ov.setdefault("sources", {}).setdefault(role, {})["unit_default"] = unit.strip()
    try:
        res = run_processing({"zalyshky": a.zalyshky, "spysano": a.spysano, "dovidnyk": a.dovidnyk,
                              "zayavky": a.zayavky},
                             a.out, overrides=ov, settings_path=a.settings,
                             progress=lambda pct, m: print(f"{pct:3d}% {m}", flush=True))
    except ProcessingError as exc:
        print(_L("ПОМИЛКА: {exc}", exc=exc), file=sys.stderr)
        log.warning("ProcessingError: %s", exc)
        return 1
    except Cancelled:
        print(_L("Скасовано"), file=sys.stderr)
        return 3
    except Exception as exc:
        logging.getLogger("foilcast").error(_L("Неочікувана помилка:\n%s"), traceback.format_exc())
        print(_L("НЕОЧІКУВАНА ПОМИЛКА ({p1}); подробиці — у logs", p1=type(exc).__name__), file=sys.stderr)
        return 2
    print(_L("Результат: {p1}", p1=res['output_path']))
    print(_L("Позицій: {p1}; місяці: {p2}", p1=res['items'], p2=', '.join(res['months']) or '—'))
    if res.get("zayavky"):
        z = res["zayavky"]
        print(_L("Заявки: партій {p1} ({p2} кодів); сьогодні = {p3:%d.%m.%Y}", p1=z['batches'], p2=z['codes'], p3=z['today']))
    if res["problems"]:
        print(_L("Проблеми: ") + ", ".join(f"{k}={v}" for k, v in res["problems"].items()))
    ex = res.get("exports") or {}
    if ex.get("html"):
        print(_L("HTML: {p1}", p1=ex["html"]))
    for pth in (ex.get("csv") or {}).values():
        print(_L("CSV: {p1}", p1=pth))
    for w in res["warnings"]:
        print("! " + w)
    return 0


def _export_formats(spec, p):
    fm = [x.strip().lower() for x in str(spec).split(",") if x.strip()]
    if fm == ["none"]:
        return ()
    bad = [x for x in fm if x not in ("html", "csv")]
    if bad or not fm:
        p.error(_L("--export: очікується html, csv, html,csv або none; отримано «{spec}»", spec=spec))
    return tuple(fm)


def _export_tools(a, p):
    """--export-from (HTML / CSV із готової книги) і --check-office (LibreOffice)."""
    from foilcast import i18n
    from foilcast.engine import compat, exports
    if a.language:
        i18n.set_language(a.language, "both")
    path = a.export_from or a.check_office
    if not os.path.isfile(path):
        p.error(_L("файл не знайдено: {p1}", p1=path))
    if a.export_from:
        fm = _export_formats(a.export, p) if a.export else ("html", "csv")
        res = exports.export_report(path, fm, out_dir=a.out)
        if res.get("html"):
            print(_L("HTML: {p1}", p1=res["html"]))
        for pth in (res.get("csv") or {}).values():
            print(_L("CSV: {p1}", p1=pth))
        if res.get("unevaluated"):
            print(_L("! не обчислено формул: {p1} (у копіях — порожньо)", p1=res["unevaluated"]))
        return 0
    r = compat.libreoffice_roundtrip(path)
    if not r.get("available"):
        print(_L("LibreOffice не знайдено — перевірка неможлива (NOT RUN)"))
        return 4
    if r.get("failed"):
        print(_L("LibreOffice не зміг відкрити файл: {p1}", p1=r["failed"]))
        return 1
    print(_L("LibreOffice: помилок формул після перерахунку — {p1}", p1=len(r["errors"])))
    for e in r["errors"][:20]:
        print("  ", *e)
    print(_L("Можливості, що зникли після збереження в LibreOffice: {p1}", p1=", ".join(r["lost"]) or "—"))
    print(_L("Копія після LibreOffice: {p1}", p1=r["path"]))
    return 1 if r["errors"] or r["lost"] else 0


if __name__ == "__main__":
    sys.exit(main())
