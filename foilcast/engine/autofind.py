"""Пошук файлів у папці й вибір найсвіжішого набору за датою даних, коли вона доступна."""
import datetime as dt
import logging
import os

from foilcast.importers import AUTO_EXT as EXCEL_EXT      # XLSX/XLS + CSV/TSV/JSON/ODS (назва збережена для сумісності)

from .detect import detect_role, roles_in_file
from foilcast.i18n import _L

log = logging.getLogger("foilcast")


def find_latest(folder, settings=None, max_files=60):
    """-> {"roles": {role: path}, "skipped": [(path, причина)], "scanned": n}.

    Для кожної ролі береться найновіший за датою даних файл; якщо дату даних не знайдено —
    за датою зміни файла. Кандидати з іншими ролями або старішими даними — у skipped.
    Тимчасові файли Excel (~$…) і файли з output/ ігноруються."""
    out = {"roles": {}, "skipped": [], "scanned": 0, "selected": {}, "candidates": {}, "profile_hint": None}
    if not folder or not os.path.isdir(folder):
        return out
    files = []
    for name in os.listdir(folder):
        p = os.path.join(folder, name)
        if name.startswith("~$") or not name.lower().endswith(EXCEL_EXT) or not os.path.isfile(p):
            continue
        try:
            modified = os.path.getmtime(p)
        except OSError:
            continue
        files.append((modified, p))
    files.sort(reverse=True)
    grouped = {}
    for _mt, p in files[:max_files]:
        out["scanned"] += 1
        multi = roles_in_file(p)                      # книга/пакет нейтрального формату: одразу кілька ролей
        if multi:
            out["profile_hint"] = "foilcast_native"
            for r_ in multi:
                grouped.setdefault(r_, []).append({"path": p, "modified": _mt, "why": _L("аркуш «{p1}» (нейтральний формат)", p1=multi[r_])})
            continue
        role, why = detect_role(p, settings)
        if role is None:
            out["skipped"].append((p, why))
        else:
            grouped.setdefault(role, []).append({"path": p, "modified": _mt, "why": why})

    # 1.31.0: заявки фольги й лаків — окремі ролі «zayavky» / «zayavky_lak» (режим «Обидва»)
    if grouped.get("zayavky"):
        from .zayavky_file import detect_profile
        foil, lak = [], []
        for c in grouped["zayavky"]:
            (lak if detect_profile(c["path"]) == "lak" else foil).append(c)
        grouped.pop("zayavky")
        if foil:
            grouped["zayavky"] = foil
        if lak:
            grouped["zayavky_lak"] = lak
    for role, candidates in grouped.items():
        if len(candidates) > 1:
            from .precheck import check as precheck_file
            for candidate in candidates:
                try:
                    prole = "zayavky" if role == "zayavky_lak" else role
                    result = precheck_file({prole: candidate["path"]}, settings).get(prole, {})
                except Exception:
                    log.warning("autofind precheck failed for %s", candidate["path"], exc_info=True)
                    result = {}
                candidate["data_date"] = result.get("data_date")
                candidate["date_source"] = result.get("date_source", "")
                candidate["info"] = result.get("info", "")
        for candidate in candidates:
            modified_date = dt.date.fromtimestamp(candidate["modified"])
            candidate["rank_date"] = candidate.get("data_date") or modified_date
            candidate["has_data_date"] = candidate.get("data_date") is not None
        candidates.sort(key=lambda c: (c["has_data_date"], c["rank_date"], c["modified"]), reverse=True)
        selected = candidates[0]
        selected["selection_basis"] = (
            _L("дата даних: {p1:%d.%m.%Y}", p1=selected['data_date']) if selected["has_data_date"]
            else _L("дата зміни файла: {p1:%d.%m.%Y %H:%M}", p1=dt.datetime.fromtimestamp(selected['modified']))
        )
        out["roles"][role] = selected["path"]
        out["selected"][role] = selected
        out["candidates"][role] = candidates
        for candidate in candidates[1:]:
            if candidate["has_data_date"] and selected["has_data_date"]:
                reason = (_L("не вибрано: дата даних {p1:%d.%m.%Y} старіша за {p2:%d.%m.%Y}", p1=candidate['data_date'], p2=selected['data_date']))
            elif candidate["has_data_date"] != selected["has_data_date"]:
                reason = _L("не вибрано: дату даних не вдалося визначити")
            else:
                reason = _L("не вибрано: файл має старішу дату зміни")
            out["skipped"].append((candidate["path"], reason))
    return out
