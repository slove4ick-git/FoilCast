"""Фаза 7: сумісність result.xlsx з LibreOffice / WPS. Без PySide6.

* workbook_features(wb) — які можливості Excel використано в книзі (умовне форматування, групування, діаграми, перевірка даних,
  динамічна область друку, функції `_xlfn.*`, внутрішні гіперпосилання).
* conditions_note(features, exports) — рядок для листа «Умови_обробки»: що може не працювати без Excel і де копії HTML / CSV.
* libreoffice_roundtrip(path) — відкриває книгу в LibreOffice без вікна, перераховує й зберігає копію; -> помилки формул, значення,
  чи збереглися можливості. Для автотесту й tools/check_office_compat.py (LibreOffice має бути встановлено; інакше «недоступний»).

Збереження VBA, зовнішніх зв'язків, Power Query і pivot cache НЕ гарантується й не перевіряється: FoilCast їх не створює."""
import os
import re
import warnings
import shutil
import subprocess
import tempfile

from foilcast.i18n import _L

_XLFN = re.compile(r"_xlfn\.([A-Z0-9.]+)")
FEATURES = ("conditional_formatting", "outline", "charts", "data_validation", "dynamic_print_area", "xlfn", "internal_links", "freeze",
            "subtotal_hidden_in_filter")



def _load_wb(path, **kw):
    """openpyxl без попередження про динамічну область друку (OFFSET): її читає compat.workbook_features із XML."""
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        return openpyxl.load_workbook(path, **kw)


_SUBT = re.compile(r"SUBTOTAL\(\s*(?:9|109)\s*,\s*\$?([A-Z]{1,3})\$?(\d+):\$?[A-Z]{1,3}\$?(\d+)\)", re.I)


def subtotal_hidden_cells(ws):
    """[(клітинка, рядки)] формул SUBTOTAL, чий діапазон містить приховані рядки в межах автофільтра аркуша."""
    if not (ws.auto_filter and ws.auto_filter.ref):
        return []
    m = re.match(r"\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)", ws.auto_filter.ref)
    if not m:
        return []
    a, b = int(m.group(1)), int(m.group(2))
    hidden = {r for r, d in ws.row_dimensions.items() if d.hidden and a < r <= b}
    if not hidden:
        return []
    out = []
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("=") and "SUBTOTAL" in v.upper():
                for mm in _SUBT.finditer(v):
                    rs = hidden & set(range(int(mm.group(2)), int(mm.group(3)) + 1))
                    if rs:
                        out.append((c.coordinate, sorted(rs)))
                        break
    return out


_CELLREF = re.compile(r"(?<![A-Z!$])\$?([A-Z]{1,3})\$?(\d+)(?![\d(])")


def affected_by_hidden_subtotals(ws):
    """Клітинки, значення яких у LibreOffice може відрізнятися від Excel: SUBTOTAL над прихованими рядками у фільтрі та формули аркуша,
    що на них посилаються (транзитивно; лише прямі посилання на клітинки)."""
    bad = {c for c, _r in subtotal_hidden_cells(ws)}
    if not bad:
        return bad
    refs = {}
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and "!" not in c.value:
                refs[c.coordinate] = {a + b for a, b in _CELLREF.findall(c.value)}
    changed = True
    while changed:
        changed = False
        for k, rs in refs.items():
            if k not in bad and rs & bad:
                bad.add(k)
                changed = True
    return bad


def _subtotal_hidden_in_filter(ws):
    return len(subtotal_hidden_cells(ws))


def workbook_features(wb, path=None):
    """openpyxl Workbook -> {можливість: кількість / список}. Лише те, що реально є в книзі. path — файл книги: динамічна область
    друку читається з XML (openpyxl при читанні її відкидає)."""
    f = dict.fromkeys(FEATURES, 0)
    if path:
        import zipfile
        try:
            with zipfile.ZipFile(path) as z:
                xml = z.read("xl/workbook.xml").decode("utf-8", "replace")
            f["dynamic_print_area"] = len(re.findall(r"_xlnm\.Print_Area[^>]*>[^<]*OFFSET\(", xml))
        except (OSError, KeyError, zipfile.BadZipFile):
            pass
    xl = set()
    for ws in wb.worksheets:
        try:
            f["conditional_formatting"] += sum(len(r.rules) for r in ws.conditional_formatting)
        except TypeError:
            f["conditional_formatting"] += len(list(ws.conditional_formatting))
        f["outline"] += sum(1 for d in ws.row_dimensions.values() if d.outline_level) + \
            sum(1 for d in ws.column_dimensions.values() if d.outline_level)
        f["charts"] += len(getattr(ws, "_charts", []))
        f["data_validation"] += len(ws.data_validations.dataValidation) if ws.data_validations else 0
        f["freeze"] += 1 if ws.freeze_panes else 0
        # SUBTOTAL над прихованими (згорнутими) рядками всередині автофільтра: LibreOffice вважає такі рядки відфільтрованими й не
        # підсумовує їх (Excel — підсумовує). Перевірено автотестом phase7: підсумок коду з партіями в LibreOffice = 0, доки групу згорнуто
        f["subtotal_hidden_in_filter"] += _subtotal_hidden_in_filter(ws)
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and "_xlfn." in v:
                    xl.update(_XLFN.findall(v))
                if c.hyperlink is not None and (c.hyperlink.location or str(c.hyperlink.target or "").startswith("#")):
                    f["internal_links"] += 1
    for ws in wb.worksheets:
        pa = getattr(ws, "print_area", None)
        if pa and "OFFSET(" in str(pa).upper():
            f["dynamic_print_area"] += 1
    for holder in [wb] + list(wb.worksheets):
        try:
            names = list(getattr(holder, "defined_names", {}).items())
        except AttributeError:
            names = []
        for name, dn in names:
            if "PRINT_AREA" in str(name).upper() and "OFFSET(" in str(getattr(dn, "attr_text", None) or getattr(dn, "value", "")).upper():
                f["dynamic_print_area"] += 1
    f["xlfn"] = sorted(xl)
    return f


def conditions_note(features, exports=()):
    """Текст рядка «Без Excel» для «Умови_обробки» (мова звіту)."""
    parts = []
    if exports:
        parts.append(_L("поруч із книгою — копії {p1} (читаються без Excel)", p1=" + ".join(x.upper() for x in exports)))
    parts.append(_L("LibreOffice: формули перераховуються без помилок (перевірено автотестом)"))
    lim = []
    if features.get("subtotal_hidden_in_filter"):
        lim.append(_L("підсумки рядків зі згорнутими партіями («+») показують 0 або неповну суму, доки групу не розгорнуто "
                      "(LibreOffice не підсумовує приховані рядки в межах фільтра) — розгорніть групи або дивіться HTML / CSV"))
    if features.get("dynamic_print_area"):
        lim.append(_L("динамічна область друку «Плану оплат» (OFFSET) може не застосовуватись — друкуйте виділений діапазон"))
    if features.get("xlfn"):
        lim.append(_L("нові функції Excel ({p1}) можуть показати помилку", p1=", ".join(features["xlfn"])))
    if features.get("charts"):
        lim.append(_L("вигляд діаграм може відрізнятися"))
    if features.get("conditional_formatting") or features.get("outline"):
        lim.append(_L("кольори умовного форматування і групування рядків не перевірялись візуально"))
    if lim:
        parts.append(_L("обмеження: {p1}", p1="; ".join(lim)))
    parts.append(_L("WPS Office: не перевірено (ручна перевірка)"))
    return ". ".join(parts)


def soffice_path():
    for n in ("soffice", "libreoffice", "soffice.exe"):
        p = shutil.which(n)
        if p:
            return p
    for env in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):     # стандартні теки встановлення Windows (без зашитих дисків)
        base = os.environ.get(env)
        if base:
            p = os.path.join(base, "LibreOffice", "program", "soffice.exe")
            if os.path.isfile(p):
                return p
    return None


def libreoffice_roundtrip(path, timeout=240):
    """-> {"available": bool, "path": копія після LibreOffice, "errors": [(аркуш, клітинка, значення)], "features_before",
    "features_after", "lost": [можливості, що зникли]}. Книга користувача не змінюється (копія в тимчасовій папці)."""
    import openpyxl
    so = soffice_path()
    if not so:
        return {"available": False}
    work = tempfile.mkdtemp(prefix="foilcast_lo_")
    out = os.path.join(work, "out")
    prof = "file:///" + os.path.join(work, "profile").replace("\\", "/").lstrip("/")
    try:
        subprocess.run([so, f"-env:UserInstallation={prof}", "--headless", "--norestore", "--convert-to", "xlsx", "--outdir", out, path],
                       check=True, timeout=timeout, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except (subprocess.SubprocessError, OSError) as exc:
        return {"available": True, "failed": f"{type(exc).__name__}: {exc}"}
    conv = os.path.join(out, os.path.basename(path))
    if not os.path.isfile(conv):
        return {"available": True, "failed": "no output"}
    wbv = _load_wb(conv, data_only=True)
    errors = [(ws.title, c.coordinate, c.value) for ws in wbv.worksheets for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and re.match(r"^(#[A-Z/0!?]+|Err:\d+)", c.value)]
    before = workbook_features(_load_wb(path), path)
    after = workbook_features(_load_wb(conv), conv)
    lost = [k for k in ("conditional_formatting", "outline", "charts", "data_validation", "dynamic_print_area", "freeze")
            if before.get(k) and not after.get(k)]
    return {"available": True, "path": conv, "errors": errors, "features_before": before, "features_after": after, "lost": lost,
            "workdir": work}
