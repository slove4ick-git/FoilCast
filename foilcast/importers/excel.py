"""Адаптери Excel: XLSX/XLSM (openpyxl) і XLS (xlrd). Лише ЗБЕРЕЖЕНІ значення клітинок: формули не обчислюються;
формула без кешу дає None (engine позначає це як NoFormulaCache — значення невідоме, а не 0).

Файл відкривається через файловий об'єкт: розширення не впливає на читання (напр. .xlsx, збережений як .xls)."""
from .textfile import ImportError_
from foilcast.i18n import _L


def load_xlsx(path, sheet_name=""):
    import openpyxl
    try:
        with open(path, "rb") as fh:
            wb = openpyxl.load_workbook(fh, data_only=True, read_only=False, keep_links=False)
    except ImportError_:
        raise
    except Exception as exc:                                 # пошкоджений архів, зашифрований файл тощо
        raise ImportError_(_L("XLSX не відкрито ({p1}): файл пошкоджений або зашифрований", p1=type(exc).__name__)) from exc
    try:
        names = wb.sheetnames
        if sheet_name:
            if sheet_name not in names:
                raise ImportError_(_L("Лист «{sheet_name}» не знайдено. Є: {p1}", sheet_name=sheet_name, p1=', '.join(names)))
            ws = wb[sheet_name]
        else:
            ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        merged = [(m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1) for m in ws.merged_cells.ranges]
        return {"rows": rows, "title": ws.title, "merged": merged, "meta": {"format": "xlsx", "notes": [], "sheets": names}}
    finally:
        wb.close()


def sheet_names_xlsx(path):
    import openpyxl
    with open(path, "rb") as fh:
        wb = openpyxl.load_workbook(fh, read_only=True, data_only=True, keep_links=False)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()


def _open_xls(path, formatting=True):
    try:
        import xlrd
    except ImportError as exc:
        raise ImportError_(_L("Для .xls потрібен пакет xlrd (встановлюється 01_install_dependencies.bat)")) from exc
    try:
        return xlrd.open_workbook(path, formatting_info=formatting)
    except Exception:
        try:
            return xlrd.open_workbook(path)
        except Exception as exc:
            raise ImportError_(_L("XLS не відкрито ({p1}): файл пошкоджений або захищений паролем", p1=type(exc).__name__)) from exc


def load_xls(path, sheet_name=""):
    import xlrd
    book = _open_xls(path)
    names = book.sheet_names()
    if sheet_name:
        if sheet_name not in names:
            raise ImportError_(_L("Лист «{sheet_name}» не знайдено. Є: {p1}", sheet_name=sheet_name, p1=', '.join(names)))
        sh = book.sheet_by_name(sheet_name)
    else:
        sh = book.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        row = []
        for c in range(sh.ncols):
            cell = sh.cell(r, c)
            t = cell.ctype
            if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                row.append(None)
            elif t == xlrd.XL_CELL_DATE:
                try:
                    row.append(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode))
                except Exception:
                    row.append(cell.value)
            elif t == xlrd.XL_CELL_NUMBER:
                v = cell.value
                row.append(int(v) if float(v).is_integer() else v)
            elif t == xlrd.XL_CELL_BOOLEAN:
                row.append(bool(cell.value))
            elif t == xlrd.XL_CELL_ERROR:
                row.append("#ERROR")
            else:
                row.append(cell.value)
        rows.append(row)
    merged = [(r1, c1, r2 - 1, c2 - 1) for (r1, r2, c1, c2) in getattr(sh, "merged_cells", [])]
    return {"rows": rows, "title": sh.name, "merged": merged, "meta": {"format": "xls", "notes": [], "sheets": names}}


def sheet_names_xls(path):
    return list(_open_xls(path, formatting=False).sheet_names())
