"""Фаза 7: відкриття файла на потрібному рядку — за інтерфейсом, без Qt (план, п. 4).

* WindowsExcelOpener — Windows: Excel через COM (PowerShell -Command, без .ps1): аркуш і рядок активуються.
* DefaultOpener — інші системи (і Windows без Excel / PowerShell): файл відкривається програмою за замовчуванням
  (os.startfile / open / xdg-open), а адреса «Аркуш!A12» повертається для буфера обміну — нешкідливий відкат.
Вибір — get_opener(); для тестів і інших ОС — set_opener(). Результат — OpenResult(ok, message, clipboard)."""
import logging
import os
import shutil
import subprocess
import sys

from foilcast.i18n import _U

log = logging.getLogger("foilcast")


class OpenResult:
    def __init__(self, ok, message, clipboard=None, method=""):
        self.ok, self.message, self.clipboard, self.method = ok, message, clipboard, method

    def __repr__(self):
        return f"OpenResult({self.ok!r}, {self.message!r}, clipboard={self.clipboard!r}, method={self.method!r})"


def address(sheet=None, row=None):
    addr = f"A{int(row)}" if row else "A1"
    return addr, (f"{sheet}!{addr}" if sheet else addr)


class Opener:
    """Інтерфейс: open_at(path, sheet=None, row=None) -> OpenResult."""
    name = "base"

    def open_at(self, path, sheet=None, row=None):
        raise NotImplementedError


class DefaultOpener(Opener):
    """Відкриває файл програмою за замовчуванням і повертає адресу для буфера обміну (без переходу до рядка)."""
    name = "default"

    def __init__(self, launcher=None, platform=None):
        self.platform = platform or sys.platform
        self.launcher = launcher                # для тестів: f(path) замість справжнього запуску

    def _launch(self, path):
        if self.launcher:
            return self.launcher(path)
        if self.platform.startswith("win"):
            os.startfile(path)                  # noqa: S606 — шлях з результатів програми
        elif self.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            tool = shutil.which("xdg-open") or shutil.which("gio")
            if not tool:
                raise OSError("xdg-open")
            subprocess.Popen([tool] + (["open"] if tool.endswith("gio") else []) + [path])
        return True

    def open_at(self, path, sheet=None, row=None):
        if not path or not os.path.isfile(path):
            return OpenResult(False, _U("файл не знайдено"), None, self.name)
        addr, full = address(sheet, row)
        try:
            self._launch(path)
            opened = True
        except Exception as exc:                # noqa: BLE001 — немає програми для xlsx: лише адреса
            log.warning("open: %s", exc)
            opened = False
        msg = (_U("відкрито {p1}; перейдіть до {addr} (адресу скопійовано)", p1=os.path.basename(path), addr=full) if opened else
               _U("не вдалося відкрити {p1}; адресу {addr} скопійовано, шлях: {p2}", p1=os.path.basename(path), addr=full, p2=path))
        return OpenResult(opened, msg, full, self.name)


def _ps_quote(s):
    return "'" + str(s).replace("'", "''") + "'"


class WindowsExcelOpener(Opener):
    """Excel через COM: книга відкривається (або активується вже відкрита), аркуш і рядок вибираються. Немає Excel / PowerShell —
    відкат на DefaultOpener."""
    name = "excel_com"

    def __init__(self, runner=None, fallback=None):
        self.runner = runner or self._run
        self.fallback = fallback or DefaultOpener()

    @staticmethod
    def _run(args, timeout=8):
        """-> код завершення PowerShell (0 — книгу відкрито й рядок вибрано). Довше timeout (Excel ще запускається) — успіх; помилка COM / немає Excel повертається за 1–3 с."""
        try:
            return subprocess.run(args, timeout=timeout, capture_output=True,
                                  creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).returncode
        except subprocess.TimeoutExpired:
            return 0

    @staticmethod
    def command(path, sheet=None, row=None):
        addr, _full = address(sheet, row)
        sh = f"$wb.Worksheets.Item({_ps_quote(sheet)}).Activate();" if sheet else ""
        return ("$ErrorActionPreference='Stop';"
                "try{$x=[Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')}"
                "catch{$x=New-Object -ComObject Excel.Application};$x.Visible=$true;"
                f"$p={_ps_quote(os.path.abspath(path))};$wb=$null;"
                "foreach($w in $x.Workbooks){if($w.FullName -eq $p){$wb=$w}};"
                "if(-not $wb){$wb=$x.Workbooks.Open($p)};$wb.Activate();" + sh +
                f"$x.Goto($x.ActiveSheet.Range('{addr}'),$true);$x.ActiveWindow.Activate()")

    def open_at(self, path, sheet=None, row=None):
        if not path or not os.path.isfile(path):
            return OpenResult(False, _U("файл не знайдено"), None, self.name)
        addr, full = address(sheet, row)
        try:
            rc = self.runner(["powershell", "-NoProfile", "-NonInteractive", "-Command", self.command(path, sheet, row)])
            if isinstance(rc, int) and rc != 0:     # немає Excel / COM-помилка — відкат, а не «відкрито»
                raise OSError(f"powershell exit {rc}")
            return OpenResult(True, _U("відкрито {p1}", p1=os.path.basename(path)) + (_U(", аркуш «{sheet}»", sheet=sheet) if sheet else "")
                              + f", {addr}", full, self.name)
        except Exception as exc:                # noqa: BLE001
            log.warning("open_in_excel: %s", exc)
            return self.fallback.open_at(path, sheet, row)


_current = {"opener": None}


def get_opener():
    if _current["opener"] is None:
        _current["opener"] = WindowsExcelOpener() if sys.platform.startswith("win") and shutil.which("powershell") else DefaultOpener()
    return _current["opener"]


def set_opener(opener):
    _current["opener"] = opener


def open_at(path, sheet=None, row=None):
    return get_opener().open_at(path, sheet, row)
