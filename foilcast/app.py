"""Точка входу GUI (PySide6). Уся бізнес-логіка — engine.run_processing (той самий виклик, що й у CLI)."""
import logging
import sys

from foilcast.engine import VERSION
from foilcast.engine.settings import app_root
from foilcast.logsetup import setup_logging


def main():
    setup_logging()
    log = logging.getLogger("foilcast")
    log.info("Запуск GUI v%s, root=%s", VERSION, app_root())
    # 5.0: мови визначаються ДО імпорту вікон (тексти вікон створюються при побудові)
    from foilcast import i18n
    from foilcast.gui import prefs
    _ui = prefs.load()
    i18n.set_language(_ui.get("ui_language", "auto"), "ui")
    i18n.set_language(_ui.get("report_language", "auto"), "report")
    log.info("Мова: інтерфейс=%s, звіт=%s", i18n.ui_lang(), i18n.report_lang())
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QGuiApplication
    from PySide6.QtWidgets import QApplication

    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    app.setApplicationName("FoilCast")
    from foilcast.gui.extras import app_icon
    from foilcast.gui import fonts
    fonts.install(app)
    app.setWindowIcon(app_icon())
    if sys.platform == "win32":  # окрема іконка на панелі завдань (а не іконка python.exe)
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("FoilCast.FoilCast")
        except Exception:
            pass
    from foilcast.gui.main_window import MainWindow
    w = MainWindow(app)
    w.show()
    return app.exec()


def run(argv=None):
    """Розбір службових ключів (--selftest, --cli, --version) і запуск GUI."""
    argv = list(sys.argv[1:] if argv is None else argv)
    if "--selftest" in argv:
        # самоперевірка без вікна (синтетичні дані); звіт — logs/selftest_*.txt, код виходу 0 / 1
        from foilcast.engine import selfcheck
        return selfcheck.main(argv)
    if "--lang-check" in argv:
        # перевірка мов на цьому ПК: вікна кожною мовою, гліфи китайських символів, обрізані тексти; звіт — logs/lang_check_*/
        setup_logging()
        from PySide6.QtWidgets import QApplication
        app = QApplication.instance() or QApplication(sys.argv)
        from foilcast.gui import langcheck
        return langcheck.main(argv)
    if "--cli" in argv or "--version" in argv:
        from foilcast import cli
        return cli.main([a for a in argv if a != "--cli"])
    return main()


if __name__ == "__main__":
    sys.exit(run())
