"""Шрифти GUI: вбудована підмножина Noto Sans SC (OFL 1.1, assets/fonts) — запасний шрифт для китайського тексту.

Qt сам підбирає системний CJK-шрифт, коли він є; вбудований гарантує відображення на ПК без нього (напр. мінімальна збірка Windows /
Wine / контейнер). Файл — змінена підмножина, ліцензія — assets/fonts/FONT-LICENSE.md."""
import logging
import os

from foilcast.gui.extras import resource

log = logging.getLogger("foilcast")
FONT_FILE = ("assets", "fonts", "NotoSansSC-Subset-Regular.otf")
FAMILY = "FoilCast Noto Sans SC"
_installed = {"id": None}


def install(app=None):
    """Додає шрифт до застосунку. -> назва родини або None (файла немає / не завантажився)."""
    from PySide6.QtGui import QFontDatabase
    if _installed["id"] is not None:
        return FAMILY
    path = resource(*FONT_FILE)
    if not os.path.isfile(path):
        log.warning("Вбудований CJK-шрифт не знайдено: %s", path)
        return None
    fid = QFontDatabase.addApplicationFont(path)
    if fid < 0:
        log.warning("Вбудований CJK-шрифт не завантажено: %s", path)
        return None
    _installed["id"] = fid
    return (QFontDatabase.applicationFontFamilies(fid) or [FAMILY])[0]


def families():
    """Родини для QFont.setFamilies: системні, далі CJK (системні та вбудований як запасний)."""
    return ["Segoe UI Variable Text", "Segoe UI", "Inter", "Noto Sans", "DejaVu Sans", "Microsoft YaHei UI", "PingFang SC",
            "Noto Sans CJK SC", FAMILY]
