"""CJK-шрифт для HTML-документів FoilCast (план фази 5, п. 5): вбудовування підмножини Noto Sans SC (OFL 1.1) у сторінку.

Без PySide6. HTML-сторінка з цим CSS показує китайський текст навіть на ПК без китайського шрифту і без доступу до мережі
(шрифт — data: URI, зовнішніх запитів немає). Використовується звітом перевірки мов (`--lang-check`) і буде використаний HTML-звітом
(фаза 7). Ліцензія шрифту — assets/fonts/FONT-LICENSE.md (її примітка додається в CSS-коментар)."""
import base64
import html
import os
import sys

FAMILY = "FoilCast Noto Sans SC"
FONT_FILE = ("assets", "fonts", "NotoSansSC-Subset-Regular.otf")
# системні шрифти — першими (менше байтів на екрані, рідний вигляд); вбудований — запасний для китайських символів
FONT_STACK = ('"Segoe UI", "Noto Sans", "DejaVu Sans", Arial, "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", '
              f'"{FAMILY}", sans-serif')
LICENSE_NOTE = ("FoilCast Noto Sans SC — modified subset of Noto Sans CJK SC, (c) 2014-2021 Adobe; "
                "SIL Open Font License 1.1, https://openfontlicense.org")


def font_path():
    """Шлях до вбудованого шрифту: поруч із програмою (PyInstaller: _MEIPASS) або в корені вихідного коду."""
    roots = [getattr(sys, "_MEIPASS", None), os.path.dirname(os.path.abspath(sys.executable)) if getattr(sys, "frozen", False) else None,
             os.path.dirname(os.path.dirname(os.path.abspath(__file__)))]
    for r in roots:
        if r:
            p = os.path.join(r, *FONT_FILE)
            if os.path.isfile(p):
                return p
    return None


def font_face_css(embed=True):
    """CSS @font-face для вбудованого шрифту. embed=True — шрифт у data: URI (сторінка автономна); False — посилання на файл поруч.
    Немає файла шрифту — порожній рядок (сторінка все одно відкриється із системними шрифтами)."""
    p = font_path()
    if not p:
        return ""
    if embed:
        with open(p, "rb") as fh:
            src = "url(data:font/otf;base64," + base64.b64encode(fh.read()).decode("ascii") + ') format("opentype")'
    else:
        src = 'url("' + os.path.basename(p) + '") format("opentype")'
    return (f"/* {LICENSE_NOTE} */\n@font-face {{ font-family: \"{FAMILY}\"; src: {src}; font-weight: 400; font-style: normal; "
            "font-display: swap; }\n")


def html_lang(lang):
    """Значення атрибута lang для <html> (BCP 47)."""
    return {"zh-CN": "zh-Hans-CN", "uk": "uk", "en": "en"}.get(lang, lang or "en")


def page(title, body_html, lang="en", embed_font=True, extra_css=""):
    """Повна автономна HTML-сторінка (UTF-8, вбудований шрифт, без зовнішніх ресурсів). body_html — уже екранований HTML."""
    css = font_face_css(embed_font) + (
        f"body {{ font-family: {FONT_STACK}; margin: 24px; color: #1f2328; }}\n"
        "table { border-collapse: collapse; } td, th { border: 1px solid #d0d7de; padding: 4px 8px; text-align: left; vertical-align: top; }\n"
        "th { background: #f6f8fa; } .pass { color: #1a7f37; } .fail { color: #c2271d; font-weight: 600; } img { max-width: 100%; border: 1px solid #d0d7de; }\n"
        + extra_css)
    return (f'<!DOCTYPE html>\n<html lang="{html_lang(lang)}">\n<head>\n<meta charset="utf-8">\n<title>{html.escape(title)}</title>\n'
            f"<style>\n{css}</style>\n</head>\n<body>\n{body_html}\n</body>\n</html>\n")
