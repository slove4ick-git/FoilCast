"""Теми (світла / темна / системна) і масштаб інтерфейсу. QSS генерується з токенів."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QGuiApplication, QPalette
from foilcast.i18n import lazy

THEMES = ("system", "light", "dark")
THEME_TITLES = lazy({"system": "Системна", "light": "Світла", "dark": "Темна"}, "ui")
SCALES = (80, 90, 100, 110, 125, 150, 175, 200)
BASE_PT = 10.0

TOKENS = {
    "light": {
        "bg": "#F3F5F9", "surface": "#FFFFFF", "surface2": "#F7F9FC", "border": "#DDE3EC",
        "border_strong": "#C3CCD9", "text": "#1B2333", "muted": "#5F6B7E", "accent": "#2563EB",
        "accent_hover": "#1D4FD8", "accent_text": "#FFFFFF", "accent_soft": "#E6EEFF",
        "ok": "#15803D", "ok_soft": "#E5F6EA", "warn": "#B45309", "warn_soft": "#FFF4E0",
        "err": "#C2271D", "err_soft": "#FDECEA", "input": "#FFFFFF", "sel": "#CFE0FF",
    },
    "dark": {
        "bg": "#14171D", "surface": "#1C2028", "surface2": "#232833", "border": "#2E3441",
        "border_strong": "#3D4555", "text": "#E7EAF0", "muted": "#9AA4B5", "accent": "#4F8CFF",
        "accent_hover": "#6B9EFF", "accent_text": "#0B1220", "accent_soft": "#1E2B45",
        "ok": "#4ADE80", "ok_soft": "#16301F", "warn": "#FBBF24", "warn_soft": "#33290F",
        "err": "#F87171", "err_soft": "#3A1C1C", "input": "#161A21", "sel": "#2A3F66",
    },
}


def system_is_dark():
    try:
        return QGuiApplication.styleHints().colorScheme() == Qt.ColorScheme.Dark
    except Exception:
        pal = QGuiApplication.palette()
        return pal.color(QPalette.Window).lightness() < 128


def resolve(theme):
    if theme == "system":
        return "dark" if system_is_dark() else "light"
    return theme if theme in TOKENS else "light"


def palette_for(t):
    p = QPalette()
    c = lambda k: QColor(t[k])
    p.setColor(QPalette.Window, c("bg"))
    p.setColor(QPalette.WindowText, c("text"))
    p.setColor(QPalette.Base, c("input"))
    p.setColor(QPalette.AlternateBase, c("surface2"))
    p.setColor(QPalette.Text, c("text"))
    p.setColor(QPalette.Button, c("surface"))
    p.setColor(QPalette.ButtonText, c("text"))
    p.setColor(QPalette.Highlight, c("accent"))
    p.setColor(QPalette.HighlightedText, c("accent_text"))
    p.setColor(QPalette.ToolTipBase, c("surface"))
    p.setColor(QPalette.ToolTipText, c("text"))
    p.setColor(QPalette.PlaceholderText, c("muted"))
    p.setColor(QPalette.Link, c("accent"))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        p.setColor(QPalette.Disabled, role, c("muted"))
    return p


def check_icon(color, scale):
    import os
    import tempfile
    from PySide6.QtCore import QPointF
    from PySide6.QtGui import QImage, QPainter, QPen
    size = max(12, round(16 * scale / 100.0 * 2))
    d = os.path.join(tempfile.gettempdir(), "FoilCast_ui")
    os.makedirs(d, exist_ok=True)
    path = os.path.join(d, f"check_{color.strip('#')}_{size}.png")
    if not os.path.isfile(path):
        img = QImage(size, size, QImage.Format_ARGB32)
        img.fill(Qt.transparent)
        p = QPainter(img)
        p.setRenderHint(QPainter.Antialiasing)
        pen = QPen(QColor(color), size * 0.14)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.drawPolyline([QPointF(size * 0.22, size * 0.52), QPointF(size * 0.42, size * 0.72),
                        QPointF(size * 0.78, size * 0.3)])
        p.end()
        img.save(path, "PNG")
    return path.replace(os.sep, "/")


def qss(t, scale, check=""):
    s = scale / 100.0
    px = lambda v: max(1, round(v * s))
    return f"""
* {{ outline: 0; }}
QWidget {{ color: {t['text']}; }}
QMainWindow, QScrollArea, QScrollArea > QWidget > QWidget#page {{ background: {t['bg']}; }}
QToolTip {{ background: {t['surface']}; color: {t['text']}; border: 1px solid {t['border_strong']};
           padding: {px(4)}px {px(6)}px; }}
QFrame#topbar {{ background: {t['surface']}; border-bottom: 1px solid {t['border']}; }}
QLabel#appTitle {{ font-size: {px(17)}pt; font-weight: 600; }}
QLabel#appSub, QLabel.muted, QLabel#muted {{ color: {t['muted']}; }}
QLabel#version {{ color: {t['muted']}; background: {t['surface2']}; border: 1px solid {t['border']};
                 border-radius: {px(9)}px; padding: {px(1)}px {px(8)}px; }}
QFrame#card {{ background: {t['surface']}; border: 1px solid {t['border']}; border-radius: {px(12)}px; }}
QFrame#card[state="ok"] {{ border: 1px solid {t['ok']}; }}
QFrame#card[state="err"] {{ border: 1px solid {t['err']}; }}
QFrame#card[state="warn"] {{ border: 1px solid {t['warn']}; }}
QFrame#card[drag="1"] {{ border: 2px dashed {t['accent']}; background: {t['accent_soft']}; }}
QLabel#cardTitle {{ font-size: {px(11.5)}pt; font-weight: 600; }}
QLabel#roleTag {{ color: {t['muted']}; background: {t['surface2']}; border-radius: {px(8)}px;
                  padding: {px(2)}px {px(7)}px; font-size: {px(8.5)}pt; }}
QLabel#section {{ font-size: {px(10)}pt; font-weight: 600; color: {t['muted']}; letter-spacing: 0px; }}
QLabel#badge {{ background: {t['accent_soft']}; color: {t['accent']}; border-radius: {px(14)}px;
               font-weight: 700; min-width: {px(28)}px; max-width: {px(28)}px;
               min-height: {px(28)}px; max-height: {px(28)}px; }}
QLabel#badge[state="ok"] {{ background: {t['ok_soft']}; color: {t['ok']}; }}
QLabel#badge[state="err"] {{ background: {t['err_soft']}; color: {t['err']}; }}
QLabel#badge[state="warn"] {{ background: {t['warn_soft']}; color: {t['warn']}; }}
QLabel#path {{ color: {t['text']}; }}
QLabel#path[empty="1"] {{ color: {t['muted']}; font-style: italic; }}
QLabel#meta {{ color: {t['muted']}; }}
QLabel#meta[state="err"] {{ color: {t['err']}; }}
QLabel#meta[state="warn"] {{ color: {t['warn']}; }}
QLabel#statValue {{ font-size: {px(18)}pt; font-weight: 600; }}
QLabel#statLabel {{ color: {t['muted']}; }}
QFrame#stat {{ background: {t['surface2']}; border: 1px solid {t['border']}; border-radius: {px(10)}px; }}
QFrame#stat[state="warn"] QLabel#statValue {{ color: {t['warn']}; }}
QFrame#banner {{ border-radius: {px(10)}px; padding: {px(2)}px; }}
QFrame#banner[kind="warn"] {{ background: {t['warn_soft']}; border: 1px solid {t['warn']}; }}
QFrame#banner[kind="err"] {{ background: {t['err_soft']}; border: 1px solid {t['err']}; }}
QFrame#banner[kind="ok"] {{ background: {t['ok_soft']}; border: 1px solid {t['ok']}; }}
QFrame#banner QLabel {{ background: transparent; }}
QFrame#hint {{ background: {t['surface2']}; border: 1px dashed {t['border_strong']}; border-radius: {px(10)}px; }}
QPushButton {{ background: {t['surface']}; border: 1px solid {t['border_strong']}; border-radius: {px(8)}px;
              padding: {px(6)}px {px(14)}px; min-height: {px(20)}px; }}
QPushButton:hover {{ background: {t['surface2']}; border-color: {t['accent']}; }}
QPushButton:pressed {{ background: {t['accent_soft']}; }}
QPushButton:disabled {{ color: {t['muted']}; background: {t['surface2']}; border-color: {t['border']}; }}
QPushButton#primary {{ background: {t['accent']}; color: {t['accent_text']}; border: 1px solid {t['accent']};
                      font-weight: 600; padding: {px(8)}px {px(22)}px; }}
QPushButton#primary:hover {{ background: {t['accent_hover']}; border-color: {t['accent_hover']}; }}
QPushButton#primary:disabled {{ background: {t['border']}; border-color: {t['border']}; color: {t['muted']}; }}
QPushButton#ghost {{ background: transparent; border: 1px solid transparent; color: {t['muted']};
                    padding: {px(4)}px {px(8)}px; }}
QPushButton#ghost:hover {{ color: {t['err']}; background: {t['err_soft']}; }}
QPushButton#link {{ background: transparent; border: none; color: {t['accent']}; padding: {px(2)}px {px(4)}px; }}
QPushButton#link:hover {{ text-decoration: underline; }}
QComboBox {{ background: {t['input']}; border: 1px solid {t['border_strong']}; border-radius: {px(8)}px;
            padding: {px(4)}px {px(10)}px; min-height: {px(20)}px; }}
QComboBox:hover {{ border-color: {t['accent']}; }}
QComboBox QAbstractItemView {{ background: {t['surface']}; border: 1px solid {t['border_strong']};
                              selection-background-color: {t['sel']}; selection-color: {t['text']}; }}
QCheckBox {{ spacing: {px(8)}px; }}
QCheckBox::indicator {{ width: {px(16)}px; height: {px(16)}px; border-radius: {px(4)}px;
                       border: 1px solid {t['border_strong']}; background: {t['input']}; }}
QCheckBox::indicator:hover {{ border-color: {t['accent']}; }}
QCheckBox::indicator:checked {{ background: {t['accent']}; border-color: {t['accent']}; image: url({check}); }}
QCheckBox::indicator:disabled {{ background: {t['surface2']}; border-color: {t['border']}; }}
QProgressBar {{ background: {t['surface2']}; border: 1px solid {t['border']}; border-radius: {px(6)}px;
               min-height: {px(10)}px; max-height: {px(10)}px; text-align: center; color: transparent; }}
QProgressBar::chunk {{ background: {t['accent']}; border-radius: {px(5)}px; }}
QPlainTextEdit {{ background: {t['input']}; border: 1px solid {t['border']}; border-radius: {px(8)}px;
                 padding: {px(6)}px; selection-background-color: {t['sel']}; selection-color: {t['text']};
                 font-family: "Cascadia Mono", "Consolas", monospace; font-size: {px(9)}pt; }}
QToolButton#toggle {{ background: transparent; border: none; color: {t['muted']}; font-weight: 600;
                     padding: {px(2)}px; }}
QToolButton#toggle:hover {{ color: {t['text']}; }}
QScrollBar:vertical {{ background: transparent; width: {px(12)}px; margin: 0; }}
QScrollBar::handle:vertical {{ background: {t['border_strong']}; border-radius: {px(5)}px; min-height: {px(30)}px;
                              margin: {px(2)}px; }}
QScrollBar::handle:vertical:hover {{ background: {t['muted']}; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar:horizontal {{ background: transparent; height: {px(12)}px; }}
QScrollBar::handle:horizontal {{ background: {t['border_strong']}; border-radius: {px(5)}px; margin: {px(2)}px; }}
QToolButton#help {{ background: {t['accent_soft']}; color: {t['accent']}; border: 1px solid {t['border']};
                   border-radius: {px(9)}px; min-width: {px(18)}px; max-width: {px(18)}px; min-height: {px(18)}px;
                   max-height: {px(18)}px; font-weight: 700; padding: 0; }}
QToolButton#help:hover {{ background: {t['accent']}; color: {t['accent_text']}; }}
QLabel#check {{ color: {t['muted']}; }}
QLabel#check[level="ok"] {{ color: {t['ok']}; }}
QLabel#check[level="warn"] {{ color: {t['warn']}; }}
QLabel#check[level="err"] {{ color: {t['err']}; }}
QFrame#kpi {{ background: {t['surface2']}; border: 1px solid {t['border']}; border-radius: {px(12)}px; }}
QFrame#kpi[level="bad"] {{ border: 2px solid {t['err']}; background: {t['err_soft']}; }}
QFrame#kpi[level="warn"] {{ border: 2px solid {t['warn']}; background: {t['warn_soft']}; }}
QFrame#kpi[level="good"] {{ border: 1px solid {t['ok']}; }}
QLabel#kpiTitle {{ color: {t['muted']}; font-weight: 600; }}
QLabel#kpiValue {{ font-size: {px(22)}pt; font-weight: 700; }}
QFrame#kpi[level="bad"] QLabel#kpiValue {{ color: {t['err']}; }}
QFrame#kpi[level="warn"] QLabel#kpiValue {{ color: {t['warn']}; }}
QLabel#kpiSub {{ color: {t['muted']}; }}
QStatusBar {{ background: {t['surface']}; border-top: 1px solid {t['border']}; color: {t['muted']}; }}
QMessageBox {{ background: {t['surface']}; }}

"""


def apply(app, theme, scale):
    """Застосувати тему й масштаб до всього застосунку. Повертає фактичну тему (light/dark)."""
    name = resolve(theme)
    t = TOKENS[name]
    app.setStyle("Fusion")
    app.setPalette(palette_for(t))
    f = QFont(app.font())
    from foilcast.gui import fonts
    families = fonts.families()
    f.setFamilies(families)
    f.setPointSizeF(BASE_PT * scale / 100.0)
    app.setFont(f)
    try:
        check = check_icon(t["accent_text"], scale)
    except Exception:
        check = ""
    app.setStyleSheet(qss(t, scale, check))
    return name


def set_windows_dark_titlebar(widget, dark):
    """Темний заголовок вікна у Windows 10 1809+/11. На інших ОС — нічого."""
    import sys
    if sys.platform != "win32":
        return
    try:
        import ctypes
        hwnd = int(widget.winId())
        value = ctypes.c_int(1 if dark else 0)
        for attr in (20, 19):
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(value),
                                                          ctypes.sizeof(value)) == 0:
                return
    except Exception:
        return
