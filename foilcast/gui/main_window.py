"""Головне вікно: картки файлів (вибір / перетягування / автовизначення ролі), запуск, результат."""
import datetime as dt
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback

from PySide6.QtCore import QObject, QRunnable, Qt, QThread, QThreadPool, QTimer, QUrl, Signal, Slot
from PySide6.QtGui import QDesktopServices, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QMainWindow, QMenu,
    QMessageBox, QPlainTextEdit, QProgressBar, QPushButton, QScrollArea, QSizePolicy, QToolButton, QVBoxLayout,
    QWidget,
)

from foilcast.engine import VERSION, run_processing, ProcessingError, Cancelled
from foilcast.engine.processor import PROBLEM_TITLES
from foilcast.engine import problem_info
from foilcast.engine import terms
from foilcast.engine.detect import assign_roles, validate_role
from foilcast.engine.terms import is_serious
from foilcast.engine.settings import app_root
from foilcast.engine import updates as UPD
from foilcast.engine import precheck, autofind
from . import prefs, theme
from .extras import BigStat, HelpButton, SettingsDialog, app_icon, money
from .precheck_dialog import PrecheckDialog, open_in_excel
from foilcast.engine import summary as run_summary
from foilcast.engine import profile as input_profiles
from foilcast.engine.settings import activate_profile as S_activate
from foilcast.engine.profile import uses_legacy_orders_workbook as S_profile_legacy
from foilcast import i18n as _i18n
from foilcast.i18n import _U
from foilcast.i18n import lazy

log = logging.getLogger("foilcast")
from foilcast.importers import AUTO_EXT as EXCEL_EXT        # XLSX/XLS + CSV/TSV/JSON/ODS (назва збережена)
def table_filter():
    return _U("Таблиці (*.xlsx *.xlsm *.xls *.csv *.tsv *.txt *.json *.ods *.html *.htm *.xml);;Усі файли (*)")



# (роль, назва картки, підказка, обов'язковий)
SOURCES = lazy([
    ("zalyshky", "Залишки", "Остатки по складах · заголовок у рядках 1–2 · склади одного коду сумуються", True),
    ("spysano", "Списано у виробництво", "Учетные операции · заголовок у рядку 5 · суми по місяцях", True),
    ("dovidnyk", "Довідник ТМЦ", "Номенклатура · заголовок у рядку 4 · ціна, валюта, дні", True),
    ("zayavky", "Заявки та оплати",
     "Необов'язковий · зведена таблиця по заявках · заголовок у рядку 2 · партії зводяться в рядок позиції", False),
    ("zayavky_lak", "Заявки лаків", "Для режиму «Обидва» · файл заявок лаків (післяоплата, EUR)", False),
], "ui")
CARD_ROLE = {"zayavky_lak": "zayavky"}      # 1.31.0: роль файла для перевірки заголовків
REQUIRED = tuple(s[0] for s in SOURCES if s[3])
PROFILES = lazy((("foil", "Фольга"), ("lak", "Лаки"), ("both", "Обидва")), "ui")


def _profile_titles():
    """{ідентифікатор матеріалу: назва мовою інтерфейсу} (ідентифікатори не перекладаються, навіть у псевдолокалі)."""
    return {raw[0]: PROFILES[i][1] for i, raw in enumerate(PROFILES._data)}


CARD_HELP = lazy({
    "zalyshky": "Звіт @@ERP@@ «Остатки по складах» (Excel). Звідси — скільки матеріалу лежить на складі зараз, резерв і "
                "вільний залишок. Якщо один код на кількох складах — програма підсумує.",
    "spysano": "Звіт @@ERP@@ «Учетные операции» — списання у виробництво. Звідси — скільки матеріалу витрачаємо щомісяця; "
               "на цьому будується прогноз закупівель.",
    "dovidnyk": "Номенклатура @@ERP@@ (довідник ТМЦ): назви, групи (папки), ціна продажна, дні з останнього руху.",
    "zayavky": "Ваш файл «Заявки та оплати»: заявки постачальнику, аванси, дати. Необов'язковий — без нього звіт буде "
               "лише про склад і списання, без оплат і станів «у дорозі».",
    "zayavky_lak": "Файл заявок лаків. Потрібен у режимі «Обидва»: програма сформує звіт фольги, звіт лаків і спільний "
                   "план оплат.",
}, "ui")


def _lbl_help(text, help_text):
    box = QHBoxLayout()
    box.setSpacing(6)
    box.addWidget(QLabel(text))
    box.addWidget(HelpButton(help_text))
    box.addStretch(1)
    return box


def repolish(w):
    w.style().unpolish(w)
    w.style().polish(w)
    w.update()


def human_size(n):
    units = (_U("Б"), _U("КБ"), _U("МБ"), _U("ГБ"))
    for i, unit in enumerate(units):
        if n < 1024 or i == len(units) - 1:
            return f"{n:.0f} {unit}" if i == 0 else f"{n:.1f} {unit}"
        n /= 1024.0
    return str(n)


class Worker(QObject):
    progress = Signal(int, str)
    done = Signal(dict)
    failed = Signal(str)
    cancelled = Signal()

    def __init__(self, paths, out_dir, overrides, jobs=None):
        super().__init__()
        self.paths, self.out_dir, self.overrides = paths, out_dir, overrides
        # 1.31.0: jobs — [(назва, paths, overrides)]; «Обидва» — фольга, потім лаки (спільний план оплат — у другому)
        self.jobs = jobs or [("", paths, overrides)]
        self.cancel_event = threading.Event()

    @Slot()
    def run(self):
        try:
            runs = []
            n = len(self.jobs)
            for i, (label, paths, ov) in enumerate(self.jobs):
                pre = f"{label}: " if label else ""
                res = run_processing(paths, self.out_dir, overrides=ov,
                                     progress=lambda p, m, i=i, pre=pre: self.progress.emit(
                                         int((i * 100 + p) / n), pre + m),
                                     cancel=self.cancel_event)
                res.get("stats", {}).pop("item_values", None)
                res["_label"] = label
                runs.append(res)
            res = dict(runs[0])
            res["_runs"] = runs
            res["payplan_summary"] = runs[-1].get("payplan_summary") or runs[0].get("payplan_summary")
            self.done.emit(res)
        except Cancelled:
            self.cancelled.emit()
        except ProcessingError as exc:
            log.warning("ProcessingError: %s", exc)
            self.failed.emit(str(exc))
        except Exception as exc:
            log.error("Неочікувана помилка:\n%s", traceback.format_exc())
            self.failed.emit(_U("Неочікувана помилка ({p1}). Подробиці — у папці logs.", p1=type(exc).__name__))


class UpdateJobSignals(QObject):
    done = Signal(object)
    failed = Signal(str, bool)
    finished = Signal()


class UpdateJob(QRunnable):
    def __init__(self, operation, show_errors):
        super().__init__()
        self.operation = operation
        self.show_errors = show_errors
        self.signals = UpdateJobSignals()

    @Slot()
    def run(self):
        try:
            self.signals.done.emit(self.operation())
        except Exception as exc:
            log.exception("Помилка автооновлення")
            self.signals.failed.emit(str(exc), self.show_errors)
        finally:
            self.signals.finished.emit()


class Card(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("card")
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(16, 14, 16, 14)
        self.lay.setSpacing(10)


class FileCard(Card):
    """Картка ролі файла. Приймає перетягнутий Excel-файл; кілька файлів — до вікна (авторолі)."""
    changed = Signal()
    multi_drop = Signal(list)

    def __init__(self, index, sid, title, hint, required=True, parent=None):
        super().__init__(parent)
        self.lay.setContentsMargins(14, 10, 14, 10)
        self.lay.setSpacing(6)
        self.sid, self.title = sid, title
        self.required = required
        self.path = ""
        self.warn = ""
        self.setAcceptDrops(True)
        row = QHBoxLayout()
        row.setSpacing(12)
        self.badge = QLabel(str(index))
        self.badge.setObjectName("badge")
        self.badge.setAlignment(Qt.AlignCenter)
        row.addWidget(self.badge, 0, Qt.AlignTop)
        text = QVBoxLayout()
        text.setSpacing(2)
        t = QLabel(title)
        t.setObjectName("cardTitle")
        self.title_lbl = t
        trow = QHBoxLayout()
        trow.setSpacing(6)
        trow.addWidget(t)
        trow.addWidget(HelpButton(CARD_HELP.get(sid, hint)))
        self.role_tag = QLabel(_U("Обов'язковий") if required else _U("Необов'язковий"))
        self.role_tag.setObjectName("roleTag")
        trow.addWidget(self.role_tag)
        trow.addStretch(1)
        h = QLabel(hint)
        h.setObjectName("muted")
        h.setWordWrap(True)
        self.path_lbl = QLabel()
        self.path_lbl.setObjectName("path")
        self.path_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.path_lbl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.meta = QLabel()
        self.meta.setObjectName("meta")
        self.check = QLabel()
        self.check.setObjectName("check")
        self.check.setWordWrap(True)
        self.check.hide()
        text.addLayout(trow)
        for w in (h, self.path_lbl, self.meta, self.check):
            text.addWidget(w)
        row.addLayout(text, 1)
        btns = QHBoxLayout()
        btns.setSpacing(4)
        self.pick_btn = QPushButton(_U("Обрати…"))
        self.pick_btn.setToolTip(_U("Вибрати файл (або перетягніть його на картку)"))
        self.pick_btn.clicked.connect(self.pick)
        self.clear_btn = QPushButton("✕")
        self.clear_btn.setObjectName("ghost")
        self.clear_btn.setToolTip(_U("Очистити"))
        self.clear_btn.clicked.connect(lambda: self.set_path(""))
        btns.addWidget(self.pick_btn)
        btns.addWidget(self.clear_btn)
        row.addLayout(btns)
        self.lay.addLayout(row)
        self.set_path("")

    def pick(self):
        start = os.path.dirname(self.path) or self.window().last_dir or os.path.join(app_root(), "input")
        path, _ = QFileDialog.getOpenFileName(self, _U("Файл «{self_title}»", self_title=self.title), start, table_filter())
        if path:
            self.window().last_dir = os.path.dirname(path)
            self.window().place_file(self.sid, os.path.normpath(path))

    def set_path(self, path, error="", warn=None):
        if warn is None:
            warn = self.warn if path and path == self.path else ""
        self.warn = warn
        self.path = path
        if not path:
            self.path_lbl.setText(_U("Файл не вибрано — натисніть «Обрати…» або перетягніть сюди")
                                  + ("" if self.required else _U(" (можна пропустити)")))
            self.path_lbl.setProperty("empty", "1")
            self.path_lbl.setToolTip("")
            self.meta.setText("")
            state = ""
        else:
            self.path_lbl.setProperty("empty", "0")
            self._elide()
            self.path_lbl.setToolTip(path)
            if error:
                self.meta.setText(error)
                state = "err"
            elif os.path.isfile(path) and warn:
                self.meta.setText(warn)
                state = "warn"
            elif os.path.isfile(path):
                st = os.stat(path)
                when = dt.datetime.fromtimestamp(st.st_mtime).strftime(_i18n.strf_date(_i18n.ui_lang()) + " %H:%M")
                self.meta.setText(_U("{p1} · змінено {when}", p1=human_size(st.st_size), when=when))
                state = "ok"
            else:
                self.meta.setText(_U("Файл не знайдено"))
                state = "err"
        self.clear_btn.setVisible(bool(path))
        if not path:
            self.set_check("", "")
        self.meta.setVisible(bool(self.meta.text()))
        for w in (self, self.badge, self.meta):
            w.setProperty("state", state)
        for w in (self, self.badge, self.meta, self.path_lbl):
            repolish(w)
        self.changed.emit()

    def set_check(self, text, level):
        """Рядок перевірки перед запуском (A5): level = ok | warn | err."""
        self.check.setText(text)
        self.check.setProperty("level", level)
        self.check.setVisible(bool(text))
        repolish(self.check)

    def mark_error(self, msg):
        self.set_path(self.path, msg)

    def _elide(self):
        if self.path:
            fm = self.path_lbl.fontMetrics()
            name = os.path.basename(self.path)
            width = max(80, self.path_lbl.width())
            self.path_lbl.setText(fm.elidedText(f"{name}   —   {os.path.dirname(self.path)}",
                                                Qt.ElideMiddle, width))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._elide()

    @staticmethod
    def _excel_urls(event):
        if not event.mimeData().hasUrls():
            return []
        return [u.toLocalFile() for u in event.mimeData().urls()
                if u.isLocalFile() and u.toLocalFile().lower().endswith(EXCEL_EXT)]

    def dragEnterEvent(self, e):
        if self._excel_urls(e):
            self.setProperty("drag", "1")
            repolish(self)
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        self.setProperty("drag", "0")
        repolish(self)

    def dropEvent(self, e):
        self.setProperty("drag", "0")
        repolish(self)
        files = self._excel_urls(e)
        if len(files) == 1:
            self.window().place_file(self.sid, os.path.normpath(files[0]))
        elif files:
            self.multi_drop.emit(files)
        e.acceptProposedAction()


class Stat(QFrame):
    def __init__(self, label, parent=None):
        super().__init__(parent)
        self.setObjectName("stat")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 14, 10)
        lay.setSpacing(0)
        self.value = QLabel("—")
        self.value.setObjectName("statValue")
        cap = QLabel(label)
        cap.setObjectName("statLabel")
        lay.addWidget(self.value)
        lay.addWidget(cap)

    def set(self, value, warn=False):
        self.value.setText(str(value))
        self.setProperty("state", "warn" if warn else "")
        repolish(self)
        repolish(self.value)


class Banner(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("banner")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 8)
        self.text = QLabel()
        self.text.setWordWrap(True)
        self.text.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.text, 1)
        self.action = QPushButton()
        self.action.setObjectName("primary")
        self.action.hide()
        lay.addWidget(self.action, 0, Qt.AlignVCenter)
        self._cb = None
        self.action.clicked.connect(self._run_action)
        self.hide()

    def _run_action(self):
        cb, self._cb = self._cb, None
        self.action.hide()
        if cb:
            cb()

    def show_msg(self, kind, text, action=None, callback=None):
        self.setProperty("kind", kind)
        self.text.setText(text)
        self._cb = callback
        self.action.setText(action or "")
        self.action.setVisible(bool(action and callback))
        repolish(self)
        self.show()


def _money(chg):
    from foilcast.engine.analytics import money_text
    return money_text(chg.get("paid_by_cur") or {"USD": chg.get("paid_sum") or 0})


class MainWindow(QMainWindow):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.ui = prefs.load()
        self.thread = None
        self.worker = None
        self.last_output = None
        self.last_dir = self.ui.get("last_dir") or ""
        self.precheck_result = {}
        self.precheck_global = {}
        self.precheck_failed = False
        self.input_candidates = {}
        self.input_profile = input_profiles.canonical_id(self.ui.get("input_profile") or "example_ua_two_row")       # 4.0: формат вхідних файлів
        S_activate(self.input_profile)                                            # 6.0: назви / схема оплат / валюти профілю
        self.orders_off = bool(self.ui.get("orders_off"))                         # 4.0: режим «лише залишки і списання»
        self._update_job = None
        self._available_update = None
        self._staged_update_package = None
        self._manual_update_check = False
        self.setWindowTitle(f"{_U('Зведення ТМЦ: Залишки + Списано + Довідник + Заявки')} — v{VERSION}")
        self.setWindowIcon(app_icon())
        self._check_timer = QTimer(self)
        self._check_timer.setSingleShot(True)
        self._check_timer.setInterval(250)
        self._check_timer.timeout.connect(self.run_precheck)
        self.setAcceptDrops(True)
        self._build()
        self.apply_look(save=False)
        self._shortcuts()
        self._update_timer = QTimer(self)
        self._update_timer.setInterval(4 * 60 * 60 * 1000)
        self._update_timer.timeout.connect(self.check_for_updates)
        self._update_timer.start()
        try:
            self.app.styleHints().colorSchemeChanged.connect(self._system_scheme_changed)
        except Exception:
            pass
        self.resize(1040, 900)
        self.update_ready()
        QTimer.singleShot(0, self.startup_files)
        QTimer.singleShot(1500, self.check_for_updates)

    # ---------- побудова інтерфейсу ----------
    def _build(self):
        root = QWidget()
        outer = QVBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        top = QFrame()
        top.setObjectName("topbar")
        tl = QHBoxLayout(top)
        tl.setContentsMargins(20, 12, 20, 12)
        titles = QVBoxLayout()
        titles.setSpacing(0)
        trow = QHBoxLayout()
        trow.setSpacing(10)
        title = QLabel(_U("Зведення ТМЦ"))
        title.setObjectName("appTitle")
        ver = QLabel(f"v{VERSION}")
        ver.setObjectName("version")
        trow.addWidget(title)
        trow.addWidget(ver, 0, Qt.AlignVCenter)
        trow.addStretch(1)
        titles.addLayout(trow)
        sub = QLabel(_U("Залишки + Списано у виробництво + Довідник ТМЦ (+ Заявки та оплати) → одна таблиця "
            "з групами й підсумками"))
        sub.setObjectName("appSub")
        sub.setWordWrap(True)                       # 5.0: довший переклад (en / zh / псевдолокаль) переноситься, а не розпирає вікно
        sub.setMinimumWidth(160)
        titles.addWidget(sub)
        tl.addLayout(titles, 1)

        self.settings_btn = QPushButton(_U("Налаштування"))
        self.settings_btn.setToolTip(_U("Строки постачання, частки авансу, параметри прогнозу, шаблон виключень"))
        self.settings_btn.clicked.connect(self.open_settings)
        tl.addWidget(self.settings_btn)
        self.hist_btn = QPushButton(_U("Історія версій"))
        self.hist_btn.setToolTip(_U("Що змінювалось від версії до версії, з датами релізу"))
        self.hist_btn.clicked.connect(self.show_history)
        tl.addWidget(self.hist_btn)
        tl.addSpacing(8)
        tl.addWidget(QLabel(_U("Тема")))
        self.theme_box = QComboBox()
        for k in theme.THEMES:
            self.theme_box.addItem(theme.THEME_TITLES[k], k)
        self.theme_box.setCurrentIndex(theme.THEMES.index(self.ui["theme"]))
        self.theme_box.currentIndexChanged.connect(self._theme_changed)
        self.theme_box.setToolTip(_U("Системна — як у Windows (змінюється автоматично)"))
        tl.addWidget(self.theme_box)
        tl.addSpacing(8)
        tl.addWidget(QLabel(_U("Масштаб")))
        self.scale_box = QComboBox()
        self._fill_scales()
        self.scale_box.currentIndexChanged.connect(self._scale_changed)
        self.scale_box.setToolTip(_U("Ctrl + «+» / Ctrl + «−» / Ctrl + 0, або Ctrl + коліщатко миші"))
        tl.addWidget(self.scale_box)
        # 5.0: дві незалежні мови — інтерфейсу й звіту/шаблонів
        tl.addSpacing(8)
        self.lang_btn = QPushButton(_U("Мова"))
        self.lang_btn.setToolTip(_U("Мова інтерфейсу вікон і мова звіту (вони незалежні)"))
        self.lang_btn.setMenu(self._build_lang_menu())
        tl.addWidget(self.lang_btn)
        outer.addWidget(top)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        page = QWidget()
        page.setObjectName("page")
        body = QVBoxLayout(page)
        body.setContentsMargins(20, 18, 20, 18)
        body.setSpacing(12)

        self.banner = Banner()
        body.addWidget(self.banner)

        sec = QLabel(_U("ВХІДНІ ФАЙЛИ"))
        sec.setObjectName("section")
        body.addWidget(sec)

        head = QHBoxLayout()
        self.input_btn = QPushButton(_U("Взяти найновіші з папки input"))
        self.input_btn.setToolTip(_U("Вибрати найсвіжіші дані кожного виду; перед формуванням перевірте вибір і дати"))
        self.input_btn.clicked.connect(lambda: self.load_from_input(announce=True))
        head.addWidget(self.input_btn)
        self.multi_btn = QPushButton(_U("Обрати всі файли…"))
        self.multi_btn.setToolTip(_U("Вибрати кілька файлів одразу — роль визначається за заголовками"))
        self.multi_btn.clicked.connect(self.pick_many)
        head.addWidget(self.multi_btn)
        # 1.21.0: Матеріал — Фольга (повний звіт) / Лаки (лише Довідник + Заявки, без прогнозу)
        self.material_lbl = QLabel(_U("Матеріал:"))
        head.addWidget(self.material_lbl)
        self.profile_box = QComboBox()
        for k_, t_ in _profile_titles().items():
            self.profile_box.addItem(t_, k_)
        self.profile_box.setToolTip(_U("Фольга — Залишки + Списано + Довідник + Заявки, прогноз закупівель. Лаки — лише "
            "Довідник ТМЦ і файл заявок лаків: післяоплата, виготовлення = заявка + 20 дн., "
            "маршрут Європа, EUR, без прогнозу. Обидва — два звіти й спільний план оплат за один "
            "запуск"))
        self.profile = "foil"
        head.addWidget(self.profile_box)
        self.upd_btn = QPushButton(_U("Оновити файл заявок (вручну)…"))
        self.upd_btn.setToolTip(_U("Привести «Заявки та оплати» до нового формату: кольори, захищені формули, частки, "
            "постачальник. Ваш файл не змінюється — створюється новий поруч"))
        self.upd_btn.clicked.connect(self.update_zayavky_file)
        head.addWidget(self.upd_btn)
        # 1.33.1 (тест на новачку): чистий файл заявок для нового користувача
        self.new_btn = QPushButton(_U("Новий файл заявок…"))
        self.new_btn.setToolTip(_U("Створити порожній файл заявок (з формулами, списками й листом «Як заповнювати»). "
            "Для режиму «Лаки» — файл лаків; інакше — фольги."))
        self.new_btn.clicked.connect(self.new_zayavky_file)
        head.addWidget(self.new_btn)
        self.update_check_btn = QPushButton(_U("Перевірити оновлення"))
        self.update_check_btn.setToolTip(_U("Перевірити наявність нової версії програми"))
        self.update_check_btn.clicked.connect(lambda: self.check_for_updates(manual=True))
        head.addWidget(self.update_check_btn)
        head.addStretch(1)
        head.addWidget(HelpButton(_U("Найпростіше: покладіть 4 файли в папку input поруч із програмою — вона сама їх "
            "знайде при запуску. Або перетягніть файли мишею у вікно.")))
        body.addLayout(head)

        # 4.0: свої дані без Excel — шаблон, ввід у програмі, майстер для довільного файла, формат даних, режим без заявок
        head2 = QHBoxLayout()
        self.data_btn = QPushButton(_U("Дані"))
        self.data_btn.setToolTip(_U("Шаблони, ввід даних у програмі, майстер імпорту довільного файла, експорт заявок"))
        menu = QMenu(self.data_btn)
        self.act_entry = menu.addAction(_U("Ввести дані вручну…"), self.open_data_entry)
        self.act_template = menu.addAction(_U("Завантажити шаблон…"), self.open_template)
        self.act_wizard = menu.addAction(_U("Майстер імпорту файла…"), self.open_wizard)
        self.act_export = menu.addAction(_U("Експортувати заявки…"), self.export_orders)
        self.data_btn.setMenu(menu)
        head2.addWidget(self.data_btn)
        head2.addWidget(QLabel(_U("Формат даних:")))
        self.format_box = QComboBox()
        self.format_box.setToolTip(_U("Як у файлах називаються колонки: за вашою обліковою системою, нейтральний шаблон "
            "FoilCast або профіль, створений майстром імпорту"))
        self.format_box.setMinimumWidth(260)
        self._fill_formats()
        self.format_box.currentIndexChanged.connect(lambda _i: self.set_input_profile(self.format_box.currentData()))
        head2.addWidget(self.format_box)
        self.orders_chk = QCheckBox(_U("Лише залишки і списання (без заявок)"))
        self.orders_chk.setToolTip(_U("Звіт без оплат і станів «у дорозі»: лише склад, списання й прогноз закупівель. Файл "
            "заявок не потрібен (а якщо вибраний — ігнорується)."))
        self.orders_chk.setChecked(self.orders_off)
        self.orders_chk.toggled.connect(self.set_orders_off)
        head2.addWidget(self.orders_chk)
        head2.addStretch(1)
        body.addLayout(head2)

        # 1.31.0: файли шукаються в input автоматично; картки — під «Показати / змінити файли»
        frow = QHBoxLayout()
        self.files_toggle = QToolButton()
        self.files_toggle.setObjectName("toggle")
        self.files_toggle.setCheckable(True)
        self.files_toggle.setChecked(True)
        self.files_toggle.toggled.connect(self._toggle_files)
        self.files_sum = QLabel("")
        self.files_sum.setObjectName("muted")
        self.files_sum.setWordWrap(True)
        frow.addWidget(self.files_toggle)
        frow.addWidget(self.files_sum, 1)
        body.addLayout(frow)
        self.files_box = QWidget()
        fbl = QVBoxLayout(self.files_box)
        fbl.setContentsMargins(0, 0, 0, 0)
        fbl.setSpacing(12)
        body.addWidget(self.files_box)
        self.cards = {}
        for i, (sid, label, hint, required) in enumerate(SOURCES, 1):
            card = FileCard(i, sid, label, hint, required)
            card.changed.connect(self.update_ready)
            card.changed.connect(self._check_timer.start)
            card.multi_drop.connect(self.assign_files)
            self.cards[sid] = card
            fbl.addWidget(card)
        self._toggle_files(True)
        self.profile_box.currentIndexChanged.connect(
            lambda _i: self.set_profile(self.profile_box.currentData()))
        self._refresh_material_choices()
        self.set_profile(self.ui.get("profile") or "foil", initial=True)

        tip = QFrame()
        tip.setObjectName("hint")
        tipl = QHBoxLayout(tip)
        tipl.setContentsMargins(12, 8, 12, 8)
        tipt = QLabel(_U("Порада: перетягніть усі файли у вікно — програма сама визначить, де Залишки, "
            "Списано, Довідник і Заявки та оплати. «Заявки та оплати» — необов'язковий файл. "
            "Вхідні файли лише читаються."))
        tipt.setObjectName("muted")
        tipt.setWordWrap(True)
        tipl.addWidget(tipt)
        fbl.addWidget(tip)

        sec2 = QLabel(_U("ЗБЕРЕЖЕННЯ"))
        sec2.setObjectName("section")
        body.addWidget(sec2)
        opt = Card()
        og = QGridLayout()
        og.setHorizontalSpacing(10)
        og.setVerticalSpacing(10)
        og.addLayout(_lbl_help(_U("Папка результату"), _U("Куди програма збереже готовий Excel-звіт. Запам'ятовується.")), 0, 0)
        out0 = self.ui.get("out_dir") or ""
        self.out_lbl = QLabel(out0 if out0 and os.path.isdir(out0) else os.path.join(app_root(), "output"))
        self.out_lbl.setObjectName("path")
        self.out_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.out_lbl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        og.addWidget(self.out_lbl, 0, 1)
        ob = QPushButton(_U("Змінити…"))
        ob.clicked.connect(self.pick_out)
        self.out_pick_btn = ob
        og.addWidget(ob, 0, 2)
        og.setColumnStretch(1, 1)
        opt.lay.addLayout(og)
        body.addWidget(opt)

        run_card = Card()
        act = QHBoxLayout()
        act.setSpacing(10)
        self.run_btn = QPushButton(_U("Сформувати звіт"))
        self.run_btn.setObjectName("primary")
        self.run_btn.setMinimumHeight(52)
        self.run_btn.setMinimumWidth(260)
        self.run_btn.setStyleSheet("font-size: 12pt; font-weight: 600; min-height: 44px; padding: 6px 24px;")
        self.run_btn.setToolTip("Ctrl + Enter")
        self.run_btn.clicked.connect(self.start)
        self.cancel_btn = QPushButton(_U("Скасувати"))
        self.cancel_btn.setToolTip("Esc")
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.cancel)
        self.ready_lbl = QLabel()
        self.ready_lbl.setObjectName("muted")
        self.ready_lbl.setWordWrap(True)
        act.addWidget(self.run_btn)
        act.addWidget(self.cancel_btn)
        act.addSpacing(6)
        act.addWidget(self.ready_lbl, 1)
        run_card.lay.addLayout(act)
        body.addWidget(run_card)

        self.bar = QProgressBar()
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.bar.setVisible(False)
        body.addWidget(self.bar)

        self.result_card = Card()
        rh = QHBoxLayout()
        rt = QLabel(_U("Результат"))
        rt.setObjectName("cardTitle")
        rh.addWidget(rt)
        rh.addStretch(1)
        self.open_btn = QPushButton(_U("Відкрити звіт"))
        self.open_btn.setObjectName("primary")
        self.open_btn.clicked.connect(self.open_result)
        self.folder_btn = QPushButton(_U("Відкрити папку"))
        self.folder_btn.clicked.connect(self.open_folder)
        # 1.23.0: окремий підсумковий план оплат (фольга + лаки)
        self.plan_btn = QPushButton(_U("План оплат"))
        self.plan_btn.setToolTip(_U("Окремий файл «План_оплат_фольга_лаки_….xlsx»: останній звіт фольги + останній звіт "
            "лаків у папці результату, кожна валюта окремо, з націнкою @@INT@@"))
        self.plan_btn.clicked.connect(self.open_plan_summary)
        self.plan_btn.setVisible(False)
        self.last_plan = None
        self.problems_btn = QPushButton(_U("Проблеми"))
        self.problems_btn.setToolTip(_U("Відкрити лист «Проблеми» звіту: що сталося, де і що зробити"))
        self.problems_btn.clicked.connect(self.open_problems)
        # 0.8.0 (фаза 7): копія звіту в браузері (HTML, без Excel)
        self.html_btn = QPushButton(_U("У браузері"))
        self.html_btn.setToolTip(_U("Відкрити копію звіту в браузері (HTML, один файл): читається без Excel, з пошуком і "
            "сортуванням. CSV зведення, оплат і прогнозу — у папці «…_csv» поруч"))
        self.html_btn.clicked.connect(self.open_html)
        self.html_btn.setVisible(False)
        self.last_html = None
        self.lak_btn = QPushButton(_U("Звіт лаків"))
        self.lak_btn.clicked.connect(self.open_lak_result)
        self.lak_btn.setVisible(False)
        self.last_lak_output = None
        rh.addWidget(self.folder_btn)
        rh.addWidget(self.problems_btn)
        rh.addWidget(self.plan_btn)
        rh.addWidget(self.lak_btn)
        rh.addWidget(self.html_btn)
        rh.addWidget(self.open_btn)
        self.result_card.lay.addLayout(rh)
        self.summary_lbl = QLabel()
        self.summary_lbl.setWordWrap(True)
        self.summary_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.summary_lbl.setStyleSheet("font-size: 11pt; font-weight: 600;")
        self.result_card.lay.addWidget(self.summary_lbl)
        self.result_file = QLabel()
        self.result_file.setObjectName("meta")
        self.result_file.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.result_file.setWordWrap(True)
        self.result_card.lay.addWidget(self.result_file)
        kpis = QGridLayout()
        kpis.setSpacing(10)
        self.k_overdue = BigStat(_U("Прострочено"),
                                 _U("Сума неоплачених частин авансів, дата яких уже минула. Ці гроші треба платити зараз."))
        self.k_soon = BigStat(_U("До оплати 7 днів"),
                              _U("Сума оплат із плановою датою від сьогодні до N днів уперед (N — у «Налаштуваннях»)."))
        self.k_orders = BigStat(_U("Заявок подати зараз"),
                                _U("Скільки заявок постачальнику рекомендує подати прогноз закупівель найближчим часом, "
            "щоб матеріал прийшов до того, як закінчиться. «Запізно» — треба було раніше."))
        self.k_deficit = BigStat(_U("Позицій під загрозою дефіциту"),
                                 _U("Скільки матеріалів, за прогнозом, опустяться нижче страхового запасу в межах "
            "горизонту прогнозу. Деталі — лист «Прогноз закупівель»."))
        for i, k in enumerate((self.k_overdue, self.k_soon, self.k_orders, self.k_deficit)):
            kpis.addWidget(k, 0, i)
        self.result_card.lay.addLayout(kpis)
        stats = QHBoxLayout()
        stats.setSpacing(10)
        self.st_items = Stat(_U("позицій"))
        self.st_months = Stat(_U("місяців списання"))
        self.st_batches = Stat(_U("партій із заявок"))
        self.st_problems = Stat(_U("записів у «Проблеми»"))
        self.st_time = Stat(_U("секунд"))
        for s in (self.st_items, self.st_months, self.st_batches, self.st_problems, self.st_time):
            stats.addWidget(s)
        self.result_card.lay.addLayout(stats)
        self.changes_lbl = QLabel()
        self.changes_lbl.setWordWrap(True)
        self.result_card.lay.addWidget(self.changes_lbl)
        self.months_lbl = QLabel()
        self.months_lbl.setObjectName("muted")
        self.months_lbl.setWordWrap(True)
        self.result_card.lay.addWidget(self.months_lbl)
        self.problems_lbl = QLabel()
        self.problems_lbl.setWordWrap(True)
        self.result_card.lay.addWidget(self.problems_lbl)
        self.result_card.hide()
        body.addWidget(self.result_card)

        lh = QHBoxLayout()
        self.log_toggle = QToolButton()
        self.log_toggle.setObjectName("toggle")
        self.log_toggle.setCheckable(True)
        self.log_toggle.setChecked(False)
        self.log_toggle.setText(_U("▸  Журнал обробки"))
        self.log_toggle.toggled.connect(self._toggle_log)
        lh.addWidget(self.log_toggle)
        lh.addStretch(1)
        body.addLayout(lh)
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMinimumHeight(160)
        self.log_view.setVisible(False)
        body.addWidget(self.log_view)
        body.addStretch(1)

        self.scroll.setWidget(page)
        outer.addWidget(self.scroll, 1)
        self.setCentralWidget(root)
        self.statusBar().showMessage(_U("Оберіть файли"))

    def _fill_scales(self):
        self.scale_box.blockSignals(True)
        self.scale_box.clear()
        values = sorted(set(theme.SCALES) | {self.ui["scale"]})
        for v in values:
            self.scale_box.addItem(f"{v} %", v)
        self.scale_box.setCurrentIndex(values.index(self.ui["scale"]))
        self.scale_box.blockSignals(False)

    def _shortcuts(self):
        for seq in ("Ctrl++", "Ctrl+="):
            QShortcut(QKeySequence(seq), self, activated=lambda: self.step_scale(1))
        QShortcut(QKeySequence("Ctrl+-"), self, activated=lambda: self.step_scale(-1))
        QShortcut(QKeySequence("Ctrl+0"), self, activated=lambda: self.set_scale(100))
        for seq in ("Ctrl+Return", "Ctrl+Enter"):
            QShortcut(QKeySequence(seq), self, activated=self.start)
        QShortcut(QKeySequence("Esc"), self, activated=self.cancel)
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self.pick_many)

    def show_history(self):
        """Вікно «Історія версій»: версія, дата релізу, зміни (з engine/history.py)."""
        from PySide6.QtWidgets import QDialog, QDialogButtonBox
        from foilcast.engine.history import as_text
        dlg = QDialog(self)
        dlg.setWindowTitle(_U("Історія версій — FoilCast {VERSION}", VERSION=VERSION))
        lay = QVBoxLayout(dlg)
        view = QPlainTextEdit()
        view.setReadOnly(True)
        view.setPlainText(as_text())
        lay.addWidget(view)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(dlg.reject)
        lay.addWidget(bb)
        dlg.resize(900, 640)
        self.history_dialog = dlg
        dlg.open()
        return dlg

    def _start_update_job(self, operation, on_done, show_errors=False):
        if self._update_job is not None:
            return
        job = UpdateJob(operation, show_errors)
        self._update_job = job
        job.signals.done.connect(on_done)
        job.signals.failed.connect(self._update_job_failed)
        job.signals.finished.connect(self._update_job_finished)
        self.update_check_btn.setEnabled(False)
        QThreadPool.globalInstance().start(job)

    def _update_job_finished(self):
        self._update_job = None
        self.update_check_btn.setEnabled(True)

    def _update_job_failed(self, message, show_error):
        if show_error:
            QMessageBox.warning(self, _U("Автооновлення"), _U("Не вдалося підготувати оновлення:\n\n{message}", message=message))
        else:
            log.warning("Перевірка оновлень не вдалася: %s", message)
            if self._manual_update_check:
                QMessageBox.information(
                    self, _U("Перевірка оновлень"),
                    _U("Не вдалося перевірити оновлення:\n\n{message}", message=message),
                )
        self._manual_update_check = False

    def _update_source(self):
        """0.9.0: джерело з налаштувань (update.mode/folder_path/github_repo) -> (source|None, auto_check)."""
        u = (self.eff_settings() or {}).get("update") or {}
        return UPD.source_from_settings({"update": u}), bool(u.get("auto_check", True))

    def check_for_updates(self, manual=False):
        if self._update_job is not None:
            return
        self._manual_update_check = manual
        if not getattr(sys, "frozen", False):
            if manual:
                QMessageBox.information(
                    self, _U("Перевірка оновлень"),
                    _U("Автооновлення доступне у portable EXE-збірці."),
                )
            return
        try:
            source, auto = self._update_source()
        except UPD.UpdateError as exc:
            if manual:
                QMessageBox.warning(self, _U("Перевірка оновлень"), str(exc))
            return
        if source is None or not (manual or auto):
            if manual and source is None:
                QMessageBox.information(self, _U("Перевірка оновлень"),
                                        _U("Оновлення вимкнено. Оберіть джерело (папка або GitHub) у «Налаштування» → "
                                           "«Оновлення програми»."))
            return
        if manual:
            self.statusBar().showMessage(_U("Перевіряю оновлення…"), 5000)
        self._start_update_job(
            lambda: UPD.check(VERSION, source),
            self._update_check_finished,
        )

    def _update_check_finished(self, result):
        manual = self._manual_update_check
        self._manual_update_check = False
        update = (result or {}).get("update")
        self._available_update = update
        self._staged_update_package = None
        if update is None:
            if manual:
                QMessageBox.information(self, _U("Перевірка оновлень"), (result or {}).get("message")
                                        or _U("У вас установлена актуальна версія."))
            return
        summary = update.get("summary") or _U("Перегляньте історію версій після встановлення.")
        self.banner.show_msg(
            "warn",
            _U("Доступне оновлення FoilCast v{p1} (поточна версія — {VERSION}).\nЗміни: {summary}", p1=update['version'], VERSION=VERSION, summary=summary),
            _U("Завантажити"),
            self.download_available_update,
        )

    def download_available_update(self):
        if self._available_update is None or self._update_job is not None:
            return
        update = self._available_update
        ok, msg = UPD.install_dir_writable(app_root())
        if not ok:
            QMessageBox.warning(self, _U("Автооновлення"), msg)
            return
        self.banner.show_msg("warn", _U("Завантажую оновлення v{p1}…", p1=update['version']))
        self._start_update_job(
            lambda: UPD.download(update),
            self._update_package_ready,
            show_errors=True,
        )

    def _update_package_ready(self, package_path):
        self._staged_update_package = package_path
        version = self._available_update["version"]
        self.banner.show_msg(
            "ok",
            _U("Оновлення v{version} завантажено й перевірено. Збережені поруч із програмою файли "
            "не зміняться.", version=version),
            _U("Перезапустити й установити"),
            self.install_staged_update,
        )

    def install_staged_update(self):
        if self._staged_update_package is None or self._available_update is None:
            return
        if self.thread is not None:
            QMessageBox.information(
                self, _U("Автооновлення"),
                _U("Спочатку дочекайтеся завершення формування зведення, а потім установіть оновлення."),
            )
            return
        if not getattr(sys, "frozen", False):
            QMessageBox.warning(self, _U("Автооновлення"), _U("Установлення доступне лише у portable EXE-збірці."))
            return
        updater_path = os.path.join(app_root(), "FoilCastUpdater.exe")
        if not os.path.isfile(updater_path):
            QMessageBox.warning(
                self, _U("Автооновлення"),
                _U("Не знайдено компонент установлення:\n{updater_path}\n\nПотрібно повторно розпакувати "
            "повний пакет програми.", updater_path=updater_path),
            )
            return
        version = self._available_update["version"]
        answer = QMessageBox.question(
            self,
            _U("Установити оновлення"),
            _U("Зміни: {p1}\n\nПрограма закриється, установиться v{version} і запуститься знову.\n"
            "Налаштування, вхідні файли, результати та журнал буде збережено.\n\nПродовжити?", p1=self._available_update.get('summary') or _U("Перегляньте історію версій після встановлення."), version=version),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        if answer != QMessageBox.Yes:
            return
        launch_path = sys.executable
        if os.path.basename(launch_path).casefold() not in ("foilcast.exe", "foilcast_debug.exe"):
            QMessageBox.warning(self, _U("Автооновлення"), _U("Не вдалося визначити EXE-файл програми для перезапуску."))
            return
        helper_dir = os.path.join(
            os.environ.get("LOCALAPPDATA", tempfile.gettempdir()),
            "FoilCast",
            "updaters",
        )
        try:
            os.makedirs(helper_dir, exist_ok=True)
            fd, helper_copy = tempfile.mkstemp(
                prefix="FoilCastUpdater-", suffix=".exe", dir=helper_dir
            )
            os.close(fd)
            shutil.copy2(updater_path, helper_copy)
        except OSError as exc:
            QMessageBox.warning(self, _U("Автооновлення"), _U("Не вдалося підготувати установник:\n\n{exc}", exc=exc))
            return
        args = [
            helper_copy,
            "--pid", str(os.getpid()),
            "--install-dir", app_root(),
            "--package", self._staged_update_package,
            "--sha256", self._available_update["sha256"],
            "--launch", launch_path,
        ]
        flags = getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
        flags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
        try:
            subprocess.Popen(
                args,
                cwd=app_root(),
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
                creationflags=flags,
            )
        except OSError as exc:
            QMessageBox.warning(self, _U("Автооновлення"), _U("Не вдалося запустити установник:\n\n{exc}", exc=exc))
            return
        self.app.quit()

    # ---------- вигляд ----------
    def apply_look(self, save=True):
        actual = theme.apply(self.app, self.ui["theme"], self.ui["scale"])
        theme.set_windows_dark_titlebar(self, actual == "dark")
        for c in self.cards.values():
            QTimer.singleShot(0, c._elide)
        if save:
            if not prefs.save(self.ui):
                self.statusBar().showMessage(_U("Вигляд змінено, але ui_settings.json не збережено (див. logs)"), 6000)
        return actual

    def _build_lang_menu(self):
        """Меню «Мова»: два незалежні розділи — інтерфейс і звіт; кожен: Авто (мова системи) / Українська / English / 中文."""
        from PySide6.QtGui import QActionGroup
        menu = QMenu(self)
        self.lang_actions = {}
        auto_lang = _i18n.detect_system_language()[0]
        sections = (("ui_language", _U("Мова інтерфейсу"), _U("Змінюється після перезапуску програми.")),
                    ("report_language", _U("Мова звіту й шаблонів"), _U("Діє з наступного формування.")))
        for n, (key, title, hint) in enumerate(sections):
            if n:
                menu.addSeparator()
            head = menu.addAction(f"{title} — {hint}")
            head.setEnabled(False)
            group = QActionGroup(menu)
            group.setExclusive(True)
            current = self.ui.get(key, "auto")
            for code, text in (("auto", _U("Авто — {lang}", lang=_i18n.LANG_NAMES[auto_lang])),) + tuple(
                    (c, _i18n.LANG_NAMES[c]) for c in _i18n.LANGS):
                act = menu.addAction(text)
                act.setCheckable(True)
                act.setChecked(code == current)
                act.setData(code)
                group.addAction(act)
                act.triggered.connect(lambda _c=False, k=key, v=code: self._language_changed(k, v))
                self.lang_actions[(key, code)] = act
        return menu

    def set_language_choice(self, key, value):
        """Програмний вибір мови (для тестів і сценаріїв): те саме, що пункт меню «Мова»."""
        act = self.lang_actions.get((key, value))
        if act is not None:
            act.setChecked(True)
        self._language_changed(key, value)

    def _language_changed(self, key, value):
        self.ui[key] = value
        prefs.save(self.ui)
        if key == "ui_language":
            self.banner.show_msg("ok", _U("Мову інтерфейсу змінено. Закрийте й знову відкрийте програму — і всі вікна заговорять новою мовою."))
        else:
            lang = _i18n.set_language(value, "report")
            self.say(_U("Мова звіту: {lang}", lang=_i18n.LANG_NAMES[lang]))

    def _theme_changed(self, idx):
        self.ui["theme"] = self.theme_box.itemData(idx)
        self.apply_look()

    def _scale_changed(self, idx):
        self.ui["scale"] = int(self.scale_box.itemData(idx))
        self.apply_look()

    def set_scale(self, v):
        v = max(theme.SCALES[0], min(theme.SCALES[-1], int(v)))
        if v == self.ui["scale"]:
            return
        self.ui["scale"] = v
        self._fill_scales()
        self.apply_look()

    def step_scale(self, d):
        vals = list(theme.SCALES)
        cur = self.ui["scale"]
        if d > 0:
            nxt = next((v for v in vals if v > cur), vals[-1])
        else:
            nxt = next((v for v in reversed(vals) if v < cur), vals[0])
        self.set_scale(nxt)

    def _system_scheme_changed(self, *_):
        if self.ui["theme"] == "system":
            self.apply_look(save=False)

    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier:
            self.step_scale(1 if e.angleDelta().y() > 0 else -1)
            e.accept()
            return
        super().wheelEvent(e)

    def showEvent(self, e):
        super().showEvent(e)
        theme.set_windows_dark_titlebar(self, theme.resolve(self.ui["theme"]) == "dark")

    def _toggle_log(self, on):
        self.log_view.setVisible(on)
        self.log_toggle.setText(("▾" if on else "▸") + _U("  Журнал обробки"))

    # ---------- файли ----------
    def _material_cfg(self, prof=None):
        """0.7.0: опис матеріалу з профілю вхідного формату (`profiles.<id>`; бізнес-профіль: business.materials)."""
        from foilcast.engine import settings as _S
        try:
            return (_S.defaults_for(getattr(self, "input_profile", None)).get("profiles") or {}).get(prof or self.profile) or {}
        except Exception:                                       # noqa: BLE001 — зламаний профіль не ламає вікно
            return {}

    def req(self):
        """1.21.0: обов'язкові ролі для поточного матеріалу. 0.7.0: для будь-якого матеріалу — з його `sources.<роль>.required`."""
        prof = getattr(self, "profile", "foil")
        if prof == "both":
            return REQUIRED + ("zayavky_lak",)
        if prof == "foil":
            return REQUIRED
        src = self._material_cfg(prof).get("sources") or {}
        need = tuple(r for r in REQUIRED if (src.get(r) or {}).get("required", True))
        return need + (("zayavky",) if (src.get("zayavky") or {}).get("required") else ())

    def _hidden_roles(self, prof):
        """Ролі, яких матеріал не використовує (необов'язкові й без прогнозу) — картки ховаються (як для лаків)."""
        if prof in ("foil", "both"):
            return ()
        cfg = self._material_cfg(prof)
        src = cfg.get("sources") or {}
        no_fc = (cfg.get("purchase_forecast") or {}).get("enabled") is False
        return tuple(r for r in ("zalyshky", "spysano") if (src.get(r) or {}).get("required") is False and no_fc)

    def set_profile(self, prof, initial=False):
        """1.21.0: Фольга / Лаки — які картки потрібні, які ховаються."""
        known = [self.profile_box.itemData(i) for i in range(self.profile_box.count())]
        prof = prof if prof in known or prof in ("foil", "lak", "both") else "foil"
        self.profile = prof
        self.ui["profile"] = prof
        idx = self.profile_box.findData(prof)
        if idx >= 0 and self.profile_box.currentIndex() != idx:
            self.profile_box.blockSignals(True)
            self.profile_box.setCurrentIndex(idx)
            self.profile_box.blockSignals(False)
        lak = prof == "lak"
        hidden = self._hidden_roles(prof)
        for sid, card in self.cards.items():
            card.required = sid in self.req()
            card.role_tag.setText(_U("Обов'язковий") if card.required else _U("Необов'язковий"))
            card.setHidden((sid in hidden) or (sid == "zayavky_lak" and prof != "both")
                           or (getattr(self, "orders_off", False) and sid in ("zayavky", "zayavky_lak") and not lak))
            if sid == "zayavky":
                card.title = _U("Заявки лаків") if lak else (_U("Заявки фольги") if prof == "both" else _U("Заявки та оплати"))
                card.title_lbl.setText(card.title)
        self.upd_btn.setToolTip((_U("Лаки: ") if lak else "")
                                + _U("Привести файл заявок до нового формату (ваш файл не змінюється — створюється новий)"))
        if not initial:
            prefs.save(self.ui)
            self.update_ready()
            if hasattr(self, "_check_timer"):
                self._check_timer.start()
            self.say(_U("Матеріал: ") + (_U("Лаки — потрібні Довідник ТМЦ і файл заявок лаків") if lak
                                     else _U("Обидва — Залишки, Списано, Довідник, Заявки фольги, Заявки лаків")
                                     if prof == "both" else _U("Фольга — Залишки, Списано, Довідник (+ Заявки)") if prof == "foil"
                                     else self.profile_box.currentText()))
            self._fill_missing_from_input()

    def paths(self):
        return {sid: (c.path if not c.isHidden() else "") for sid, c in self.cards.items()}

    # ---------- 1.31.0: один основний сценарій ----------
    def _toggle_files(self, on):
        self.files_box.setVisible(on)
        self.files_toggle.setText(("▾  " if on else "▸  ") + (_U("Сховати файли") if on else _U("Показати / змінити файли")))
        self._files_summary()

    def _files_summary(self):
        if not hasattr(self, "cards"):
            return
        got = [f"{c.title}: {os.path.basename(c.path)}" for c in self.cards.values() if c.path and not c.isHidden()]
        miss = [c.title for c in self.cards.values() if c.required and not c.path and not c.isHidden()]
        self.files_sum.setText((_U("Файли: ") + "; ".join(got) if got else _U("Файли ще не вибрано"))
                               + (_U(". Бракує: {p1}", p1=', '.join(miss)) if miss else ""))

    def _route_zayavky(self, path):
        """Файл заявок -> картка: лаки — «zayavky_lak» у режимі «Обидва», інакше «zayavky»."""
        if self.profile != "both":
            return "zayavky"
        try:
            from foilcast.engine.zayavky_file import detect_profile
            return "zayavky_lak" if detect_profile(path) == "lak" else "zayavky"
        except Exception:  # noqa: BLE001
            return "zayavky"

    def _roles_for_profile(self, roles):
        """Ролі з папки input (zayavky — фольга, zayavky_lak — лаки) -> картки поточного режиму."""
        roles = dict(roles)
        lak_file = roles.pop("zayavky_lak", None)
        if self.profile == "lak":
            if lak_file:
                roles["zayavky"] = lak_file
            elif roles.get("zayavky"):
                roles.pop("zayavky")       # файл фольги не підставляємо в лаки
        elif self.profile == "both" and lak_file:
            roles["zayavky_lak"] = lak_file
        return roles

    def _fill_missing_from_input(self):
        try:
            res = autofind.find_latest(self.input_dir())
        except Exception:  # noqa: BLE001
            return
        for sid, p in self._roles_for_profile(res["roles"]).items():
            card = self.cards.get(sid)
            if card is not None and not card.isHidden() and not card.path:
                card.set_path(p)
        self._files_summary()

    def update_ready(self):
        self._files_summary()
        paths = self.paths()
        req = self.req()
        n = sum(1 for sid in req if paths.get(sid))
        busy = self.thread is not None
        self.run_btn.setEnabled(n == len(req) and not busy)
        if busy:
            return
        if n == len(req):
            opt = [c.title for c in self.cards.values() if not c.required and not c.path and not c.isHidden()]
            pw = getattr(self, "precheck_warn", 0)
            self.ready_lbl.setText(_U("Обов'язкові файли вибрано — можна формувати")
                                   + (_U(" (без «{p1}»)", p1=', '.join(opt)) if opt else "")
                                   + (_U(" · ⚠ зауважень у файлах: {pw} (див. картки)", pw=pw) if pw else ""))
            return
        miss = [c.title for c in self.cards.values() if c.required and not c.path]
        self.ready_lbl.setText(_U("Не вибрано: ") + ", ".join(miss))

    def ask_mismatch(self, sid, path, res):
        want = self.cards[sid].title
        name = os.path.basename(path)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle(_U("Файл не підходить до цієї картки"))
        if res["status"] == "mismatch":
            real = self.cards[res["detected"]]
            box.setText(_U("«{name}» схожий на «{real_title}», а не на «{want}».", name=name, real_title=real.title, want=want))
            extra = _U("Ознака: {p1}.", p1=res['why'])
            if real.path and os.path.normcase(real.path) != os.path.normcase(path):
                extra += _U("\nУ картці «{real_title}» вже є файл {p1} — його буде замінено.", real_title=real.title, p1=os.path.basename(real.path))
            box.setInformativeText(extra)
            move = box.addButton(_U("Перенести до «{real_title}»", real_title=real.title), QMessageBox.AcceptRole)
            keep = box.addButton(_U("Все одно залишити в «{want}»", want=want), QMessageBox.DestructiveRole)
            cancel = box.addButton(_U("Скасувати"), QMessageBox.RejectRole)
            box.setDefaultButton(move)
        else:
            box.setText(_U("Не вдалося підтвердити, що «{name}» — це «{want}».", name=name, want=want))
            box.setInformativeText(_U("Причина: {p1}.", p1=res['why']))
            move = None
            keep = box.addButton(_U("Все одно використати як «{want}»", want=want), QMessageBox.DestructiveRole)
            cancel = box.addButton(_U("Скасувати"), QMessageBox.RejectRole)
            box.setDefaultButton(cancel)
        box.exec()
        clicked = box.clickedButton()
        if move is not None and clicked is move:
            return "move"
        if clicked is keep:
            return "keep"
        return "cancel"

    def place_file(self, sid, path):
        """Файл, обраний або перетягнутий саме в картку sid: перевіряємо роль за заголовками."""
        card = self.cards[sid]
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = validate_role(path, CARD_ROLE.get(sid, sid), self.eff_settings())
        finally:
            QApplication.restoreOverrideCursor()
        if res["status"] == "mismatch" and CARD_ROLE.get(sid) == res.get("detected"):
            res = {**res, "status": "ok"}
        if res["status"] == "ok":
            self._ensure_native_for([path])
            card.set_path(path)
            self.banner.hide()
            self.say(_U("{card_title} ← {p1} (роль підтверджено: {p2})", card_title=card.title, p1=os.path.basename(path), p2=res['why']))
            return True
        choice = self.ask_mismatch(sid, path, res)
        if choice == "move":
            target = self.cards[res["detected"]]
            target.set_path(path)
            self.banner.show_msg("ok", _U("«{p1}» перенесено до «{target_title}».", p1=os.path.basename(path), target_title=target.title))
            self.say(_U("{target_title} ← {p1} (перенесено з «{card_title}»)", target_title=target.title, p1=os.path.basename(path), card_title=card.title))
            return True
        if choice == "keep":
            if res["status"] == "mismatch":
                warn = _U("Увага: схоже на «{p1}» — перевірте", p1=self.cards[res['detected']].title)
            else:
                warn = _U("Увага: роль файла не підтверджено — перевірте")
            card.set_path(path, warn=warn)
            self.banner.show_msg("warn", _U("«{p1}» залишено в «{card_title}» на вашу відповідальність. Якщо це помилка — "
            "результат буде недостовірним або обробка завершиться помилкою.", p1=os.path.basename(path), card_title=card.title))
            self.say(_U("{card_title} ← {p1} (роль НЕ підтверджено, залишено вручну: {p2})", card_title=card.title, p1=os.path.basename(path), p2=res['why']))
            return True
        self.say(_U("Вибір файла {p1} для «{card_title}» скасовано", p1=os.path.basename(path), card_title=card.title))
        return False

    def pick_many(self):
        start = self.last_dir or os.path.join(app_root(), "input")
        files, _ = QFileDialog.getOpenFileNames(self, _U("Оберіть файли Залишки, Списано, Довідник, Заявки та оплати"),
                                                start, table_filter())
        if files:
            self.last_dir = os.path.dirname(files[0])
            self.assign_files(files)

    def assign_files(self, files):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            files = [os.path.normpath(f) for f in files]
            roles, rest = assign_roles(files, self.eff_settings())
            if rest:                       # 4.0: файли можуть бути в іншому форматі даних — запропонувати переключитися
                better = self._better_profile([p for p, _w in rest])
                if better and self._offer_profile_switch(better):
                    roles, rest = assign_roles(files, self.eff_settings())
        finally:
            QApplication.restoreOverrideCursor()
        roles = {(self._route_zayavky(p) if sid == "zayavky" else sid): p for sid, p in roles.items()}
        self._ensure_native_for(files)
        for sid, p in roles.items():
            self.cards[sid].set_path(p)
        msg = []
        if roles:
            msg.append(_U("Розпізнано: ") + ", ".join(f"{self.cards[s].title} ← {os.path.basename(p)}"
                                                  for s, p in roles.items()))
        if rest:
            msg.append(_U("Не розпізнано: ") + "; ".join(f"{os.path.basename(p)} ({why})" for p, why in rest))
            self.banner.show_msg("warn", "\n".join(msg) + _U("\nПризначте ці файли вручну кнопкою «Обрати…»."))
        else:
            self.banner.hide()
        self.say("\n".join(msg))

    def dragEnterEvent(self, e):
        if FileCard._excel_urls(e):
            e.acceptProposedAction()

    def dropEvent(self, e):
        files = FileCard._excel_urls(e)
        if files:
            self.assign_files(files)
            e.acceptProposedAction()

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, _U("Папка результату"), self.out_lbl.text())
        if d:
            self.out_lbl.setText(os.path.normpath(d))
            self.ui["out_dir"] = self.out_lbl.text()
            prefs.save(self.ui)

    def say(self, text):
        if not text:
            return
        self.log_view.appendPlainText(text)
        log.info(text)

    # ---------- обробка ----------
    def _confirm_preflight(self, paths):
        if self.precheck_failed:
            self.banner.show_msg("err", _U("Не вдалося перевірити вхідні файли. Виправте проблему й перевірте ще раз."))
            return False
        results = self.precheck_result
        errors = [(self.cards[sid].title, result["error"]) for sid, result in results.items()
                  if sid in self.cards and result.get("error")]
        if errors:
            self.banner.show_msg("err", _U("Не вдалося перевірити: ") + "; ".join(
                f"{title}: {message}" for title, message in errors))
            return False
        changed = [self.cards[sid].title for sid, path in paths.items() if path
                   and results.get(sid, {}).get("changed_during_check")]
        if changed:
            self.banner.show_msg("warn", _U("Під час перевірки змінилися файли: ") + ", ".join(changed)
                                 + _U(". Перевірте їх ще раз."))
            return False

        selected = []
        issue_counts = {}
        severity = {1: 0, 2: 0, 3: 0}
        for sid, path in paths.items():
            if not path:
                continue
            result = results.get(sid, {})
            date = result.get("data_date")
            date_text = _U("дані станом на {date:%d.%m.%Y}", date=date) if date else _U("дату даних не визначено")
            basis = result.get("date_source", "")
            basis_text = f" ({basis})" if basis else ""
            info = result.get("info", "")
            modified = result.get("file_mtime")
            modified_text = _U("; файл змінено {modified:%d.%m.%Y %H:%M}", modified=modified) if modified else ""
            metrics = []
            for metric in result.get("metrics", {}).get("metrics", []):
                amount = f"{metric['value']:,.3f}".rstrip("0").rstrip(".").replace(*_i18n.thousands_sep("ui"))
                metrics.append(f"{metric['title']}: {amount} {metric.get('unit', '')}".strip())
            totals = _U("; контрольні підсумки: {p1}", p1='; '.join(metrics)) if metrics else ""
            selected.append(f"• {self.cards[sid].title}: {os.path.basename(path)}"
                            f" — {info}; {date_text}{basis_text}{modified_text}{totals}")
            for kind, count in result.get("issues", {}).items():
                issue_counts[kind] = issue_counts.get(kind, 0) + count
            for level, count in result.get("severity", {}).items():
                severity[level] = severity.get(level, 0) + count
        global_result = results.get("_global", {})
        for kind, count in global_result.get("issues", {}).items():
            issue_counts[kind] = issue_counts.get(kind, 0) + count
        for level, count in global_result.get("severity", {}).items():
            severity[level] = severity.get(level, 0) + count

        critical = severity.get(1, 0)
        detail_lines = []
        for sid, candidates in self.input_candidates.items():
            selected_path = paths.get(sid)
            if not candidates or not selected_path or candidates[0]["path"] != selected_path or len(candidates) < 2:
                continue
            detail_lines.append(_U("Кандидати для «{p1}» (автоматично вибрано перший): ", p1=self.cards[sid].title)
                                + "; ".join(os.path.basename(c["path"]) for c in candidates))
        summary_text = (
            (_U("Є зауваження, які треба виправити. Перевірте їх перед продовженням.\n\n")
             if critical else _U("Перевірте, що вибрані правильні файли й дата звіту.\n\n"))
            + "\n".join(selected)
            + (_U("\n\nУВАГА: ви вже формували звіт за цими файлами {p1}.", p1=getattr(self, '_repeat_run_time', ''))
               if getattr(self, "_repeat_run_time", "") else "")
            + _U("\n\nПапка результату: {p1}", p1=self.out_lbl.text())
            + _U("\nЗвіт включає лише позиції із залишком, списанням або заявкою.")
            + (_U("\nЗауважень: треба виправити — {p1}, варто перевірити — {p2}, для інформації — {p3}.", p1=severity.get(1, 0), p2=severity.get(2, 0), p3=severity.get(3, 0)))
        )
        # 1.31.0: зауваження людською мовою «Що сталося → Де → Що зробити» (коди — лише в журналі)
        try:
            from foilcast.engine.settings import load_effective as _le
            _eff = _le()[0]
        except Exception:  # noqa: BLE001
            _eff = {}
        items = []
        for sid, path in list(paths.items()) + [("_global", None)]:
            if sid != "_global" and not path:
                continue
            for it in results.get(sid, {}).get("items", []):
                if problem_info.visible(it.get("kind"), _eff, "app"):
                    items.append(it)
        items.sort(key=lambda it: it["level"])
        for kind, count in sorted(issue_counts.items()):
            self.say(_U("Перевірка: {kind} = {count}", kind=kind, count=count))
        for line in detail_lines:
            self.say(line)
        if global_result.get("error"):
            items.append({"group": problem_info.GROUPS[1], "level": 1, "what": global_result["error"],
                          "where": _U("загалом"), "todo": _U("Виправте й перевірте ще раз."),
                          "text": global_result["error"], "path": None, "sheet": None, "row": None})
        if not critical and not self.ui.get("precheck_always"):
            # 1.33.0: «Від відкриття до плану оплат — не більше 3 дій»: без критичних зауважень вікно не показується;
            # «Варто перевірити» / «Для інформації» — у листі «Проблеми» і в підсумку після формування
            self.say(_U("Перевірка перед формуванням: критичних немає; варто перевірити — {p1}, для "
            "інформації — {p2}", p1=severity.get(2, 0), p2=severity.get(3, 0)))
            return all(result.get("signature") == precheck.file_signature(path)
                       for sid, path in paths.items() if path
                       for result in [results.get(sid, {})]) or self._changed_after_check()
        dlg = PrecheckDialog(summary_text, items, self, critical=critical)
        self.precheck_dialog = dlg
        ok = dlg.exec() == PrecheckDialog.Accepted
        self.precheck_dialog = None
        if not ok:
            return False
        if any(result.get("signature") != precheck.file_signature(path)
               for sid, path in paths.items() if path
               for result in [results.get(sid, {})]):
            self.banner.show_msg("warn", _U("Один із файлів змінився після перевірки. Натисніть «Сформувати» ще раз."))
            return False
        return True

    def _offer_file_update(self, paths):
        """1.33.0: файл заявок старого формату оновлюється сам (спершу копія). -> False лише при помилці оновлення."""
        from foilcast.engine import zayavky_file
        if not S_profile_legacy(self.input_profile):      # автооновлення стосується лише Excel-файла заявок власного формату
            return True
        for sid in ("zayavky", "zayavky_lak"):
            path = paths.get(sid)
            if not path or not os.path.isfile(path):
                continue
            try:
                why = zayavky_file.needs_update(path)
            except Exception:  # noqa: BLE001
                why = None
            if not why:
                continue
            if not self.ui.get("auto_update_zayavky", True):
                self.say(_U("Файл заявок старого формату ({why}) — автооновлення вимкнено (auto_update_zayavky)", why=why))
                continue
            # 1.33.0: без запитання — копія в «Резервні копії» робиться завжди, дані й ручні суми зберігаються
            self.say(_U("Файл заявок старого формату ({why}) — оновлюю автоматично, з копією", why=why))
            prof = "lak" if (sid == "zayavky_lak" or self.profile == "lak") else None
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                info, backup = zayavky_file.update_in_place(path, profile=prof)
            except Exception as exc:  # noqa: BLE001
                log.error("Автооновлення файла заявок:\n%s", traceback.format_exc())
                self.banner.show_msg("err", _U("Файл заявок не оновлено: {exc}", exc=exc))
                return False
            finally:
                QApplication.restoreOverrideCursor()
            self.cards[sid].set_path(path)
            self.say(_U("Файл заявок оновлено: {path}; копія: {backup}; заявок {p1}", path=path, backup=backup, p1=info['rows_data']))
            self.banner.show_msg("ok", _U("Файл «{p1}» оновлено. Копія: {backup}", p1=os.path.basename(path), backup=backup))
        return True

    def open_problems(self):
        if self.last_output and os.path.isfile(self.last_output):
            self.say(open_in_excel(self.last_output, terms.sheet("problems"), 1))

    def open_html(self):
        if self.last_html and os.path.isfile(self.last_html):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_html))

    def open_lak_result(self):
        if self.last_lak_output and os.path.isfile(self.last_lak_output):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_lak_output))

    def start(self):
        if self.thread is not None:
            return
        paths = self.paths()
        missing = [c.title for c in self.cards.values() if c.required and not c.path]
        if missing:
            self.banner.show_msg("warn", _U("Оберіть файл(и): ") + ", ".join(missing))
            return
        chosen = [p for p in paths.values() if p]
        if len({os.path.normcase(p) for p in chosen}) < len(chosen):
            self.banner.show_msg("err", _U("Для різних ролей вибрано той самий файл."))
            return
        missing_paths = [p for p in chosen if not os.path.isfile(p)]
        if missing_paths:
            self.banner.show_msg("err", _U("Не знайдено файл(и): ") + ", ".join(os.path.basename(p)
                                                                           for p in missing_paths))
            return
        self._check_timer.stop()
        if not self._offer_file_update(paths):
            return
        paths = self.paths()
        self.run_precheck()
        sig = prefs.run_signature(paths)
        prior = (self.ui.get("last_runs") or {}).get(sig)
        self._repeat_run_time = prior or ""
        if not self._confirm_preflight(paths):
            return
        self.ui.setdefault("last_runs", {})[sig] = dt.datetime.now().strftime(_i18n.strf_date(_i18n.ui_lang()) + " %H:%M")
        if len(self.ui["last_runs"]) > 100:
            self.ui["last_runs"] = dict(list(sorted(self.ui["last_runs"].items()))[-100:])
        overrides = {"only_with_activity": True, "profile": "foil" if self.profile == "both" else self.profile,
                     **self.profile_overrides()}
        jobs = None
        if self.profile == "both":
            foil_paths = {k: v for k, v in paths.items() if k != "zayavky_lak"}
            lak_paths = {"dovidnyk": paths.get("dovidnyk"), "zayavky": paths.get("zayavky_lak")}
            jobs = [(_U("Фольга"), foil_paths, overrides),
                    (_U("Лаки"), lak_paths, {"only_with_activity": True, "profile": "lak", **self.profile_overrides()})]
        self.ui["last_files"] = {k: v for k, v in paths.items() if v}
        self.ui["out_dir"] = self.out_lbl.text()
        self.ui["last_dir"] = self.last_dir
        prefs.save(self.ui)
        self.banner.hide()
        self.result_card.hide()
        for c in self.cards.values():
            c.set_path(c.path)
        self._check_timer.stop()
        self.log_view.clear()
        self.say(_U("Старт обробки"))
        self.bar.setValue(0)
        self.bar.setVisible(True)
        self.thread = QThread(self)
        self.worker = Worker({k: v for k, v in paths.items() if k != "zayavky_lak"}, self.out_lbl.text(),
                             overrides, jobs)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self.on_progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.cancelled.connect(self.on_cancelled)
        for sig in (self.worker.done, self.worker.failed, self.worker.cancelled):
            sig.connect(self.thread.quit)
        self.thread.finished.connect(self.cleanup)
        self.set_busy(True)
        self.thread.start()

    def set_busy(self, busy):
        self.cancel_btn.setEnabled(busy)
        for w in (self.multi_btn, self.input_btn, self.upd_btn, self.new_btn, self.settings_btn, self.profile_box,
                  self.out_pick_btn, self.data_btn, self.format_box, self.orders_chk,
                  *[c.pick_btn for c in self.cards.values()],
                  *[c.clear_btn for c in self.cards.values()]):
            w.setEnabled(not busy)
        self.run_btn.setEnabled(not busy)
        if busy:
            self.ready_lbl.setText(_U("Обробка…"))
        else:
            self.update_ready()

    def cancel(self):
        if self.worker:
            self.worker.cancel_event.set()
            self.statusBar().showMessage(_U("Скасування…"))

    @Slot(int, str)
    def on_progress(self, pct, msg):
        self.bar.setValue(pct)
        self.statusBar().showMessage(f"{pct}% · {msg}")
        self.say(f"{pct:3d}% {msg}")

    @Slot(dict)
    def on_done(self, res):
        self.last_output = res["output_path"]
        self.say(_U("Результат: {p1}", p1=res['output_path']))
        ex_ = res.get("exports") or {}
        self.last_html = ex_.get("html")
        self.html_btn.setVisible(bool(self.last_html))
        if self.last_html:
            self.say(_U("Копія без Excel: {p1}", p1=self.last_html))
        self.last_plan = res.get("payplan_summary")
        self.plan_btn.setVisible(True)          # 1.33.0: завжди — 3-тя дія «План оплат»
        if self.last_plan:
            self.say(_U("План оплат (фольга + лаки): {self_last_plan}", self_last_plan=self.last_plan))
        self.say(_U("Позицій: {p1}; рядків у джерелах: {p2}; місяці: {p3}", p1=res['items'], p2=res['sources'], p3=', '.join(res['months']) or '—'))
        if res.get("today"):
            self.say(_U("Дата звіту: {p1:%d.%m.%Y} ({p2})", p1=res['today'], p2=res.get('today_src', '')))
        z = res.get("zayavky")
        if z:
            self.say(_U("Заявки та оплати: партій {p1} ({p2} кодів, з кількома партіями: {p3}; виключено з "
            "«Прихід»: {p4}); сьогодні = {p5:%d.%m.%Y} ({p6})", p1=z['batches'], p2=z['codes'], p3=z['multi'], p4=z.get('arrived', 0), p5=z['today'], p6=z['today_src']))
        chg = (res.get("stats") or {}).get("changes")
        if chg:
            self.say(_U("З попереднього звіту: нових заявок {p1}, оплачено частин {p2} ({p3}), прийшло {p4}, "
            "змінився стан {p5} — лист «Що змінилося»", p1=chg['new'], p2=chg['paid'], p3=_money(chg), p4=chg['arrived'], p5=chg['state']))
        nprob = sum(res["problems"].values())
        if res.get("problems_hidden"):
            self.say(_U("Приховано попереджень (вимкнено в «Налаштування» → «Попередження…»): ")
                     + ", ".join(f"{k}={v}" for k, v in res["problems_hidden"].items()))
        if res["problems"]:
            self.say(_U("Проблеми (лист «Проблеми»): ") + ", ".join(f"{k}={v}" for k, v in res["problems"].items()))
        for w in res["warnings"]:
            self.say("⚠ " + w)
        runs = res.get("_runs") or [res]
        self.result_file.setText("\n".join(r["output_path"] for r in runs))
        self.summary_lbl.setText("\n".join(run_summary.summary_line(r, r.get("_label", "")) for r in runs))
        for r in runs:
            self.say(run_summary.summary_line(r, r.get("_label", "")))
        self.last_lak_output = runs[1]["output_path"] if len(runs) > 1 else None
        self.lak_btn.setVisible(bool(self.last_lak_output))
        self.show_kpi(res.get("kpi"), bool(z))
        self.st_items.set(f"{res['items']:,}".replace(*_i18n.thousands_sep("ui")))
        self.st_months.set(len(res["months"]))
        self.st_batches.set(z["batches"] if z else "—")
        self.st_problems.set(nprob, warn=nprob > 0)
        self.st_time.set(res["seconds"])
        self.changes_lbl.setText(
            (_U("З попереднього звіту: нових заявок {p1} · оплачено {p2} на {p3} · прийшло {p4} · "
            "змінився стан {p5} (лист «Що змінилося»)", p1=chg['new'], p2=chg['paid'], p3=_money(chg), p4=chg['arrived'], p5=chg['state']))
            if chg else _U("Порівняння з попереднім звітом з'явиться, коли в папці результату буде попередній звіт."))
        self.months_lbl.setText(_U("Місяці: ") + (", ".join(res["months"]) or "—"))
        sev = res.get("severity") or {}
        self.problems_lbl.setText(
            (_U("Лист «Проблеми»: критично — {p1}, перевірити — {p2}, інфо — {p3}. У файлі на кожну "
            "проблему є підказка «Що зробити». Перший лист «Огляд» — що робити сьогодні.", p1=sev.get(1, 0), p2=sev.get(2, 0), p3=sev.get(3, 0)))
            if res["problems"] else _U("Проблем не виявлено. Перший лист файла «Огляд» — що робити сьогодні."))
        self.problems_lbl.setObjectName("muted")
        repolish(self.problems_lbl)
        self.result_card.show()
        serious = [w for w in res["warnings"] if is_serious(w)]
        if serious:
            self.banner.show_msg("warn", "\n\n".join(serious))
        else:
            self.banner.show_msg("ok", _U("Зведення сформовано. Підсумки груп Excel обчислить під час відкриття файла.")
                                 + (_U(" Заявки: одна партія — у рядку позиції; кілька — підсумок у рядку позиції, партії "
            "під кнопкою «+».") if z else ""))
        self.statusBar().showMessage(_U("Готово за {p1} с", p1=res['seconds']))
        QTimer.singleShot(0, lambda: self.scroll.ensureWidgetVisible(self.result_card))

    @Slot(str)
    def on_failed(self, msg):
        self.say(_U("Помилка: ") + msg)
        self.banner.show_msg("err", msg)
        for sid, c in self.cards.items():
            if f"«{c.title}»" in msg:
                c.mark_error(_U("Помилка: див. повідомлення нижче"))
        self.statusBar().showMessage(_U("Помилка"))

    @Slot()
    def on_cancelled(self):
        self.say(_U("Скасовано користувачем. Файл результату не створено."))
        self.banner.show_msg("warn", _U("Скасовано. Файл результату не створено."))
        self.statusBar().showMessage(_U("Скасовано"))

    @Slot()
    def cleanup(self):
        self.bar.setVisible(False)
        if self.worker:
            self.worker.deleteLater()
        if self.thread:
            self.thread.deleteLater()
        self.worker = None
        self.thread = None
        self.set_busy(False)

    def show_kpi(self, k, has_z):
        if not k:
            for t in (self.k_overdue, self.k_soon, self.k_orders, self.k_deficit):
                t.set("—", "")
            return
        if has_z:
            from foilcast.engine.analytics import money_text

            def mv(total, by):
                by = k.get(by) or {}
                if not total and not any(by.values()):
                    return "0"                       # 1.33.0: без «0 $», коли заявки в іншій валюті
                return money(total) if set(by) <= {"USD"} else money_text(by)   # 1.20.0: кожна валюта окремо
            mk_ = lambda key: money_text(k[key]) if any((k.get(key) or {}).values()) else "0"
            self.k_overdue.set(mv(k["overdue_sum"], "overdue_by_cur"),
                               _U("платежів: {p1} · + націнка {p2}", p1=k['overdue_n'], p2=mk_('overdue_mk_by_cur')),
                               "bad" if k["overdue_sum"] > 0 else "good")
            self.k_soon.set(mv(k["soon_sum"], "soon_by_cur"),
                            _U("платежів: {p1} · до {p2} дн. · + націнка {p3}", p1=k['soon_n'], p2=k['days_ahead'], p3=mk_('soon_mk_by_cur')),
                            "warn" if k["soon_sum"] > 0 else "good")
            self.k_soon.findChild(QLabel, "kpiTitle").setText(_U("До оплати {p1} днів", p1=k['days_ahead']))
        else:
            self.k_overdue.set("—", _U("файл «Заявки та оплати» не вибрано"))
            self.k_soon.set("—", _U("файл «Заявки та оплати» не вибрано"))
        self.k_orders.set(str(k["order_now"]),
                          (_U("з них запізно: {p1} · ", p1=k['order_late']) if k["order_late"] else "")
                          + (f"≈ {money(k['order_now_sum'])}" if k["order_now_sum"] else _U("сума — див. прогноз")),
                          "bad" if k["order_late"] else ("warn" if k["order_now"] else "good"))
        self.k_deficit.set(str(k["deficit"]), _U("див. лист «Прогноз закупівель»"), "warn" if k["deficit"] else "good")

    # ---------- A1/A2: файли при запуску ----------
    def input_dir(self):
        return os.path.join(app_root(), "input")

    def startup_files(self):
        """Запуск: спершу найсвіжіші за даними файли з input; якщо там порожньо — останні використані."""
        if self.load_from_input(announce=True, quiet_if_none=True):
            return
        restored = {k: v for k, v in (self.ui.get("last_files") or {}).items()
                    if k in self.cards and v and os.path.isfile(v)}
        for sid, p in restored.items():
            self.cards[sid].set_path(p)
        if restored:
            ready = all(self.cards[s].path for s in self.req())
            self.banner.show_msg("ok", _U("Підставлено файли з минулого запуску ({p1}).", p1=len(restored)),
                                 _U("Сформувати") if ready else None, self.start if ready else None)
            self.say(_U("Файли з минулого запуску: ") + ", ".join(os.path.basename(p) for p in restored.values()))

    def load_from_input(self, announce=False, quiet_if_none=False):
        res = autofind.find_latest(self.input_dir(), self.eff_settings())
        hint = res.get("profile_hint")
        if hint and hint != self.input_profile and hint in input_profiles.available():
            self.set_input_profile(hint)            # у input лежить нейтральна книга/пакет: формат даних — нейтральний
            res = autofind.find_latest(self.input_dir(), self.eff_settings())
        roles = self._roles_for_profile(res["roles"])
        self.input_candidates = res.get("candidates", {})
        if not roles:
            if not quiet_if_none:
                for card in self.cards.values():
                    card.set_path("")
                self.input_candidates = {}
                self.banner.show_msg("warn", _U("У папці input ({p1}) не знайдено файлів Excel, які програма впізнає. Покладіть туди "
            "4 файли або оберіть їх вручну.", p1=self.input_dir()))
            return False
        for card in self.cards.values():
            card.set_path("")
        for sid, p in roles.items():
            self.cards[sid].set_path(p)
        ready = all(self.cards[s].path for s in self.req())
        # 1.31.0: усе знайдено — картки згортаються, лишається велика кнопка «Сформувати звіт»
        self.files_toggle.setChecked(not ready)
        self._files_summary()
        names = ", ".join(c.title for sid, c in self.cards.items() if sid in roles)
        selected = res.get("selected", {})
        selected_text = "; ".join(
            f"{self.cards[sid].title}: {os.path.basename(info['path'])} ({info['selection_basis']})"
            for sid, info in selected.items() if sid in roles)
        if announce:
            if ready:
                self.banner.show_msg(
                    "ok", _U("Вибрано у папці input: {selected_text}. Перед формуванням програма покаже перевірку "
            "файлів і дат.", selected_text=selected_text),
                    _U("Перевірити й сформувати"), self.start)
            else:
                miss = ", ".join(c.title for c in self.cards.values() if c.required and not c.path)
                self.banner.show_msg("warn", _U("У папці input знайдено: {names}. Бракує: {miss}.", names=names, miss=miss))
        self.say(_U("Папка input: ") + ", ".join(f"{self.cards[s].title} ← {os.path.basename(p)}" for s, p in roles.items())
                 + (_U("; пропущено: {p1}", p1=len(res['skipped'])) if res["skipped"] else ""))
        for path, reason in res.get("skipped", []):
            self.say(_U("Не вибрано {p1}: {reason}", p1=os.path.basename(path), reason=reason))
        return True

    # ---------- A5: перевірка перед запуском ----------
    def run_precheck(self):
        paths = {sid: c.path for sid, c in self.cards.items()
                 if c.path and os.path.isfile(c.path) and not c.isHidden()}
        if not paths:
            self.precheck_result = {}
            self.precheck_global = {}
            self.precheck_failed = True
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            from foilcast.engine.settings import load_effective as _le
            lak_path = paths.pop("zayavky_lak", None)
            prof = "foil" if self.profile == "both" else self.profile
            res = precheck.check(paths, _le(overrides={"profile": prof, **self.profile_overrides()})[0])
            if lak_path:
                lp = {"zayavky": lak_path}
                if paths.get("dovidnyk"):
                    lp["dovidnyk"] = paths["dovidnyk"]
                res["zayavky_lak"] = precheck.check(lp, _le(overrides={"profile": "lak", **self.profile_overrides()})[0])["zayavky"]
            self.precheck_failed = False
        except Exception as exc:  # noqa: BLE001
            log.warning("precheck: %s", traceback.format_exc())
            res = {}
            self.precheck_failed = True
            self.say(_U("Перевірку перед запуском не виконано ({p1})", p1=type(exc).__name__))
        finally:
            QApplication.restoreOverrideCursor()
        self.precheck_result = res
        self.precheck_global = res.get("_global", {})
        warn_total = 0
        for sid, r in res.items():
            if sid == "_global":
                continue
            card = self.cards[sid]
            if r["error"]:
                card.set_check("✖ " + r["error"], "err")
                warn_total += 1
            elif r["issues"]:
                n = sum(r["issues"].values())
                warn_total += n
                data_date = r.get("data_date")
                data_info = _U(" · дані станом на {data_date:%d.%m.%Y}", data_date=data_date) if data_date else ""
                txt = f"✔ {r['info']}{data_info} · ⚠ {precheck.describe_issues(r['issues'])}"
                if r.get("stale"):
                    txt += "\n⚠ " + "\n⚠ ".join(r["stale"])
                card.set_check(txt, "warn")
            else:
                data_date = r.get("data_date")
                data_info = _U(" · дані станом на {data_date:%d.%m.%Y}", data_date=data_date) if data_date else ""
                card.set_check(f"✔ {r['info']}{data_info}", "ok")
        if self.precheck_global.get("issues"):
            warn_total += sum(self.precheck_global["issues"].values())
            self.banner.show_msg("warn", _U("Перевірте загальні зауваження перед формуванням: ")
                                 + precheck.describe_issues(self.precheck_global["issues"]))
        self.precheck_warn = warn_total
        self.update_ready()

    # ---------- 4.0: формат даних, режим без заявок, шаблони, ввід, майстер ----------
    def _fill_formats(self):
        """Список форматів вхідних даних: вбудовані + профілі користувача (майстер імпорту)."""
        titles = {"example_ua_two_row": _U("Як у вашій обліковій системі (@@ERP@@ / 1С)"), "foilcast_native": _U("Нейтральний формат FoilCast (шаблон)")}
        self.format_box.blockSignals(True)
        self.format_box.clear()
        order = {"example_ua_two_row": 0, "foilcast_native": 1}
        for pid in sorted(input_profiles.available(), key=lambda x: (order.get(x, 2), x)):
            if pid.startswith("test_"):
                continue
            try:
                title = titles.get(pid) or input_profiles.load(pid).get("title") or pid
            except input_profiles.ProfileError:
                continue
            self.format_box.addItem(title, pid)
        idx = self.format_box.findData(self.input_profile)
        if idx < 0:                                    # профіль зник (видалили файл) — повертаємося до типового
            self.input_profile = "example_ua_two_row"
            idx = max(0, self.format_box.findData(self.input_profile))
        self.format_box.setCurrentIndex(idx)
        self.format_box.blockSignals(False)

    def eff_settings(self):
        """Налаштування з урахуванням вибраного формату даних (для розпізнавання ролей, перевірок і запуску)."""
        from foilcast.engine.settings import load_effective as _le
        return _le(overrides=self.profile_overrides())[0]

    def profile_overrides(self):
        ov = {"input_profile": self.input_profile, "language": {"report": self.ui.get("report_language", "auto")}}
        if self.orders_off:
            ov["inputs"] = {"orders": "off"}
        return ov

    def _refresh_material_choices(self):
        """6.0: вибір «Матеріал» (Фольга / Лаки / Обидва) — лише якщо профіль описує додатковий матеріал; інакше ховається."""
        from foilcast.engine import settings as _S
        try:
            mats = _S.defaults_for(self.input_profile).get("profiles") or {}
        except Exception:                                       # noqa: BLE001 — зламаний профіль не повинен ламати вікно
            mats = {}
        has_extra = bool(mats)
        # 0.7.0: перелік матеріалів — з профілю (основний + business.materials); «Обидва» — лише для фольги + лаків
        cur = self.profile
        self.profile_box.blockSignals(True)
        self.profile_box.clear()
        self.profile_box.addItem(_profile_titles()["foil"], "foil")
        for mid, m in mats.items():
            t_ = m.get("title")
            t_ = (t_.get(_i18n.ui_lang()) or t_.get("en") or next(iter(t_.values()))) if isinstance(t_, dict) and t_ else \
                (_profile_titles().get(mid) or (t_ if isinstance(t_, str) and t_ else mid))
            self.profile_box.addItem(t_, mid)
        if "lak" in mats:
            self.profile_box.addItem(_profile_titles()["both"], "both")
        self.profile_box.blockSignals(False)
        if self.profile_box.findData(cur) >= 0:
            self.profile_box.setCurrentIndex(self.profile_box.findData(cur))
        for w in (self.material_lbl, self.profile_box):
            w.setVisible(has_extra)
        if self.profile_box.findData(self.profile) < 0:
            self.set_profile("foil", initial=True)

    def set_input_profile(self, pid, initial=False):
        if not pid or pid == self.input_profile and not initial:
            return
        self.input_profile = pid
        self.ui["input_profile"] = pid
        S_activate(pid)                                         # 6.0: назви, схема оплат і валюти нового профілю
        self._refresh_material_choices()
        idx = self.format_box.findData(pid)
        if idx >= 0 and self.format_box.currentIndex() != idx:
            self.format_box.blockSignals(True)
            self.format_box.setCurrentIndex(idx)
            self.format_box.blockSignals(False)
        if not initial:
            prefs.save(self.ui)
            self.say(_U("Формат даних: {p1}", p1=self.format_box.currentText()))
            self.update_ready()
            self._check_timer.start()

    def set_orders_off(self, on):
        self.orders_off = bool(on)
        self.ui["orders_off"] = self.orders_off
        if hasattr(self, "orders_chk") and self.orders_chk.isChecked() != self.orders_off:
            self.orders_chk.blockSignals(True)
            self.orders_chk.setChecked(self.orders_off)
            self.orders_chk.blockSignals(False)
        for sid in ("zayavky", "zayavky_lak"):
            if sid in self.cards and self.profile != "lak":
                self.cards[sid].setHidden(self.orders_off or (sid == "zayavky_lak" and self.profile != "both"))
        prefs.save(self.ui)
        self.say(_U("Режим: лише залишки і списання") if self.orders_off else _U("Режим: із заявками й оплатами (за наявності файла)"))
        self.update_ready()
        self._check_timer.start()

    def _ensure_native_for(self, files):
        """Книга/пакет із аркушами stock, consumption, items, orders — це нейтральний формат: переключаємо формат даних."""
        from foilcast.engine.detect import roles_in_file
        if self.input_profile != "foilcast_native" and any(roles_in_file(p) for p in files) \
                and "foilcast_native" in input_profiles.available():
            self.set_input_profile("foilcast_native")
            self.banner.show_msg("ok", _U("Файл у нейтральному форматі FoilCast (аркуші stock, consumption, items, orders): "
            "формат даних переключено на «Нейтральний»."))
            return True
        return False

    def _better_profile(self, files):
        """Для нерозпізнаних файлів — найкращий НЕ активний профіль, якщо він один для всіх, що збіглися."""
        from foilcast.importers import mapping as _M
        found = set()
        for p in files:
            try:
                r = _M.find_profiles_for(p)
            except Exception:                                  # noqa: BLE001
                r = []
            r = [x for x in r if x[0] != self.input_profile]
            if r:
                found.add(r[0][0])
        return next(iter(found)) if len(found) == 1 else None

    def _offer_profile_switch(self, pid):
        try:
            title = input_profiles.load(pid).get("title") or pid
        except input_profiles.ProfileError:
            return False
        ans = QMessageBox.question(self, _U("Інший формат даних"),
                                   _U("Файли схожі на формат «{title}», а вибрано «{p1}».\n\nПереключити формат даних і "
            "розпізнати файли знову?", title=title, p1=self.format_box.currentText()))
        if ans == QMessageBox.Yes:
            self.set_input_profile(pid)
            return True
        return False

    def data_dir(self):
        d = self.ui.get("data_dir") or os.path.join(app_root(), "data")
        return d

    def open_template(self):
        from .template_dialog import TemplateDialog
        dlg = TemplateDialog(self, self.input_dir(), _i18n.report_lang(), orders_enabled=not self.orders_off)
        dlg.exec()
        if dlg.created:
            if self.ui.get("report_language", "auto") != "auto" or dlg.lang.currentData() != _i18n.report_lang():
                self.say(_U("Шаблон створено мовою: {lang}", lang=_i18n.LANG_NAMES[dlg.lang.currentData()]))
            self.banner.show_msg("ok", _U("Шаблон створено: ") + ", ".join(os.path.basename(p) for p in dlg.created)
                                       + _U(". Заповніть його й додайте у програму (перетягніть у вікно або покладіть у папку input)."))
        return dlg

    def open_wizard(self, path="", entity="stock"):
        from .mapping_wizard import MappingWizard
        dlg = MappingWizard(self, path, entity)
        dlg.exec()
        if dlg.saved_id:
            self._fill_formats()
            self.set_input_profile(dlg.saved_id)
            self.banner.show_msg("ok", _U("Профіль «{dlg_saved_id}» збережено й вибрано як формат даних.", dlg_saved_id=dlg.saved_id))
        return dlg

    def open_data_entry(self):
        from foilcast.model import tablemodel as TM
        from .data_entry import DataEntryDialog
        ws = TM.Workspace(self.data_dir(), TM.Settings(), _i18n.report_lang())
        try:
            ws.load()
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, _U("Дані не прочитано"), _U("Не вдалося прочитати збережені дані з {ws_folder}:\n{exc}", ws_folder=ws.folder, exc=exc))
        dlg = DataEntryDialog(self, ws, orders_enabled=not self.orders_off)
        dlg.exec()
        if dlg.generate:
            self.use_workspace(ws)
        return dlg

    def use_workspace(self, ws):
        """Введені дані -> картки файлів (нейтральний формат) і запуск звіту."""
        from foilcast.model import schema as _S
        self.set_input_profile("foilcast_native")
        paths = ws.paths(include_orders=not self.orders_off)
        for card in self.cards.values():
            card.set_path("")
        role_card = {"zalyshky": "zalyshky", "spysano": "spysano", "dovidnyk": "dovidnyk", "zayavky": "zayavky"}
        for role, p in paths.items():
            self.cards[role_card[role]].set_path(p)
        self.files_toggle.setChecked(False)
        self.say(_U("Дані з вікна вводу: ") + ", ".join(f"{_S.ENTITIES[_S.ROLE_TO_ENTITY[r]].id}: {os.path.basename(p)}" for r, p in paths.items()))
        self.update_ready()
        if all(self.cards[s].path for s in self.req()):
            self.start()

    def export_orders(self):
        from foilcast.importers import convert as _conv
        src = self.cards["zayavky"].path
        if not src or not os.path.isfile(src):
            QMessageBox.information(self, _U("Експорт заявок"), _U("Спершу виберіть файл заявок (картка «Заявки та оплати») або введіть заявки вручну "
            "(«Дані» → «Ввести дані вручну…» → вкладка «Заявки»)."))
            return []
        out, _flt = QFileDialog.getSaveFileName(self, _U("Експорт заявок"), os.path.join(self.last_dir or app_root(), "orders_export"),
                                                "Excel (*.xlsx);;CSV (*.csv);;OpenDocument (*.ods);;JSON (*.json)",
                                                options=QFileDialog.DontConfirmOverwrite)
        if not out:
            return []
        ext = os.path.splitext(out)[1].lower().lstrip(".") or "xlsx"
        ext = ext if ext in ("csv", "xlsx", "ods", "json") else "xlsx"
        try:
            files, _p = _conv.convert({"zayavky": src}, os.path.dirname(out) or ".", _i18n.report_lang(), ext,
                                      self.profile_overrides(), name=os.path.splitext(os.path.basename(out))[0])
        except Exception as exc:                                 # noqa: BLE001 — зрозуміле повідомлення замість краху
            QMessageBox.warning(self, _U("Експорт заявок"), _U("Не вдалося: {exc}", exc=exc))
            return []
        self.banner.show_msg("ok", _U("Заявки експортовано: ") + ", ".join(os.path.basename(f) for f in files))
        return files

    # ---------- A3 / A4 ----------
    def open_settings(self):
        dlg = SettingsDialog(self)
        if dlg.exec() and dlg.saved_path:
            self.banner.show_msg("ok", _U("Налаштування збережено. Вони діють з наступного формування звіту."))
            self.say(_U("Налаштування збережено: {dlg_saved_path}", dlg_saved_path=dlg.saved_path))
            self._check_timer.start()

    def create_reference(self):
        """D3: еталон з файлів у картках (знеособлено). Повертає текст для вікна «Налаштування»."""
        from foilcast.engine import reference
        paths = {sid: c.path for sid, c in self.cards.items() if c.path and os.path.isfile(c.path)}
        if not all(paths.get(s) for s in REQUIRED):
            return _U("Спершу оберіть файли (щонайменше Залишки, Списано, Довідник) у головному вікні.")
        key = os.path.join(app_root(), "output", f"reference_key_{dt.datetime.now():%Y%m%d_%H%M%S}.csv")
        r = reference.create(paths, key_path=key)
        self.say(_U("Еталон створено: {p1} (кодів {p2}); ключ кодів: {key}", p1=r['ref_dir'], p2=r['codes'], key=key))
        return (_U("✔ Еталон створено: дата звіту {p1:%d.%m.%Y}, кодів {p2}, платежів {p3}. Ключ "
            "«справжній код ↔ анонімний» — {key} (нікому не передавайте).", p1=r['today'], p2=r['codes'], p3=r['payments'], key=key))

    def new_zayavky_file(self):
        """1.33.1: порожній файл заявок -> збереження в input (або куди вкажуть) -> картка -> відкрити в Excel."""
        from foilcast.engine import zayavky_file
        lak = self.profile == "lak"
        base = os.path.join(self.input_dir() or "", _U("заявки_{p1}_{p2:%Y-%m-%d}.xlsx", p1=_U("лаки") if lak else _U("фольга"), p2=dt.date.today()))
        dst, _ = QFileDialog.getSaveFileName(self, _U("Зберегти новий файл заявок як…"), base, "Excel (*.xlsx)")
        if not dst:
            return None
        if not dst.lower().endswith(".xlsx"):
            dst += ".xlsx"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            zayavky_file.build_blank(dst, profile="lak" if lak else "foil")
        except Exception as exc:  # noqa: BLE001
            log.error("Новий файл заявок:\n%s", traceback.format_exc())
            self.banner.show_msg("err", _U("Файл не створено: {exc}", exc=exc))
            return None
        finally:
            QApplication.restoreOverrideCursor()
        sid = "zayavky"
        self.cards[sid].set_path(dst)
        self.say(_U("Створено порожній файл заявок: {dst}", dst=dst))
        self.banner.show_msg("ok", _U("Створено «{p1}». Відкрийте його в Excel: лист «Як заповнювати» — Крок 0 "
            "(постачальник) і Крок 1 (перша заявка).", p1=os.path.basename(dst)),
                             _U("Відкрити файл"), lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(dst)))
        return dst

    def update_zayavky_file(self):
        from foilcast.engine import zayavky_file
        src = self.cards["zayavky"].path
        if not src:
            src, _ = QFileDialog.getOpenFileName(self, _U("Файл «Заявки та оплати», який оновити"),
                                                 self.last_dir or self.input_dir(), "Excel (*.xlsx *.xlsm)")
            if not src:
                return
        base, _ext = os.path.splitext(src)
        dst0 = _U("{base} (оновлено {p1:%d.%m}).xlsx", base=base, p1=dt.date.today())
        dst, _ = QFileDialog.getSaveFileName(self, _U("Зберегти оновлений файл як…"), dst0, "Excel (*.xlsx)")
        if not dst:
            return
        if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(src)):
            self.banner.show_msg("err", _U("Оновлений файл не можна записати поверх вихідного — оберіть іншу назву."))
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            info = zayavky_file.build(src, dst, profile=self.profile)
        except Exception as exc:  # noqa: BLE001
            log.error("Оновлення файла заявок:\n%s", traceback.format_exc())
            self.banner.show_msg("err", _U("Файл заявок не оновлено: {exc}", exc=exc))
            return
        finally:
            QApplication.restoreOverrideCursor()
        self.cards["zayavky"].set_path(os.path.normpath(dst))
        extra = (_U(" Автоматично заповнені частки 20/60/20 очищено в {p1} рядках — тепер діють умови "
            "постачальника або типові.", p1=info['cleared_default_shares']) if info.get("cleared_default_shares") else "")
        if info.get("fixed_adv2"):
            extra += (_U(" Оплачені 2-гі частини ({p1}) зафіксовано сплаченою сумою (жирний темно-червоний) — "
            "нова формула від фактичної кількості їх не змінює; за потреби виправте суму вручну.", p1=info['fixed_adv2']))
        if info.get("eur_rows") and not info.get("fx_eur"):
            extra += (_U(" Увага: {p1} рядків у EUR, а курсу EUR → USD немає — внесіть його на листі "
            "«Параметри» файла заявок, інакше суми цих партій не враховуються.", p1=info['eur_rows']))
        self.banner.show_msg("ok", _U("Створено оновлений файл заявок ({p1} заявок, {p2} рядків таблиці). Його вже "
            "підставлено в картку.{extra}", p1=info['rows_data'], p2=info['rows_total'], extra=extra),
                             _U("Відкрити файл"), lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(dst)))
        self.say(_U("Файл заявок оновлено: {dst}", dst=dst))

    def _changed_after_check(self):
        self.banner.show_msg("warn", _U("Один із файлів змінився після перевірки. Натисніть «Сформувати» ще раз."))
        return False

    def open_plan_summary(self):
        """1.33.0: «План оплат» — спільний файл (фольга + лаки), а якщо його немає — лист «План оплат» звіту."""
        if self.last_plan and os.path.isfile(self.last_plan):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_plan))
        elif self.last_output and os.path.isfile(self.last_output):
            self.say(open_in_excel(self.last_output, terms.sheet("payment_plan"), 1))

    def open_result(self):
        if self.last_output and os.path.isfile(self.last_output):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.last_output))

    def open_folder(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(self.out_lbl.text()))

    def closeEvent(self, event):
        if self.thread is not None and self.thread.isRunning():
            self.worker.cancel_event.set()
            self.thread.quit()
            if not self.thread.wait(15000):
                QMessageBox.warning(self, _U("Зачекайте"), _U("Обробка ще завершується. Спробуйте закрити пізніше."))
                event.ignore()
                return
        event.accept()
