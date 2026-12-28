"""Вікно «Завантажити шаблон»: мова, формат, приклади, заявки, папка. Логіка — foilcast.model.templates."""
import logging
import os

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton,
    QVBoxLayout,
)

from foilcast.model import templates
from foilcast.i18n import _U
from foilcast.i18n import lazy

log = logging.getLogger("foilcast")
LANGS = (("uk", "Українська"), ("en", "English"), ("zh-CN", "中文 (简体)"))
FORMATS = lazy((("xlsx", "Excel (.xlsx) — таблиця зі списками й підказками"), ("csv", "CSV — відкривається будь-яким редактором"),
           ("ods", "OpenDocument (.ods) — LibreOffice, WPS"), ("json", "JSON — для програмістів і обміну")), "ui")


class TemplateDialog(QDialog):
    def __init__(self, parent, folder, lang="uk", orders_enabled=True):
        super().__init__(parent)
        self.setWindowTitle(_U("Завантажити шаблон вхідних даних"))
        self.resize(560, 330)
        self.created = []
        lay = QVBoxLayout(self)
        intro = QLabel(_U("Шаблон — порожні таблиці (або з прикладами) для залишків, списань, довідника та "
            "заявок, з описом полів. Заповніть його будь-де й додайте у програму. Нічого вже "
            "наявного не перезаписується."))
        intro.setWordWrap(True)
        lay.addWidget(intro)
        form = QFormLayout()
        self.lang = QComboBox()
        for c, t in LANGS:
            self.lang.addItem(t, c)
        self.lang.setCurrentIndex(max(0, self.lang.findData(lang)))
        form.addRow(_U("Мова заголовків"), self.lang)
        self.fmt = QComboBox()
        for c, t in FORMATS:
            self.fmt.addItem(t, c)
        form.addRow(_U("Формат"), self.fmt)
        self.examples = QCheckBox(_U("З прикладами (рядки з кодами EX-…; їх треба видалити перед формуванням)"))
        self.examples.setChecked(True)
        form.addRow("", self.examples)
        self.orders = QCheckBox(_U("Додати таблицю «Заявки та оплати» (необов'язково)"))
        self.orders.setChecked(orders_enabled)
        form.addRow("", self.orders)
        row = QHBoxLayout()
        self.folder = QLineEdit(folder)
        pick = QPushButton(_U("Обрати…"))
        pick.clicked.connect(self._pick)
        row.addWidget(self.folder, 1)
        row.addWidget(pick)
        form.addRow(_U("Папка"), row)
        lay.addLayout(form)
        self.result = QLabel("")
        self.result.setWordWrap(True)
        self.result.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.result)
        btns = QHBoxLayout()
        btns.addStretch(1)
        self.make_btn = QPushButton(_U("Створити шаблон"))
        self.make_btn.setObjectName("primary")
        self.make_btn.clicked.connect(self.make)
        self.open_btn = QPushButton(_U("Відкрити папку"))
        self.open_btn.setEnabled(False)
        self.open_btn.clicked.connect(self._open)
        close = QPushButton(_U("Закрити"))
        close.clicked.connect(self.accept)
        btns.addWidget(self.make_btn)
        btns.addWidget(self.open_btn)
        btns.addWidget(close)
        lay.addLayout(btns)

    def _pick(self):
        d = QFileDialog.getExistingDirectory(self, _U("Папка для шаблону"), self.folder.text())
        if d:
            self.folder.setText(os.path.normpath(d))

    def make(self):
        try:
            self.created = templates.export_template(self.folder.text().strip(), self.lang.currentData(), self.fmt.currentData(),
                                                     include_orders=self.orders.isChecked(), examples=self.examples.isChecked())
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, _U("Шаблон не створено"), str(exc))
            return []
        self.result.setText(_U("Створено:\n") + "\n".join("• " + os.path.basename(p) for p in self.created)
                            + (_U("\n\nУвага: видаліть приклади (коди EX-…) перед формуванням звіту.") if self.examples.isChecked() else ""))
        self.open_btn.setEnabled(True)
        log.info("Шаблон створено: %s", ", ".join(self.created))
        return self.created

    def _open(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(self.folder.text().strip()))
