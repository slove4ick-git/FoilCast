"""Майстер імпорту файла: «колонка -> поле» для довільної системи обліку. Логіка — foilcast.importers.mapping (без Qt).

Три кроки: 1) файл і вид таблиці; 2) колонки (автопідказка, ручний вибір, перевірка, пробне читання); 3) збереження профілю.
Профіль зберігається в <папка програми>/profiles і потім доступний у списку «Формат даних». Вхідний файл не змінюється."""
import logging
import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMessageBox,
    QPlainTextEdit, QPushButton, QSpinBox, QStackedWidget, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from foilcast.importers import mapping as M
from foilcast.model import fieldlabels as FL, schema
from foilcast import i18n as _i18n
from foilcast.i18n import _U
from foilcast.i18n import lazy

log = logging.getLogger("foilcast")
KINDS = lazy((("stock", "Залишки"), ("consumption", "Списання"), ("items", "Довідник"), ("orders", "Заявки та оплати")), "ui")
ENCODINGS = lazy((("auto", "Авто"), ("utf-8", "UTF-8"), ("gb18030", "GB18030 / GBK (китайська)"), ("cp1251", "Windows-1251 (кирилиця)"),
             ("cp1252", "Windows-1252"), ("utf-16", "UTF-16")), "ui")
DELIMS = lazy((("auto", "Авто"), (";", "крапка з комою «;»"), (",", "кома «,»"), ("\t", "табуляція"), ("|", "вертикальна риска «|»")), "ui")
NONE = ""


class MappingWizard(QDialog):
    def __init__(self, parent=None, path="", entity="stock"):
        super().__init__(parent)
        self.setWindowTitle(_U("Майстер імпорту файла"))
        self.resize(1100, 760)
        self.table = None
        self.cols = []
        self.assign = {}                 # поле -> індекс колонки
        self.suggestions = {}
        self.sources = {}                # роль -> опис ролі (накопичуються по таблицях)
        self.files = {}                  # роль -> (шлях, назва таблиці)
        self.saved_id = None
        self.saved_path = None
        self._building = False
        lay = QVBoxLayout(self)
        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)
        self.stack.addWidget(self._page_file())
        self.stack.addWidget(self._page_columns())
        self.stack.addWidget(self._page_profile())
        nav = QHBoxLayout()
        self.step_lbl = QLabel("")
        self.step_lbl.setObjectName("muted")
        self.back_btn = QPushButton(_U("← Назад"))
        self.back_btn.clicked.connect(self.back)
        self.next_btn = QPushButton(_U("Далі →"))
        self.next_btn.setObjectName("primary")
        self.next_btn.clicked.connect(self.next)
        cancel = QPushButton(_U("Закрити"))
        cancel.clicked.connect(self.reject)
        nav.addWidget(self.step_lbl, 1)
        nav.addWidget(self.back_btn)
        nav.addWidget(self.next_btn)
        nav.addWidget(cancel)
        lay.addLayout(nav)
        if entity:
            self.kind.setCurrentIndex(max(0, self.kind.findData(entity)))
        if path:
            self.path_edit.setText(path)
        self._goto(0)

    # ================================================================ сторінки
    def _page_file(self):
        w = QWidget()
        v = QVBoxLayout(w)
        t = QLabel(_U("Крок 1. Який файл і яка це таблиця"))
        t.setObjectName("cardTitle")
        v.addWidget(t)
        info = QLabel(_U("Майстер допоможе описати формат вашої облікової системи: яка колонка файла що "
            "означає. Результат — профіль формату, який можна використовувати знову. Файл лише "
            "читається."))
        info.setWordWrap(True)
        info.setObjectName("muted")
        v.addWidget(info)
        form = QFormLayout()
        row = QHBoxLayout()
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText(_U("Шлях до файла (CSV, XLSX, XLS, ODS, JSON, HTML…)"))
        pick = QPushButton(_U("Обрати…"))
        pick.clicked.connect(self.pick_file)
        row.addWidget(self.path_edit, 1)
        row.addWidget(pick)
        form.addRow(_U("Файл"), row)
        self.kind = QComboBox()
        for c, t_ in KINDS:
            self.kind.addItem(t_, c)
        form.addRow(_U("Це таблиця"), self.kind)
        self.sheet = QComboBox()
        self.sheet_row_label = QLabel(_U("Аркуш"))
        form.addRow(self.sheet_row_label, self.sheet)
        self.enc = QComboBox()
        for c, t_ in ENCODINGS:
            self.enc.addItem(t_, c)
        form.addRow(_U("Кодування (CSV)"), self.enc)
        self.delim = QComboBox()
        for c, t_ in DELIMS:
            self.delim.addItem(t_, c)
        form.addRow(_U("Роздільник (CSV)"), self.delim)
        v.addLayout(form)
        self.file_info = QLabel("")
        self.file_info.setWordWrap(True)
        v.addWidget(self.file_info)
        v.addStretch(1)
        return w

    def _page_columns(self):
        w = QWidget()
        v = QVBoxLayout(w)
        self.col_title = QLabel(_U("Крок 2. Що означає кожна колонка"))
        self.col_title.setObjectName("cardTitle")
        v.addWidget(self.col_title)
        top = QHBoxLayout()
        top.addWidget(QLabel(_U("Заголовок починається з рядка")))
        self.hrow = QSpinBox()
        self.hrow.setRange(1, 500)
        top.addWidget(self.hrow)
        top.addWidget(QLabel(_U("і займає рядків")))
        self.hcnt = QSpinBox()
        self.hcnt.setRange(1, 3)
        top.addWidget(self.hcnt)
        self.hrow.valueChanged.connect(self._header_changed)
        self.hcnt.valueChanged.connect(self._header_changed)
        top.addStretch(1)
        v.addLayout(top)
        self.preview = QTableWidget()
        self.preview.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.preview.setMaximumHeight(190)
        v.addWidget(self.preview)
        self.map_table = QTableWidget(0, 5)
        self.map_table.setHorizontalHeaderLabels([_U("Колонка"), _U("Заголовок у файлі"), _U("Приклади значень"), _U("Поле програми"), _U("Підказка")])
        self.map_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        hh = self.map_table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.Interactive)
        hh.setSectionResizeMode(2, QHeaderView.Stretch)
        hh.setSectionResizeMode(3, QHeaderView.Interactive)
        hh.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.map_table.setColumnWidth(1, 220)
        self.map_table.setColumnWidth(3, 260)
        v.addWidget(self.map_table, 1)
        self.problems = QLabel("")
        self.problems.setWordWrap(True)
        self.problems.setTextFormat(Qt.RichText)
        v.addWidget(self.problems)
        row = QHBoxLayout()
        self.try_btn = QPushButton(_U("Пробне читання"))
        self.try_btn.setToolTip(_U("Прочитати файл за цим зіставленням тим самим кодом, що й програма (нічого не "
            "записується)"))
        self.try_btn.clicked.connect(self.dry_run)
        row.addWidget(self.try_btn)
        row.addStretch(1)
        v.addLayout(row)
        self.try_out = QPlainTextEdit()
        self.try_out.setReadOnly(True)
        self.try_out.setMaximumHeight(110)
        v.addWidget(self.try_out)
        return w

    def _page_profile(self):
        w = QWidget()
        v = QVBoxLayout(w)
        t = QLabel(_U("Крок 3. Зберегти профіль"))
        t.setObjectName("cardTitle")
        v.addWidget(t)
        self.added = QLabel("")
        self.added.setWordWrap(True)
        v.addWidget(self.added)
        form = QFormLayout()
        self.pid = QLineEdit()
        self.pid.setPlaceholderText(_U("наприклад: my_erp (малі латинські літери, цифри, «_»)"))
        self.ptitle = QLineEdit()
        self.ptitle.setPlaceholderText(_U("Назва для списку, наприклад: Моя система (експорт)"))
        form.addRow(_U("Ідентифікатор"), self.pid)
        form.addRow(_U("Назва"), self.ptitle)
        v.addLayout(form)
        self.overwrite_note = QLabel("")
        self.overwrite_note.setWordWrap(True)
        v.addWidget(self.overwrite_note)
        row = QHBoxLayout()
        self.more_btn = QPushButton(_U("+ Додати ще таблицю"))
        self.more_btn.clicked.connect(lambda: self._goto(0))
        self.save_btn = QPushButton(_U("Зберегти профіль"))
        self.save_btn.setObjectName("primary")
        self.save_btn.clicked.connect(self.save)
        row.addWidget(self.more_btn)
        row.addStretch(1)
        row.addWidget(self.save_btn)
        v.addLayout(row)
        self.save_out = QLabel("")
        self.save_out.setWordWrap(True)
        self.save_out.setTextInteractionFlags(Qt.TextSelectableByMouse)
        v.addWidget(self.save_out)
        v.addStretch(1)
        return w

    # ================================================================ навігація
    def _goto(self, i):
        self.stack.setCurrentIndex(i)
        self.step_lbl.setText(_U("Крок {p1} з 3", p1=i + 1) + (_U(" · додано таблиць: {p1}", p1=len(self.sources)) if self.sources else ""))
        self.back_btn.setEnabled(i > 0)
        self.next_btn.setVisible(i < 2)
        self.next_btn.setText(_U("Далі →") if i == 0 else _U("Додати таблицю й далі →"))
        if i == 2:
            self._refresh_profile_page()

    def back(self):
        self._goto(max(0, self.stack.currentIndex() - 1))

    def next(self):
        i = self.stack.currentIndex()
        if i == 0:
            if self.load_file():
                self._goto(1)
        elif i == 1:
            if self.add_source():
                self._goto(2)

    # ================================================================ крок 1
    def pick_file(self):
        p, _ = QFileDialog.getOpenFileName(self, _U("Файл для зіставлення"), os.path.dirname(self.path_edit.text()) or "",
                                           _U("Таблиці (*.xlsx *.xlsm *.xls *.csv *.tsv *.txt *.json *.ods *.html *.htm "
            "*.xml);;Усі файли (*)"))
        if p:
            self.path_edit.setText(p)
            self._fill_sheets()

    def _options(self):
        return {"encoding": self.enc.currentData(), "delimiter": self.delim.currentData()}

    def _fill_sheets(self):
        from foilcast import importers
        self.sheet.clear()
        p = self.path_edit.text().strip()
        names = []
        if p and os.path.isfile(p):
            try:
                names = importers.list_sheets(p)
            except ValueError:
                names = []
        for n in names:
            self.sheet.addItem(n, n)
        vis = len(names) > 1
        self.sheet.setVisible(vis)
        self.sheet_row_label.setVisible(vis)
        return names

    def load_file(self, path=None, entity=None, sheet=None):
        """Читає файл, будує колонки й автопідказку. -> True, якщо файл придатний."""
        if path:
            self.path_edit.setText(path)
        if entity:
            self.kind.setCurrentIndex(max(0, self.kind.findData(entity)))
        p = self.path_edit.text().strip()
        if not p or not os.path.isfile(p):
            QMessageBox.warning(self, _U("Файл"), _U("Оберіть наявний файл."))
            return False
        names = self._fill_sheets()
        if sheet is not None:
            self.sheet.setCurrentIndex(max(0, self.sheet.findData(sheet)))
        ent = self.kind.currentData()
        # якщо файл уже читає наявний профіль — скажемо про це, щоб не створювати зайвого
        hint = ""
        try:
            ranked = M.find_profiles_for(p, self.sheet.currentData() or "", self._options())
            if ranked and ranked[0][2] >= 0.8:
                hint = (_U("Цей файл уже читає профіль «{p1}» (збіг {p2:.0%}): майстер потрібен лише для нового "
            "формату.", p1=ranked[0][0], p2=ranked[0][2]))
        except Exception:                                    # noqa: BLE001
            hint = ""
        try:
            r = M.auto_map(p, ent, self.sheet.currentData() or "", self._options())
        except ValueError as exc:
            QMessageBox.warning(self, _U("Файл не прочитано"), str(exc))
            return False
        self.table, self.cols = r["table"], r["columns"]
        self.assign = dict(r["assignment"])
        self.suggestions = dict(r["suggestions"])
        meta = self.table.meta or {}
        self.file_info.setText(
            _U("Формат: {p1} · аркуш «{self_table_sheet}»", p1=meta.get('format', '?'), self_table_sheet=self.table.sheet) + (_U(" · кодування {p1}", p1=meta['encoding']) if meta.get("encoding") else "")
            + (_U(" · роздільник {p1!r}", p1=meta['delimiter']) if meta.get("delimiter") else "") + _U(" · колонок: {p1}", p1=len(self.cols))
            + ("\n" + hint if hint else "") + ("\n⚠ " + "; ".join(meta.get("notes") or []) if meta.get("notes") else ""))
        self._building = True
        self.hrow.setValue(self.table.header_row + 1)
        self.hcnt.setValue(self.table.header_rows_count)
        self._building = False
        self.col_title.setText(_U("Крок 2. Що означає кожна колонка — {p1} ({p2})", p1=dict(KINDS)[ent], p2=os.path.basename(p)))
        self._fill_preview()
        self._fill_map()
        self.try_out.clear()
        return True

    # ================================================================ крок 2
    def _fill_preview(self):
        rows = self.table.rows[:12]
        ncol = max((len(r) for r in rows), default=0)
        self.preview.setRowCount(len(rows))
        self.preview.setColumnCount(ncol)
        self.preview.setHorizontalHeaderLabels([M.col_letter(i) for i in range(ncol)])
        top, cnt = self.hrow.value() - 1, self.hcnt.value()
        for r, row in enumerate(rows):
            for c in range(ncol):
                v = row[c] if c < len(row) else None
                it = QTableWidgetItem("" if v is None else str(v))
                if top <= r < top + cnt:
                    it.setBackground(QColor("#ffe699"))
                    it.setForeground(QColor("#000000"))
                self.preview.setItem(r, c, it)
        self.preview.resizeColumnsToContents()

    def _field_items(self, entity):
        items = [(_U("— не використовувати —"), NONE)]
        for f in schema.ENTITIES[entity].fields:
            items.append((f"{FL.label(entity, f.name, _i18n.ui_lang())} ({f.name})" + (" *" if f.required else ""), f.name))
        return items

    def _fill_map(self):
        ent = self.kind.currentData()
        by_col = {ci: f for f, ci in self.assign.items()}
        self._building = True
        self.map_table.setRowCount(len(self.cols))
        for r, c in enumerate(self.cols):
            for ci, text in ((0, M.col_letter(c.index)), (1, c.display), (2, " · ".join(c.samples[:4]))):
                it = QTableWidgetItem(text)
                it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                self.map_table.setItem(r, ci, it)
            cb = QComboBox()
            for t, v in self._field_items(ent):
                cb.addItem(t, v)
            cb.setCurrentIndex(max(0, cb.findData(by_col.get(c.index, NONE))))
            cb.currentIndexChanged.connect(lambda _i, col=c.index, box=cb: self._field_chosen(col, box.currentData()))
            self.map_table.setCellWidget(r, 3, cb)
            sg = self.suggestions.get(by_col.get(c.index))
            self.map_table.setItem(r, 4, QTableWidgetItem(f"{sg.score:.2f}: {sg.reason}" if sg else ""))
        self._building = False
        self.check()

    def _header_changed(self, *_):
        if self._building or self.table is None:
            return
        ent = self.kind.currentData()
        self.cols = M.columns_of(self.table, self.hrow.value() - 1, self.hcnt.value())
        self.assign, cand = M.suggest(self.cols, ent)
        self.suggestions = {f: s for f, (_ci, s) in self.assign.items()}
        self.assign = {f: ci for f, (ci, _s) in self.assign.items()}
        self._fill_preview()
        self._fill_map()

    def _field_chosen(self, col, field):
        if self._building:
            return
        field = field or None
        for f in [f for f, ci in self.assign.items() if ci == col]:
            del self.assign[f]
        if field:
            old = self.assign.get(field)
            self.assign[field] = col
            if old is not None and old != col:            # поле було в іншій колонці: та колонка стає «не використовувати»
                self._building = True
                for r, c in enumerate(self.cols):
                    if c.index == old:
                        self.map_table.cellWidget(r, 3).setCurrentIndex(0)
                self._building = False
        self.suggestions.pop(field, None)
        self.check()

    def set_field(self, col_index, field):
        """Для тестів і програмного керування: призначити колонці поле (None — зняти)."""
        for r, c in enumerate(self.cols):
            if c.index == col_index:
                cb = self.map_table.cellWidget(r, 3)
                cb.setCurrentIndex(max(0, cb.findData(field or NONE)))
                return True
        return False

    def check(self):
        ent = self.kind.currentData()
        errs, warns = M.check_mapping(self.cols, ent, self.assign, self.hcnt.value())
        self.errors, self.warnings = errs, warns
        html = "".join(f"<span style='color:#c00000'>✖ {e}</span><br>" for e in errs) \
            + "".join(f"<span style='color:#9c6500'>⚠ {w}</span><br>" for w in warns)
        self.problems.setText(html or _U("<span style='color:#2e7d32'>✔ Обов'язкові поля зіставлено.</span>"))
        return errs, warns

    def _source(self):
        ent = self.kind.currentData()
        sheet = self.sheet.currentData() or "" if self.sheet.isVisible() else ""
        return M.build_source(ent, self.cols, self.assign, self.hrow.value() - 1, self.hcnt.value(), sheet=sheet)

    def dry_run(self):
        errs, _w = self.check()
        if errs:
            self.try_out.setPlainText(_U("Спершу виправте помилки зіставлення."))
            return None
        ent = self.kind.currentData()
        res = M.dry_run(self.path_edit.text().strip(), ent, self._source(), self._options())
        if not res["ok"]:
            self.try_out.setPlainText("✖ " + res["error"])
        else:
            lines = [_U("✔ прочитано рядків: {p1} (заголовок у рядку {p2})", p1=res['rows'], p2=res['header_row'])]
            for s in res["samples"][:3]:
                lines.append("  " + ", ".join(f"{k}={v}" for k, v in list(s.items())[:6]))
            for kind, n in sorted(res["counts"].items()):
                if kind != "ImportFormat":
                    lines.append(f"  ⚠ {kind}: {n}")
            for kind, text in res["problems"][:4]:
                if kind != "ImportFormat":
                    lines.append(f"     {text[:150]}")
            self.try_out.setPlainText("\n".join(lines))
        return res

    def add_source(self):
        errs, _w = self.check()
        if errs:
            QMessageBox.warning(self, _U("Зіставлення не завершено"), "\n".join("• " + e for e in errs))
            return False
        ent = self.kind.currentData()
        role = schema.ENTITIES[ent].role
        self.sources[role] = self._source()
        self.files[role] = (self.path_edit.text().strip(), dict(KINDS)[ent])
        return True

    # ================================================================ крок 3
    def _refresh_profile_page(self):
        self.added.setText(_U("Додано таблиці:\n") + "\n".join(f"• {t}: {os.path.basename(p)}" for p, t in self.files.values()))
        if not self.pid.text():
            base = os.path.splitext(os.path.basename(next(iter(self.files.values()))[0]))[0].lower() if self.files else "profile"
            self.pid.setText("".join(ch if ch.isalnum() and ch.isascii() else "_" for ch in base).strip("_")[:30] or "my_profile")

    def save(self, overwrite=None):
        pid = self.pid.text().strip()
        try:
            prof = M.build_profile(pid, self.ptitle.text().strip() or pid, self.sources)
        except M.MappingError as exc:
            QMessageBox.warning(self, _U("Профіль"), str(exc))
            return None
        from foilcast.engine import profile
        exists = profile.origin_of(pid) == "user"
        if exists and overwrite is None:
            overwrite = QMessageBox.question(self, _U("Профіль уже є"), _U("Профіль «{pid}» уже існує. Перезаписати? (стара копія збережеться як .bak)", pid=pid)) == QMessageBox.Yes
            if not overwrite:
                return None
        try:
            self.saved_path = M.save_profile(prof, overwrite=bool(overwrite))
        except M.MappingError as exc:
            QMessageBox.warning(self, _U("Профіль не збережено"), str(exc))
            return None
        self.saved_id = pid
        self.save_out.setText(_U("✔ Профіль збережено: {self_saved_path}\nУ головному вікні оберіть «Формат даних» → "
            "«{p1}».", self_saved_path=self.saved_path, p1=prof['title']))
        return self.saved_path
