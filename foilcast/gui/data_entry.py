"""Вікно «Ввести дані»: вбудовані таблиці (QTableView) для залишків, списань, довідника й заявок.

Логіка — у `foilcast.model.tablemodel` (без Qt, покрита тестами); тут лише подання: модель Qt над EditableTable, підсвітка клітинок за
станом, вставка з буфера (Ctrl+V), скасування/повторення, панель зауважень, імпорт/експорт, збереження в папку `data/`.
Користувачеві не потрібен Excel: можна друкувати, вставляти з будь-якої таблиці або імпортувати файл."""
import logging
import os

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QDialog, QFileDialog, QHBoxLayout, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMessageBox, QPushButton, QStyledItemDelegate, QTabWidget, QTableView, QToolButton, QVBoxLayout,
    QWidget,
)

from foilcast.model import fieldlabels as FL, schema, tablemodel as TM, templates
from foilcast import i18n as _i18n
from foilcast.i18n import _U
from foilcast.i18n import lazy

log = logging.getLogger("foilcast")

TAB_ORDER = ("stock", "consumption", "items", "orders")
TAB_TITLES = lazy({"stock": "Залишки", "consumption": "Списання", "items": "Довідник", "orders": "Заявки та оплати"}, "ui")
# Колонки, видимі типово (решту показує перемикач «Усі колонки»); обов'язкові поля видно завжди
COMMON = {
    "stock": ("item_code", "name", "unit", "qty", "unit_price", "amount", "as_of"),
    "consumption": ("item_code", "date", "qty", "name"),
    "items": ("item_code", "name", "group_path", "price", "currency"),
    "orders": ("item_code", "request_date", "qty_planned", "total_amount", "currency", "supplier", "share1_pct", "share2_pct",
               "share3_pct", "adv1_amount", "adv1_paid_date", "adv2_amount", "adv2_paid_date", "rest_amount", "production_date",
               "delivery_date", "arrived"),
}
BG = {TM.ERROR: QColor("#ffc7ce"), TM.WARN: QColor("#fff2b3")}
BG_DARK = {TM.ERROR: QColor("#6b2a31"), TM.WARN: QColor("#5c5222")}
SPARE = "spare"


def visible_names(table, show_all):
    if show_all:
        return list(table.names)
    keep = set(COMMON.get(table.entity, ())) | {f.name for f in table.fields if f.required}
    return [n for n in table.names if n in keep]


class SheetModel(QAbstractTableModel):
    """Модель Qt над EditableTable. Зайвий порожній рядок унизу — для швидкого додавання."""
    edited = Signal()

    def __init__(self, table, show_all=False, parent=None):
        super().__init__(parent)
        self.table = table
        self.names = visible_names(table, show_all)

    # ---- структура
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.table) + 1

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.names)

    def set_show_all(self, on):
        self.beginResetModel()
        self.names = visible_names(self.table, on)
        self.endResetModel()

    def set_language(self, lang):
        self.beginResetModel()
        self.table.lang = FL.normalize_lang(lang)
        self.endResetModel()

    def reset_after(self, op):
        """Структурна зміна (вставка, видалення, скасування): виконати й перемалювати."""
        self.beginResetModel()
        try:
            return op()
        finally:
            self.endResetModel()
            self.edited.emit()

    # ---- дані
    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if orientation == Qt.Horizontal and 0 <= section < len(self.names):
            n = self.names[section]
            f = self.table.field(n)
            if role == Qt.DisplayRole:
                return self.table.label(n) + (" *" if f.required else "")
            if role == Qt.ToolTipRole:
                d = FL.desc(self.table.entity, n, self.table.lang)
                return f"{n}\n{d}" if d else n
        if orientation == Qt.Vertical and role == Qt.DisplayRole:
            return str(section + 1)
        return None

    def _name(self, index):
        return self.names[index.column()]

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        r, n = index.row(), self._name(index)
        if r >= len(self.table):
            return None
        if role in (Qt.DisplayRole, Qt.EditRole):
            return self.table.text(r, n)
        st = self.table.state(r, n)
        f = self.table.field(n)
        if role == Qt.BackgroundRole:
            if st.state in BG:
                return BG[st.state]
            if f.required and st.state == TM.EMPTY and not self.table.row_is_blank(r) and n not in self.table.defaults:
                return BG[TM.ERROR]
            return None
        if role == Qt.ToolTipRole:
            if st.state in (TM.ERROR, TM.WARN):
                return st.message
            if f.required and st.state == TM.EMPTY and not self.table.row_is_blank(r):
                return _U("обов'язкове поле")
            return None
        if role == Qt.TextAlignmentRole:
            return int(Qt.AlignRight | Qt.AlignVCenter) if f.type in schema.NUMERIC_TYPES else int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def flags(self, index):
        if not index.isValid():
            return Qt.NoItemFlags
        return Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsEditable

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        r, n = index.row(), self._name(index)
        text = "" if value is None else str(value)
        if r >= len(self.table):
            if not text.strip():
                return False
            self.beginInsertRows(QModelIndex(), r + 1, r + 1)       # зайвий рядок став справжнім, з'явився новий зайвий
            self.table.set_text(r, n, text)
            self.endInsertRows()
        else:
            if text == self.table.text(r, n):
                return False
            self.table.set_text(r, n, text)
        left, right = self.index(r, 0), self.index(r, self.columnCount() - 1)
        self.dataChanged.emit(left, right)
        self.edited.emit()
        return True

    # ---- дії
    def paste(self, text, index):
        r = index.row() if index.isValid() else 0
        n = self._name(index) if index.isValid() else None
        return self.reset_after(lambda: self.table.paste(text, r, n))

    def selection_text(self, indexes):
        """Виділені клітинки як TSV (для Ctrl+C)."""
        rows = {}
        for ix in indexes:
            if ix.row() < len(self.table):
                rows.setdefault(ix.row(), {})[ix.column()] = self.table.text(ix.row(), self._name(ix))
        cols = sorted({c for d in rows.values() for c in d})
        return "\n".join("\t".join(rows[r].get(c, "") for c in cols) for r in sorted(rows))

    def clear_cells(self, indexes):
        cells = [(ix.row(), self._name(ix)) for ix in indexes if ix.row() < len(self.table)]
        if cells:
            self.reset_after(lambda: self.table.clear_cells(cells))

    def delete_rows(self, rows):
        return self.reset_after(lambda: self.table.delete_rows(rows))

    def add_row(self, at=None):
        return self.reset_after(lambda: self.table.add_row(at))

    def undo(self):
        return self.reset_after(self.table.undo)

    def redo(self):
        return self.reset_after(self.table.redo)

    def load_grid(self, grid, append=False):
        if append:
            def op():
                before = len(self.table)
                tmp = TM.EditableTable(self.table.entity, self.table.settings, self.table.lang)
                n, skipped = tmp.load_grid(grid)
                self.table._push_undo()
                self.table.rows.extend(tmp.rows)
                return n, skipped, before
            return self.reset_after(op)
        return self.reset_after(lambda: self.table.load_grid(grid))


class ChoiceDelegate(QStyledItemDelegate):
    """Список підказок (валюта, одиниця) з можливістю ввести своє значення."""

    def __init__(self, items, parent=None):
        super().__init__(parent)
        self.items = items

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.setEditable(True)
        cb.addItems(self.items)
        return cb

    def setEditorData(self, editor, index):
        editor.setCurrentText(str(index.data(Qt.EditRole) or ""))

    def setModelData(self, editor, model, index):
        model.setData(index, editor.currentText(), Qt.EditRole)


class SheetView(QTableView):
    """QTableView із гарячими клавішами електронної таблиці: Ctrl+V / Ctrl+C / Delete / Ctrl+Z / Ctrl+Y / Insert."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setEditTriggers(QAbstractItemView.AnyKeyPressed | QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        self.setAlternatingRowColors(True)
        self.horizontalHeader().setStretchLastSection(False)
        self.horizontalHeader().setDefaultSectionSize(120)
        self.verticalHeader().setDefaultSectionSize(24)
        self._fit_pending = False

    def setModel(self, model):
        super().setModel(model)
        model.modelReset.connect(self.fit_headers)
        self.fit_headers()

    def fit_headers(self):
        """Ширина колонки — за підписом заголовка (щоб «Planned quantity *» не обрізалось), не менше 100 px."""
        m = self.model()
        if m is None:
            return
        fm = self.fontMetrics()
        for c in range(m.columnCount()):
            text = str(m.headerData(c, Qt.Horizontal, Qt.DisplayRole) or "")
            self.setColumnWidth(c, max(100, fm.horizontalAdvance(text) + 28))

    def paste_clipboard(self):
        m = self.model()
        text = QGuiApplication.clipboard().text()
        if not text.strip():
            return None
        pos = self.currentIndex() if self.currentIndex().isValid() else m.index(0, 0)
        res = m.paste(text, pos)
        top = self.verticalScrollBar().value()
        self.setCurrentIndex(m.index(min(pos.row(), m.rowCount() - 1), pos.column()))
        self.verticalScrollBar().setValue(top)
        return res

    def copy_selection(self):
        text = self.model().selection_text(self.selectedIndexes())
        if text:
            QGuiApplication.clipboard().setText(text)

    def keyPressEvent(self, e):
        k, mod = e.key(), e.modifiers()
        ctrl = bool(mod & Qt.ControlModifier)
        if e.matches(QKeySequence.Paste):
            self.paste_clipboard()
        elif e.matches(QKeySequence.Copy):
            self.copy_selection()
        elif e.matches(QKeySequence.Undo):
            self.model().undo()
        elif e.matches(QKeySequence.Redo) or (ctrl and k == Qt.Key_Y):
            self.model().redo()
        elif k == Qt.Key_Delete and self.state() != QAbstractItemView.EditingState:
            self.model().clear_cells(self.selectedIndexes())
        elif k == Qt.Key_Insert:
            self.model().add_row(self.currentIndex().row() if self.currentIndex().isValid() else None)
        else:
            super().keyPressEvent(e)


class DataEntryDialog(QDialog):
    """Ввід даних: 4 вкладки, зауваження «на льоту», збереження в папку даних, запуск звіту з цих даних."""

    def __init__(self, parent, workspace, orders_enabled=True, dark=False):
        super().__init__(parent)
        self.ws = workspace
        self.generate = False
        self.dark = dark
        self.orders_enabled = orders_enabled
        self.setWindowTitle(_U("Ввести дані вручну"))
        self.resize(1180, 760)
        self.views, self.models = {}, {}
        lay = QVBoxLayout(self)

        intro = QLabel(_U("Друкуйте, вставляйте з будь-якої таблиці (Ctrl+V) або імпортуйте файл. Жовте — "
            "перевірте, червоне — виправте. Коди зберігаються як текст (0007 лишається 0007). "
            "Excel не потрібен."))
        intro.setWordWrap(True)
        intro.setObjectName("muted")
        lay.addWidget(intro)

        top = QHBoxLayout()
        top.addWidget(QLabel(_U("Залишки на дату:")))
        self.asof = QLineEdit()
        self.asof.setPlaceholderText(_U("РРРР-ММ-ДД"))
        self.asof.setMaximumWidth(130)
        self.asof.setToolTip(_U("Дата, на яку подано залишки; від неї рахуються всі дати звіту. Підставляється в "
            "порожні клітинки колонки «Залишки на дату». Якщо порожньо — береться системна дата "
            "(з попередженням)."))
        if self.ws.as_of:
            self.asof.setText(self.ws.as_of.strftime("%Y-%m-%d"))
        self.asof.editingFinished.connect(self._asof_changed)
        top.addWidget(self.asof)
        top.addSpacing(16)
        top.addWidget(QLabel(_U("Мова заголовків:")))
        self.lang_box = QComboBox()
        for code, title in (("uk", _U("Українська")), ("en", "English"), ("zh-CN", "中文")):
            self.lang_box.addItem(title, code)
        self.lang_box.setCurrentIndex(max(0, self.lang_box.findData(self.ws.lang)))
        self.lang_box.currentIndexChanged.connect(self._lang_changed)
        top.addWidget(self.lang_box)
        self.all_cols = QCheckBox(_U("Усі колонки"))
        self.all_cols.setToolTip(_U("Показати всі поля таблиці (типово — обов'язкові й найпоширеніші)"))
        self.all_cols.toggled.connect(self._show_all)
        top.addWidget(self.all_cols)
        top.addStretch(1)
        lay.addLayout(top)

        self.tabs = QTabWidget()
        self.tab_entities = []
        for e in TAB_ORDER:
            if e == "orders" and not orders_enabled:
                continue
            self._add_tab(e)
        lay.addWidget(self.tabs, 1)

        self.issue_list = QListWidget()
        self.issue_list.setMaximumHeight(130)
        self.issue_list.itemActivated.connect(self._goto_issue)
        self.issue_list.itemClicked.connect(self._goto_issue)
        lay.addWidget(self.issue_list)
        self.summary = QLabel("")
        self.summary.setWordWrap(True)
        lay.addWidget(self.summary)

        bot = QHBoxLayout()
        self.save_btn = QPushButton(_U("Зберегти"))
        self.save_btn.setToolTip(_U("Ctrl+S — зберегти таблиці у папку даних (попередня версія файла лишається як .bak)"))
        self.save_btn.clicked.connect(self.save)
        self.run_btn = QPushButton(_U("Зберегти й сформувати звіт"))
        self.run_btn.setObjectName("primary")
        self.run_btn.setMinimumHeight(40)
        self.run_btn.clicked.connect(self.save_and_generate)
        self.close_btn = QPushButton(_U("Закрити"))
        self.close_btn.clicked.connect(self.close)
        self.folder_lbl = QLabel(_U("Папка даних: {self_ws_folder}", self_ws_folder=self.ws.folder))
        self.folder_lbl.setObjectName("muted")
        self.folder_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        bot.addWidget(self.folder_lbl, 1)
        bot.addWidget(self.save_btn)
        bot.addWidget(self.run_btn)
        bot.addWidget(self.close_btn)
        lay.addLayout(bot)

        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(250)
        self._timer.timeout.connect(self.refresh_issues)
        QShortcut(QKeySequence.Save, self, activated=self.save)
        self.refresh_issues()

    # ---------- побудова
    def _add_tab(self, entity):
        table = self.ws.tables[entity]
        model = SheetModel(table, False, self)
        model.edited.connect(self._timer_start)
        view = SheetView()
        view.setModel(model)
        self._set_delegates(view, model)
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 6, 0, 0)
        bar = QHBoxLayout()
        for text, tip, fn in ((_U("+ Рядок"), _U("Додати рядок (Insert)"), lambda _=False, e=entity: self._add_row(e)),
                              (_U("Видалити рядки"), _U("Видалити рядки виділених клітинок"), lambda _=False, e=entity: self._del_rows(e)),
                              (_U("Вставити"), _U("Вставити з буфера обміну (Ctrl+V): таблиця з Excel / Google Sheets / браузера, з "
            "рядком заголовків або без нього"), lambda _=False, e=entity: self.views[e].paste_clipboard()),
                              (_U("Скасувати"), "Ctrl+Z", lambda _=False, e=entity: self.models[e].undo()),
                              (_U("Повторити"), "Ctrl+Y", lambda _=False, e=entity: self.models[e].redo()),
                              (_U("Імпорт із файла…"), _U("Додати рядки з файла CSV/XLSX/ODS/JSON (заголовки — назви полів будь-якою мовою)"),
                               lambda _=False, e=entity: self.import_file(e)),
                              (_U("Експорт…"), _U("Зберегти цю таблицю у файл для колег чи постачальника (CSV / XLSX / ODS / JSON)"),
                               lambda _=False, e=entity: self.export_table(e))):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            bar.addWidget(b)
        bar.addStretch(1)
        info = QLabel(FL.entity_desc(entity, _i18n.ui_lang()))
        info.setObjectName("muted")
        bar.addWidget(info)
        v.addLayout(bar)
        v.addWidget(view, 1)
        self.views[entity], self.models[entity] = view, model
        self.tab_entities.append(entity)
        self.tabs.addTab(w, TAB_TITLES[entity])

    def _set_delegates(self, view, model):
        for ci, n in enumerate(model.names):
            f = model.table.field(n)
            if f.type == "currency":
                view.setItemDelegateForColumn(ci, ChoiceDelegate(list(TM.SUPPORTED_CURRENCIES), view))
            elif f.type == "unit":
                view.setItemDelegateForColumn(ci, ChoiceDelegate(["kg", "t", "g", "lb"], view))
            else:
                view.setItemDelegateForColumn(ci, None)

    # ---------- події
    def _timer_start(self):
        self._timer.start()

    def _asof_changed(self):
        st = self.ws.set_as_of(self.asof.text().strip())
        self.asof.setStyleSheet("background:#ffc7ce;" if st.state == TM.ERROR else "")
        self.asof.setToolTip(st.message if st.state == TM.ERROR else self.asof.toolTip())
        if st.state != TM.ERROR:
            self.ws.tables["stock"].dirty = True
        self.refresh_issues()

    def _lang_changed(self, _i):
        lang = self.lang_box.currentData()
        self.ws.lang = lang
        for e in self.tab_entities:
            self.models[e].set_language(lang)

    def _show_all(self, on):
        for e in self.tab_entities:
            self.models[e].set_show_all(on)
            self._set_delegates(self.views[e], self.models[e])

    def _add_row(self, e):
        v = self.views[e]
        cur = v.currentIndex()
        i = self.models[e].add_row(cur.row() + 1 if cur.isValid() and cur.row() < len(self.ws.tables[e]) else None)
        v.setCurrentIndex(self.models[e].index(i, 0))
        v.setFocus()

    def _del_rows(self, e):
        rows = {ix.row() for ix in self.views[e].selectedIndexes()}
        n = self.models[e].delete_rows(rows)
        self.summary.setText(_U("Видалено рядків: {n}", n=n))

    def import_file(self, entity, path=None, append=None):
        from foilcast import importers
        if path is None:
            path, _ = QFileDialog.getOpenFileName(self, _U("Імпорт у таблицю «{title}»", title=TAB_TITLES[entity]), self.ws.folder,
                                                  _U("Таблиці (*.xlsx *.xlsm *.xls *.csv *.tsv *.txt *.json *.ods *.html);;Усі файли (*)"))
        if not path:
            return None
        try:
            sheet = ""
            names = importers.list_sheets(path)
            if names:                                    # книга/пакет: беремо аркуш із назвою сутності, інакше перший
                sheet = next((n for n in names if schema.find_entity(n) == entity), names[0])
            raw = importers.load_table(path, sheet)
        except ValueError as exc:
            QMessageBox.warning(self, _U("Файл не прочитано"), str(exc))
            return None
        if append is None and len(self.ws.tables[entity]):
            box = QMessageBox(self)
            box.setWindowTitle(_U("Імпорт"))
            box.setText(_U("У таблиці вже є рядки."))
            add = box.addButton(_U("Додати в кінець"), QMessageBox.AcceptRole)
            rep = box.addButton(_U("Замінити"), QMessageBox.DestructiveRole)
            box.addButton(_U("Скасувати"), QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() is add:
                append = True
            elif box.clickedButton() is rep:
                append = False
            else:
                return None
        n, skipped = self.models[entity].load_grid(raw["rows"], append=bool(append))[:2]
        if n == 0:
            QMessageBox.information(self, _U("Імпорт"), _U("Заголовки файла не схожі на назви полів цієї таблиці. Для довільних файлів "
            "скористайтеся «Майстер імпорту файла…» у головному вікні."))
        else:
            self.summary.setText(_U("Імпортовано рядків: {n}", n=n) + (_U("; не зіставлено колонок: {skipped}", skipped=skipped) if skipped else ""))
        return n

    def export_table(self, entity, path=None, fmt=None, lang=None):
        table = self.ws.tables[entity]
        ds = self.ws.to_dataset()
        if not len(table):
            QMessageBox.information(self, _U("Експорт"), _U("Таблиця порожня."))
            return None
        if path is None:
            path, flt = QFileDialog.getSaveFileName(
                self, _U("Експорт «{title}»", title=TAB_TITLES[entity]), os.path.join(self.ws.folder, entity + "_export"),
                "Excel (*.xlsx);;CSV (*.csv);;OpenDocument (*.ods);;JSON (*.json)", options=QFileDialog.DontConfirmOverwrite)
            if not path:
                return None
        ext = os.path.splitext(path)[1].lower().lstrip(".") or (fmt or "xlsx")
        ext = ext if ext in templates.FORMATS else "xlsx"
        lang = lang or self.lang_box.currentData()
        folder, stem = os.path.dirname(path) or ".", os.path.splitext(os.path.basename(path))[0]
        if ext == "csv":
            target = templates.unique_path(os.path.join(folder, stem + ".csv"))
            dflt = templates.CSV_DEFAULTS[FL.normalize_lang(lang)]
            keep, table.lang = table.lang, FL.normalize_lang(lang)         # мову таблиці в інтерфейсі не змінюємо
            try:
                text = table.to_csv_text(dflt["delimiter"], dflt["decimal"], headers="labels")
            finally:
                table.lang = keep
            with open(target, "wb") as fh:
                fh.write(b"\xef\xbb\xbf" + text.encode("utf-8"))
            files = [target]
        else:
            files = templates.export_dataset(ds, folder, lang, ext, [entity], stem, docs=False)
        self.summary.setText(_U("Експортовано: ") + ", ".join(os.path.basename(f) for f in files))
        return files

    # ---------- перевірка
    def refresh_issues(self):
        issues = self.ws.issues()
        self.issue_list.clear()
        errs = sum(1 for i in issues if i.level == "error")
        warns = sum(1 for i in issues if i.level == "warn")
        for i in issues[:300]:
            where = TAB_TITLES.get(i.entity, "") + (_U(", рядок {p1}", p1=i.row + 1) if i.row is not None else "")
            icon = "✖" if i.level == "error" else "⚠"
            it = QListWidgetItem(f"{icon} {where}: {i.text}")
            it.setData(Qt.UserRole, (i.entity, i.row, i.field))
            it.setForeground(QColor("#c00000") if i.level == "error" else QColor("#9c6500"))
            self.issue_list.addItem(it)
        ok, why = self.ws.ready()
        self.summary.setText((_U("Помилок: {errs} · попереджень: {warns}. ", errs=errs, warns=warns) if issues else _U("Зауважень немає. "))
                             + (_U("Можна формувати звіт.") if ok else _U("Щоб сформувати звіт: ") + "; ".join(why) + "."))
        self.run_btn.setEnabled(True)
        self._ready = ok
        self._issues = issues
        return issues

    def _goto_issue(self, item):
        data = item.data(Qt.UserRole)
        if not data:
            return
        entity, row, field = data
        if entity in self.tab_entities:
            self.tabs.setCurrentIndex(self.tab_entities.index(entity))
            m, v = self.models[entity], self.views[entity]
            if row is not None and field in m.names:
                v.setCurrentIndex(m.index(row, m.names.index(field)))
                v.setFocus()

    # ---------- збереження
    def save(self):
        try:
            saved = self.ws.save()
        except OSError as exc:
            QMessageBox.critical(self, _U("Не збережено"), _U("Не вдалося записати файли в {self_ws_folder}:\n{exc}", self_ws_folder=self.ws.folder, exc=exc))
            return None
        self.summary.setText(_U("Збережено: ") + (", ".join(os.path.basename(p) for p in saved.values()) or _U("немає даних")))
        return saved

    def save_and_generate(self):
        ok, why = self.ws.ready()
        codes = {c for c, _t in self.ws.blockers()}
        if not ok and codes == {"examples"}:                 # заважають лише приклади шаблону: можна свідомо запустити як демо
            if QMessageBox.question(self, _U("Приклади в таблицях"),
                                    _U("У таблицях лишилися рядки-приклади з шаблону (коди EX-…). Звіт буде про вигадані "
            "дані.\n\nСформувати як демо?")) == QMessageBox.Yes:
                ok, why = self.ws.ready(allow_examples=True)
        if not ok:
            QMessageBox.warning(self, _U("Ще не можна формувати звіт"), "\n".join("• " + r for r in why))
            return False
        if self.save() is None:
            return False
        self.generate = True
        self.accept()
        return True

    def _confirm_close(self):
        """Є незбережені зміни -> запитати. True — можна закривати."""
        if not self.ws.dirty() or self.generate:
            return True
        box = QMessageBox(self)
        box.setWindowTitle(_U("Зберегти зміни?"))
        box.setText(_U("У таблицях є незбережені зміни."))
        sv = box.addButton(_U("Зберегти"), QMessageBox.AcceptRole)
        ds = box.addButton(_U("Не зберігати"), QMessageBox.DestructiveRole)
        box.addButton(_U("Скасувати"), QMessageBox.RejectRole)
        box.exec()
        if box.clickedButton() is sv:
            return self.save() is not None
        return box.clickedButton() is ds

    def reject(self):
        if self._confirm_close():
            super().reject()

    def closeEvent(self, e):
        if self._confirm_close():
            super().closeEvent(e)
        else:
            e.ignore()
