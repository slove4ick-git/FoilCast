"""1.31.0: вікно «Перевір перед формуванням» — 3 групи зауважень людською мовою, «Відкрити рядок у Excel»."""
import logging

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (
    QDialog, QHeaderView, QHBoxLayout, QLabel, QPushButton, QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)

from foilcast.engine import problem_info
from foilcast.i18n import _U

log = logging.getLogger("foilcast")


def open_in_excel(path, sheet=None, row=None):
    """Відкриває файл на аркуші й рядку (0.8.0: через foilcast.opener — Windows: Excel COM; інші ОС: програма за замовчуванням)
    і копіює адресу в буфер обміну, якщо перейти до рядка не вдалося. -> текст для журналу."""
    from foilcast import opener
    res = opener.open_at(path, sheet, row)
    if res.clipboard and res.method != "excel_com":
        try:
            QGuiApplication.clipboard().setText(res.clipboard)
        except Exception:  # noqa: BLE001
            pass
    return res.message


class PrecheckDialog(QDialog):
    """items: [{"group","level","what","where","todo","text","path","sheet","row"}]."""

    def __init__(self, summary_text, items, parent=None, critical=0):
        super().__init__(parent)
        self.setWindowTitle(_U("Перевір перед формуванням"))
        self.resize(900, 600)
        lay = QVBoxLayout(self)
        self.info = QLabel(summary_text)
        self.info.setWordWrap(True)
        self.info.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.info)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels([_U("Що сталося"), _U("Де"), _U("Що зробити")])
        # 1.33.2: повний текст без обрізання «…» — перенос по словах, колонки за шириною вікна (38 % / 28 % / решта)
        self.tree.setWordWrap(True)
        self.tree.setTextElideMode(Qt.ElideNone)
        self.tree.setUniformRowHeights(False)
        self.tree.header().setSectionResizeMode(QHeaderView.Interactive)
        self.tree.header().setStretchLastSection(True)
        self.items = items
        groups = {}
        for lv in (1, 2, 3):
            n = sum(1 for it in items if it["level"] == lv)
            g = QTreeWidgetItem([f"{problem_info.GROUPS[lv]} ({n})"])
            f = g.font(0)
            f.setBold(True)
            g.setFont(0, f)
            g.setFirstColumnSpanned(False)
            self.tree.addTopLevelItem(g)
            groups[lv] = g
            g.setExpanded(lv in (1, 2))
        self._leaves = []
        for i, it in enumerate(items):
            node = QTreeWidgetItem(["", "", ""])
            node.setData(0, Qt.UserRole, i)
            node.setToolTip(0, it["text"])
            groups[it["level"]].addChild(node)
            labels = []
            for c, txt in enumerate((it["what"], it["where"], it["todo"])):
                # 1.33.2: повний текст (перенос по словах) замість обрізання «…»
                lb = QLabel(txt)
                lb.setWordWrap(True)
                lb.setMargin(3)
                lb.setStyleSheet("background: transparent;")
                lb.setAttribute(Qt.WA_TransparentForMouseEvents, True)
                self.tree.setItemWidget(node, c, lb)
                labels.append(lb)
            self._leaves.append((node, labels))
        lay.addWidget(self.tree, 1)
        self.status = QLabel("")
        self.status.setObjectName("muted")
        lay.addWidget(self.status)
        row = QHBoxLayout()
        self.open_btn = QPushButton(_U("Відкрити рядок у Excel"))
        self.open_btn.setEnabled(False)
        self.open_btn.clicked.connect(self.open_selected)
        self.back_btn = QPushButton(_U("Повернутися до файлів"))
        self.back_btn.clicked.connect(self.reject)
        self.go_btn = QPushButton(_U("Продовжити попри зауваження") if critical else _U("Продовжити"))
        self.go_btn.setObjectName("primary")
        self.go_btn.clicked.connect(self.accept)
        row.addWidget(self.open_btn)
        row.addStretch(1)
        row.addWidget(self.back_btn)
        row.addWidget(self.go_btn)
        lay.addLayout(row)
        (self.back_btn if critical else self.go_btn).setDefault(True)
        self.tree.currentItemChanged.connect(self._sel)
        self.tree.itemDoubleClicked.connect(lambda *_: self.open_selected())

    def _fit_columns(self):
        w = max(self.tree.viewport().width(), 300)
        self.tree.setColumnWidth(0, int(w * 0.38))
        self.tree.setColumnWidth(1, int(w * 0.28))
        widths = [self.tree.columnWidth(0), self.tree.columnWidth(1), max(w - self.tree.columnWidth(0)
                                                                          - self.tree.columnWidth(1), 120)]
        for node, labels in getattr(self, "_leaves", []):
            h = max(lb.heightForWidth(max(widths[c] - 4, 60)) for c, lb in enumerate(labels))
            node.setSizeHint(0, QSize(10, max(h + 4, 24)))
        self.tree.doItemsLayout()

    def showEvent(self, e):
        super().showEvent(e)
        self._fit_columns()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._fit_columns()

    def _sel(self, cur, _prev):
        i = cur.data(0, Qt.UserRole) if cur is not None else None
        self.open_btn.setEnabled(i is not None and bool(self.items[i].get("path")))

    def open_selected(self):
        cur = self.tree.currentItem()
        i = cur.data(0, Qt.UserRole) if cur is not None else None
        if i is None:
            return
        it = self.items[i]
        self.status.setText(open_in_excel(it.get("path"), it.get("sheet"), it.get("row")))

    def details_text(self):
        return "\n".join(f"{it['group']}: {it['text']}" for it in self.items)
