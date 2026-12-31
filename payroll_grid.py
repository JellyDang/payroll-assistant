"""Payroll preview with a shared model for the pinned and scrolling columns."""

from openpyxl.utils import get_column_letter
from PySide6.QtCore import QRect, Qt, Signal
from PySide6.QtGui import QColor, QFontMetrics
from PySide6.QtWidgets import (
    QAbstractItemView,
    QHBoxLayout,
    QHeaderView,
    QListWidget,
    QListWidgetItem,
    QStyledItemDelegate,
    QTableView,
    QWidget,
)

from widgets import box, btn, dialog, edit, stack, table

PINNED = 5
STATUS = 27


class ScoreEditor(QStyledItemDelegate):
    """Keep full precision on edit, even when two different marks round alike."""

    committed = Signal(int, int, str)

    def setEditorData(self, editor, index):
        editor.setAlignment(Qt.AlignCenter)
        editor.setText(index.data(Qt.UserRole) or "")
        editor.selectAll()

    def setModelData(self, editor, model, index):
        if editor.isModified():
            self.committed.emit(index.row(), index.column(), editor.text().strip())


class SheetHeader(QHeaderView):
    def __init__(self, grid, view):
        super().__init__(Qt.Horizontal, view)
        self.grid = grid
        self.setSectionsClickable(True)
        self.setSectionResizeMode(QHeaderView.Fixed)
        self.setMinimumSectionSize(48)
        self.sectionClicked.connect(grid.filter_column)
        self.setCursor(Qt.PointingHandCursor)
        font = self.font()
        font.setBold(True)
        self.setFont(font)

    def paintSection(self, painter, rect, j):
        if not rect.isValid():
            return
        painter.save()
        painter.setClipRect(rect, Qt.IntersectClip)
        active = j in self.grid.filters
        painter.fillRect(rect, QColor("#dfebff" if active else "#f1f4fa"))
        painter.setFont(self.font())
        line = QColor("#d5dfed")
        ink = QColor("#104bda" if active else "#17223e")
        group = self.grid.groups[j]
        area = QRect(rect)
        if group:
            start, end = self.grid.spans[j]
            upper = QRect(
                self.sectionViewportPosition(start),
                0,
                sum(self.sectionSize(k) for k in range(start, end + 1)),
                self.grid.top_height,
            )
            painter.setPen(ink)
            painter.drawText(
                upper.adjusted(4, 0, -4, 0), Qt.AlignCenter | Qt.TextWrapAnywhere, group
            )
            painter.setPen(line)
            painter.drawLine(upper.bottomLeft(), upper.bottomRight())
            if end == j:
                painter.drawLine(upper.topRight(), upper.bottomRight())
            area.setTop(upper.bottom() + 1)
        painter.setPen(line)
        painter.drawLine(area.topRight(), area.bottomRight())
        painter.drawLine(area.bottomLeft(), area.bottomRight())
        painter.setPen(ink)
        painter.drawText(
            area.adjusted(18, 0, -18, 0),
            Qt.AlignCenter | Qt.TextWrapAnywhere,
            self.grid.labels[j],
        )
        painter.setPen(QColor("#104bda" if active else "#61718a"))
        painter.drawText(
            area.adjusted(0, 0, -5, 0),
            Qt.AlignRight | Qt.AlignVCenter,
            "▼" if active else "▾",
        )
        painter.restore()


class PayrollGrid(QWidget):
    def __init__(self, labels):
        super().__init__()
        self.filters = {}
        self.hidden = set()
        self.labels = [*labels, "核算状态"]
        self.groups = [""] * len(self.labels)
        self.right = table(self.labels, [100] * len(self.labels))
        self.left = QTableView()
        self.left.setModel(self.right.model())
        self.left.setSelectionModel(self.right.selectionModel())
        self.left.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.left.setShowGrid(False)
        self.left.setStyleSheet("""
        QTableView {background:white;border:1px solid #d5ddea;border-right:2px solid #aec3e5;selection-color:#17223e;selection-background-color:#eaf1ff;}
        QTableView::item {padding:5px 8px;border-bottom:1px solid #e4e9f1;}
        """)
        layout = QHBoxLayout(self)
        layout.setSpacing(0)
        layout.setContentsMargins(0, 0, 0, 0)
        for view in (self.left, self.right):
            view.setHorizontalHeader(SheetHeader(self, view))
            view.verticalHeader().hide()
            view.verticalHeader().setDefaultSectionSize(43)
            view.setWordWrap(True)
            view.setTextElideMode(Qt.ElideNone)
            view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOn)

        self.left.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.frozen = stack(
            (self.left, 1),
            margins=(0, 0, 0, self.right.horizontalScrollBar().sizeHint().height()),
        )
        layout.addWidget(self.frozen)
        layout.addWidget(self.right, 1)
        self.left.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        a, b = self.left.verticalScrollBar(), self.right.verticalScrollBar()
        a.valueChanged.connect(b.setValue)
        b.valueChanged.connect(a.setValue)
        self.reset(labels)

    def reset(self, labels, groups=None):
        self.labels = [*labels, "核算状态"]
        self.groups = [*(groups or [""] * STATUS), ""]
        self.filters.clear()
        self.right.setHorizontalHeaderLabels(self.labels)
        self.right.horizontalScrollBar().setValue(0)
        self.fit()

    def text(self, i, j):
        if j == 26:
            return self.right.cellWidget(i, j).currentText()
        item = self.right.item(i, j)
        return item.text() if item else ""

    def fit(self):
        self.widths = [108 if j == 26 else 70 for j in range(len(self.labels))]
        self.lines = {}
        self.row_heights = {}
        for i in range(self.right.rowCount()):
            self.measure(i)
        self.arrange()
        self.apply_filters()

    def measure(self, i):
        fm = self.right.fontMetrics()
        lines = 1
        for j in range(len(self.labels)):
            parts = self.text(i, j).split("\n")
            lines = max(lines, len(parts))
            self.widths[j] = max(
                self.widths[j], max(map(fm.horizontalAdvance, parts)) + 28
            )
        self.lines[i] = lines

    def row_changed(self, i):
        self.measure(i)
        self.arrange()
        self.apply_filters()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.arrange()

    def arrange(self):
        fm = QFontMetrics(self.right.horizontalHeader().font())
        sizes = self.widths.copy()
        self.spans = {}
        visible = [j for j in range(len(sizes)) if j not in self.hidden]
        pinned = [j for j in visible if j < PINNED]
        for j in visible:
            sizes[j] = max(
                sizes[j],
                max(map(fm.horizontalAdvance, self.labels[j].split("\n"))) + 44,
            )
            if self.groups[j]:
                prev = self.spans.get(j - 1)
                start = (
                    prev[0]
                    if prev and j != PINNED and self.groups[j - 1] == self.groups[j]
                    else j
                )
                for k in range(start, j + 1):
                    self.spans[k] = (start, j)
        # Keep the whole pinned region visible, wrapping long department names.
        budget = max(72 * len(pinned), int(self.width() * 0.64) - 4)
        for n, j in enumerate(sorted(pinned, key=sizes.__getitem__)):
            sizes[j] = min(sizes[j], budget // (len(pinned) - n))
            budget -= sizes[j]
        remaining = max(150, self.width() - sum(sizes[j] for j in pinned) - 26)
        for j in visible:
            if j >= PINNED:
                sizes[j] = min(sizes[j], remaining)

        def text_height(metrics, text, width):
            return metrics.boundingRect(
                QRect(0, 0, width, 100000), Qt.TextWrapAnywhere, text
            ).height()

        self.top_height = 0
        for start, end in set(self.spans.values()):
            self.top_height = max(
                self.top_height,
                text_height(fm, self.groups[start], sum(sizes[start : end + 1]) - 10)
                + 14,
            )
        height = (
            self.top_height
            + max(text_height(fm, self.labels[j], sizes[j] - 36) for j in visible)
            + 18
        )
        for view in (self.left, self.right):
            view.horizontalHeader().setFixedHeight(height)
            for j, width in enumerate(sizes):
                hide = j in self.hidden or (j < PINNED) != (view is self.left)
                view.setColumnHidden(j, hide)
                if not hide:
                    view.setColumnWidth(j, width)
            view.horizontalHeader().viewport().update()
        full = self.left.horizontalHeader().length() + 4
        self.frozen.setVisible(full > 4)
        self.frozen.setFixedWidth(full)
        body = self.right.fontMetrics()
        wrapped = [j for j in visible if self.widths[j] > sizes[j]]
        for i in range(self.right.rowCount()):
            h = max(43, body.lineSpacing() * self.lines.get(i, 1) + 18)
            for j in wrapped:
                h = max(h, text_height(body, self.text(i, j), sizes[j] - 26) + 18)
            self.row_heights[i] = h
            self.set_height(i, h)

    def set_height(self, i, h):
        for view in (self.left, self.right):
            if not view.isRowHidden(i) and view.rowHeight(i) != h:
                view.setRowHeight(i, h)

    def apply_filters(self):
        for i in range(self.right.rowCount()):
            hide = any(
                self.text(i, j) not in allowed for j, allowed in self.filters.items()
            )
            for view in (self.left, self.right):
                view.setRowHidden(i, hide)
            if not hide:
                self.set_height(i, self.row_heights[i])
        for view in (self.left, self.right):
            view.horizontalHeader().viewport().update()

    def clear_filters(self):
        self.filters.clear()
        self.apply_filters()

    def choose(self, title, options, selected, apply):
        search = edit(hint="搜索")
        listing = QListWidget()
        listing.setMinimumHeight(260)
        for key, text in options:
            item = QListWidgetItem(text or "（空白）", listing)
            item.setToolTip(text)
            item.setData(Qt.UserRole, key)
            item.setCheckState(Qt.Checked if key in selected else Qt.Unchecked)

        def mark(state):
            for i in range(listing.count()):
                item = listing.item(i)
                if not item.isHidden():
                    item.setCheckState(state)

        def find(text):
            for i in range(listing.count()):
                item = listing.item(i)
                item.setHidden(text.casefold() not in item.text().casefold())

        def save():
            keys = {
                listing.item(i).data(Qt.UserRole)
                for i in range(listing.count())
                if listing.item(i).checkState() == Qt.Checked
            }
            apply(keys)

        search.textChanged.connect(find)
        actions = [
            btn("全选", lambda: mark(Qt.Checked), "link"),
            btn("清空", lambda: mark(Qt.Unchecked), "link"),
            None,
        ]
        dialog(
            self,
            title,
            stack(search, box(*actions), listing),
            ok="确定",
            width=410,
            validate=save,
        )

    def filter_column(self, j):
        values = {self.text(i, j) for i in range(self.right.rowCount())}

        def apply(keys):
            if keys == values:
                self.filters.pop(j, None)
            else:
                self.filters[j] = keys
            self.apply_filters()

        self.choose(
            "筛选 · " + self.labels[j],
            [(v, v) for v in sorted(values)],
            self.filters.get(j, values),
            apply,
        )

    def columns(self):
        options = [
            (j, (get_column_letter(j + 1) + "  " if j < STATUS else "") + title)
            for j, title in enumerate(self.labels)
        ]
        all_cols = set(range(len(options)))

        def apply(keys):
            if not keys:
                raise ValueError("至少保留一列")
            self.hidden = all_cols - keys
            self.arrange()

        self.choose("选择显示的列", options, all_cols - self.hidden, apply)
