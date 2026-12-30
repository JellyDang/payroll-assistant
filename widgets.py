from pathlib import Path

import qtawesome as qa
from PySide6.QtCore import QDate, QPoint, QSignalBlocker, Qt, QThread, QUrl, Signal
from PySide6.QtGui import (
    QColor,
    QDesktopServices,
    QIcon,
    QPainter,
    QPen,
    QPixmap,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

BLUE = "#1753f4"
GREEN = "#078544"
INK = "#192135"
CSS = """
QWidget {font-size:15px;color:#192135;}
QMainWindow,QDialog,QWidget#paper,QScrollArea,QScrollArea>QWidget>QWidget {background:white;}
QFrame#side {background:#edf2fc;}
QFrame#hair {background:#d8dfeb;}
QLabel#title {font-size:26px;font-weight:700;}
QLabel#brand {font-size:22px;font-weight:700;}
QLabel#heading {font-size:19px;font-weight:600;}
QLabel#note {color:#58657e;font-size:14px;}
QPushButton,QComboBox,QDateTimeEdit,QSpinBox,QLineEdit,QTextEdit,QTextBrowser,QTableWidget {
 border:1px solid #b9c4d6;background:white;border-radius:5px;padding:5px 9px;}
QLineEdit,QComboBox,QSpinBox,QDateTimeEdit {min-height:23px;selection-background-color:#2459dc;}
QLineEdit:focus,QComboBox:focus,QDateTimeEdit:focus,QTextEdit:focus,QSpinBox:focus {border-color:#245cff;}
QComboBox::drop-down,QDateEdit::drop-down,QDateTimeEdit::drop-down {width:22px; border:0;}
QPushButton {min-height:23px;padding:5px 13px;}
QPushButton:focus {border-color:#265cff;}
QPushButton:hover,QPushButton:checked,QToolButton:hover {background:#edf3ff;color:#164ef0;border-color:#9ebaff;}
QPushButton#primary {background:#174fff;color:white;border-color:#174fff;font-weight:600;}
QPushButton#primary:hover {background:#003dcf;}
QPushButton#nav {background:transparent;text-align:left;border:none;padding:10px 13px;font-size:16px;}
QPushButton#nav:checked {color:#104bfa;background:#d6e4ff;font-weight:600;}
QPushButton#nav:hover {background:#dee9ff;}
QPushButton#link {border:none;color:#134cef;padding:3px 6px;}
QPushButton:disabled,QPushButton#link:disabled,QPushButton#primary:disabled {color:#8792a7;background:#eff2f7;border-color:#e0e6f0;}
QToolButton {border:none;padding:5px;}
QTabWidget::pane {border:0;border-top:1px solid #d0d8e6;}
QTabBar::tab {font-size:16px;margin-right:20px;padding:13px 9px;border-bottom:3px solid transparent;}
QTabBar::tab:selected {color:#174fff;font-weight:bold;border-color:#174fff;}
QTableWidget {padding:0;gridline-color:#e0e6ee;border-color:#d5ddea;selection-color:#17223e;selection-background-color:#eaf1ff;}
QTableWidget::item {padding:5px 8px;border-bottom:1px solid #e4e9f1;}
QHeaderView::section {background:#f1f4fa;border:0;border-bottom:1px solid #dae2ed;padding:9px 8px;font-weight:600;}
QTableCornerButton::section {background:#f1f4fa;border:0;}
QScrollBar:vertical {width:10px;background:#fafbfd;}
QScrollBar::handle:vertical {background:#ccd5e3;min-height:18px;border-radius:4px;}
QScrollBar::sub-line:vertical,QScrollBar::add-line:vertical {height:0;}
QCheckBox {spacing:7px;}
QCheckBox::indicator,QTableWidget::indicator {width:17px;height:17px;}
QMenu {background:white;padding:6px;border:1px solid #ccd5e3;}
QMenu#months QPushButton {border:0;padding:6px 9px;}
QMenu#months QPushButton:checked {background:#174fff;color:white;}
QMenu#months QPushButton:focus:!checked {background:#eaf1ff;color:#174fff;}
QMenu::item {padding:6px 16px;}
QMenu::item:selected {background:#e6efff;}
QToolTip {background:#fff;color:#152040;border:1px solid #ccd5e3;padding:4px;}
"""


def icon(name, color=INK):
    return qa.icon("fa5s." + name, color=color)


def logo_pixmap(size):
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.scale(size / 256, size / 256)
    p.setPen(Qt.NoPen)

    p.setBrush(QColor(BLUE))
    p.drawRoundedRect(0, 0, 256, 256, 57, 57)

    ink = p.brush()
    paper = QColor("#ffffff")
    branch = QColor("#c6dbff")
    p.setPen(QPen(branch, 11, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    p.drawLine(128, 90, 128, 121)
    p.drawLine(68, 121, 188, 121)
    for x in (68, 188):
        p.drawLine(x, 121, x, 151)

    p.setPen(Qt.NoPen)
    p.setBrush(paper)
    p.drawRoundedRect(72, 32, 112, 65, 11, 11)
    p.setPen(QPen(ink, 9, Qt.SolidLine, Qt.FlatCap))
    p.drawLine(72, 56, 184, 56)
    p.drawLine(110, 56, 110, 97)
    if size >= 32:
        p.drawLine(146, 56, 146, 97)

    for x in (68, 188):
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(x - 47, 145, 94, 70, 12, 12)
        p.setPen(QPen(ink, 10, Qt.SolidLine, Qt.RoundCap))
        p.drawLine(x - 47, 154, x, 186)
        p.drawLine(x, 186, x + 47, 154)
    p.end()
    return pix


def logo():
    result = QIcon()
    for size in (16, 24, 32, 40, 80, 128, 256, 512):
        result.addPixmap(logo_pixmap(size))
    return result


def label(text, style="", wrap=False):
    w = QLabel(text)
    w.setTextFormat(Qt.PlainText)
    w.setObjectName(style)
    w.setWordWrap(wrap)
    return w


def btn(text, fn, style="", glyph=None, tip=""):
    w = QPushButton(text)
    w.setObjectName(style)
    w.setAutoDefault(False)
    w.clicked.connect(lambda: fn())
    w.setCursor(Qt.PointingHandCursor)
    if glyph:
        w.setIcon(
            icon(
                glyph,
                "white" if style == "primary" else BLUE if style == "link" else INK,
            )
        )
    if tip:
        w.setToolTip(tip)
    return w


def box(*items, vertical=False, gap=10, margins=(0, 0, 0, 0)):
    w = QWidget()
    lay = (QVBoxLayout if vertical else QHBoxLayout)(w)
    lay.setContentsMargins(*margins)
    lay.setSpacing(gap)
    for item in items:
        if item is None:
            lay.addStretch()
        elif isinstance(item, tuple):
            lay.addWidget(*item)
        elif isinstance(item, int):
            lay.addSpacing(item)
        elif isinstance(item, str):
            lay.addWidget(label(item))
        else:
            lay.addWidget(item)
    return w


def stack(*items, **kw):
    return box(*items, vertical=True, **kw)


def line():
    w = QFrame()
    w.setObjectName("hair")
    w.setFixedHeight(1)
    return w


def scroll(content):
    w = QScrollArea()
    w.setFrameShape(QFrame.NoFrame)
    w.setWidgetResizable(True)
    w.setWidget(content)
    return w


def page(content, *actions):
    return stack(
        (scroll(content), 1), line(), box(*actions, margins=(4, 11, 4, 13)), gap=0
    )


class Field(QLineEdit):
    directory = None
    can_open = False

    def mouseDoubleClickEvent(self, event):
        if self.can_open and event.button() == Qt.LeftButton and self.text().strip():
            event.accept()
            self.open_selected()
            return
        super().mouseDoubleClickEvent(event)

    def open_selected(self):
        value = self.text().strip()
        try:
            path = Path(value).expanduser().resolve()
            if self.directory:
                if not value or not path.is_dir():
                    return warn(self, "请先选择已有的文件夹。")
            elif not path.is_file() or path.suffix.lower() != ".xlsx":
                return warn(self, "请先选择已有的 .xlsx 文件。")
            open_path(path)
        except (OSError, RuntimeError, ValueError):
            warn(self, "无法打开，请检查路径、访问权限和系统默认应用。")

    def dragEnterEvent(self, event):
        if self.directory is None:
            return super().dragEnterEvent(event)
        urls = event.mimeData().urls()
        if len(urls) == 1 and urls[0].isLocalFile():
            path = Path(urls[0].toLocalFile())
            if (
                path.is_dir()
                if self.directory
                else path.is_file() and path.suffix.lower() == ".xlsx"
            ):
                event.acceptProposedAction()
                return
        event.ignore()

    def dropEvent(self, event):
        if self.directory is None:
            return super().dropEvent(event)
        self.setText(event.mimeData().urls()[0].toLocalFile())
        event.acceptProposedAction()


def edit(text="", hint="", secret=False):
    w = Field(text)
    w.setPlaceholderText(hint)
    w.setMinimumWidth(70)
    if secret:
        w.setEchoMode(QLineEdit.Password)
        act = w.addAction(icon("eye", "#738098"), QLineEdit.TrailingPosition)
        act.triggered.connect(
            lambda: w.setEchoMode(
                QLineEdit.Normal
                if w.echoMode() == QLineEdit.Password
                else QLineEdit.Password
            )
        )
    return w


def combo(items, editable=False):
    w = QComboBox()
    w.addItems(items)
    w.setEditable(editable)
    w.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
    w.setMinimumContentsLength(4)
    w.setMinimumWidth(90)
    return w


def spin(v, low=0, high=1048576):
    w = QSpinBox()
    w.setRange(low, high)
    w.setValue(v)
    if low == 0:
        w.setSpecialValueText("自动")
    return w


class MonthPicker(QComboBox):
    """Only commit a year/month when a month button is chosen."""

    dateChanged = Signal(QDate)

    def __init__(self):
        super().__init__()
        self.setMinimumWidth(157)
        self.setAccessibleName("选择月份")
        self.addItem("")
        self._date = QDate()
        self.setDate(QDate.currentDate())
        self.popup = QMenu(self)
        self.popup.setObjectName("months")
        self.popup.aboutToHide.connect(self.hidePopup)
        self.year_label = label("")
        self.year_label.setAlignment(Qt.AlignCenter)
        self.prev = btn("", lambda: self.browse(-1), glyph="chevron-left", tip="上一年")
        self.next = btn("", lambda: self.browse(1), glyph="chevron-right", tip="下一年")
        panel = QWidget()
        grid = QGridLayout(panel)
        grid.setContentsMargins(5, 4, 5, 5)
        grid.setSpacing(4)
        grid.addWidget(box(self.prev, (self.year_label, 1), self.next), 0, 0, 1, 4)
        grid.addWidget(line(), 1, 0, 1, 4)
        self.buttons = []
        for i in range(12):
            button = btn(f"{i + 1}月", lambda n=i + 1: self.choose(n))
            button.setCheckable(True)
            button.setMinimumWidth(60)
            self.buttons.append(button)
            grid.addWidget(button, 2 + i // 4, i % 4)
        action = QWidgetAction(self.popup)
        action.setDefaultWidget(panel)
        self.popup.addAction(action)

    def date(self):
        return self._date

    def text(self):
        return self.currentText()

    def setDate(self, date):
        first = QDate(date.year(), date.month(), 1)
        if first.isValid() and first != self._date:
            self._date = first
            self.setItemText(0, first.toString("yyyy年M月"))
            self.dateChanged.emit(first)

    def browse(self, delta):
        self.year += delta
        self.year_label.setText(f"{self.year}年")
        self.prev.setEnabled(self.year > 1752)
        self.next.setEnabled(self.year < 9999)
        for n, button in enumerate(self.buttons, 1):
            button.setChecked(
                self.year == self._date.year() and n == self._date.month()
            )

    def showPopup(self):
        self.year = self._date.year()
        self.browse(0)
        self.popup.popup(self.mapToGlobal(QPoint(0, self.height() + 3)))
        self.buttons[self._date.month() - 1].setFocus()

    def choose(self, number):
        self.popup.close()
        self.setDate(QDate(self.year, number, 1))


class SavedMonthPicker(QComboBox):
    """Only months with saved payroll formulas in the local calendar year."""

    def __init__(self):
        super().__init__()
        self.setAccessibleName("薪酬月份")
        self.setFixedWidth(self.fontMetrics().horizontalAdvance("月" * 10) + 40)
        self.setPlaceholderText("暂无可选月份")
        self.setStyleSheet("QComboBox { combobox-popup: 0; }")

    def refresh(self, months, preferred=None):
        year = QDate.currentDate().year()
        keys = [
            f"{year}-{m:02d}" for m in range(12, 0, -1) if f"{year}-{m:02d}" in months
        ]
        previous = self.currentData()
        selected = preferred if preferred in keys else previous
        with QSignalBlocker(self):
            self.clear()
            for key in keys:
                self.addItem(
                    QDate.fromString(key, "yyyy-MM").toString("yyyy年M月"), key
                )
            if keys:
                self.setCurrentIndex(keys.index(selected) if selected in keys else 0)
        self.setEnabled(bool(keys))
        return previous != self.currentData()

    def date(self):
        return QDate.fromString(self.currentData() or "", "yyyy-MM")

    def text(self):
        return self.currentText()


def month(*, compact=False):
    picker = MonthPicker()
    if compact:
        picker.setFixedWidth(picker.fontMetrics().horizontalAdvance("月" * 10) + 40)
    return picker


def chooser(field, directory=False, *, can_open=False, workspace=None):
    field.directory = directory
    field.setAcceptDrops(True)
    field.setToolTip("可拖入文件夹" if directory else "可拖入 .xlsx 文件")

    def choose():
        start = field.text() or str(Path.home())
        if (
            workspace is not None
            and workspace.text()
            and Path(workspace.text()).is_dir()
        ):
            start = workspace.text()
        if directory:
            path = QFileDialog.getExistingDirectory(field, "选择目录", start)
        else:
            path = QFileDialog.getOpenFileName(
                field, "选择 Excel 文件", start, "Excel (*.xlsx)"
            )[0]
        if path:
            field.setText(path)

    action = field.addAction(
        icon("folder-open", "#ed9e1d") if directory else icon("file-excel", GREEN),
        QLineEdit.LeadingPosition,
    )
    if can_open:
        field.can_open = True
        action.setToolTip("打开文件夹" if directory else "打开文件")
        action.triggered.connect(field.open_selected)
        field.setToolTip(field.toolTip() + "，双击路径或单击左侧图标打开")
    return btn("选择目录" if directory else "选择文件", choose)


def table(head, widths=None):
    w = QTableWidget(0, len(head))
    w.setHorizontalHeaderLabels(head)
    w.verticalHeader().hide()
    w.verticalHeader().setDefaultSectionSize(43)
    w.horizontalHeader().setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    w.setEditTriggers(QAbstractItemView.NoEditTriggers)
    w.setSelectionBehavior(QAbstractItemView.SelectRows)
    w.setSelectionMode(QAbstractItemView.SingleSelection)
    w.setShowGrid(False)
    w.setWordWrap(False)
    w.setMinimumHeight(180)
    for i, width in enumerate(widths or [0] * len(head)):
        if width:
            w.setColumnWidth(i, width)
        else:
            w.horizontalHeader().setSectionResizeMode(i, QHeaderView.Stretch)
    w.horizontalHeader().setMinimumSectionSize(42)
    return w


def cell(t, r, c, text, checked=None, color=None):
    item = QTableWidgetItem(str(text))
    item.setToolTip(str(text))
    if checked is not None:
        item.setCheckState(Qt.Checked if checked else Qt.Unchecked)
    if color:
        item.setForeground(QColor(color))
    t.setItem(r, c, item)
    return item


def checked(t):
    return [
        r
        for r in range(t.rowCount())
        if t.item(r, 0)
        and t.item(r, 0).checkState() == Qt.Checked
        and not t.isRowHidden(r)
    ]


def select_all(t, enabled):
    t.blockSignals(True)
    for r in range(t.rowCount()):
        item = t.item(r, 0)
        if item and item.flags() & Qt.ItemIsUserCheckable and not t.isRowHidden(r):
            item.setCheckState(Qt.Checked if enabled else Qt.Unchecked)
    t.blockSignals(False)


def warn(w, text):
    m = QMessageBox(w)
    m.setWindowTitle("薪酬助手")
    m.setTextFormat(Qt.PlainText)
    m.setText(str(text))
    m.setIcon(QMessageBox.Warning)
    m.addButton("知道了", QMessageBox.AcceptRole)
    m.exec()


def confirm(w, title, body, action="确认"):
    m = QMessageBox(w)
    m.setWindowTitle("请确认")
    m.setTextFormat(Qt.PlainText)
    m.setText(title)
    m.setInformativeText(body)
    m.setIcon(QMessageBox.Question)
    cancel = m.addButton("取消", QMessageBox.RejectRole)
    ok = m.addButton(action, QMessageBox.AcceptRole)
    m.setDefaultButton(cancel)
    m.exec()
    return m.clickedButton() == ok


def dialog(parent, title, content, ok="保存", width=560, validate=None):
    d = QDialog(parent)
    d.setWindowTitle(title)
    lay = QVBoxLayout(d)
    lay.setContentsMargins(20, 20, 20, 16)
    height = parent.screen().availableGeometry().height()
    if content.minimumSizeHint().height() > height - 155:
        pane = scroll(content)
        pane.setMinimumHeight(max(290, height - 175))
        lay.addWidget(pane)
    else:
        lay.addWidget(content)

    def accept():
        try:
            if validate:
                validate()
            d.accept()
        except Exception as e:  # noqa: BLE001 - isolate errors for this task or dialog
            warn(d, e)

    cancel = btn("取消", d.reject)
    submit = btn(ok, accept, "primary")
    if title == "确认发送":
        cancel.setDefault(True)
        cancel.setFocus()
    lay.addWidget(box(None, cancel, submit))
    d.resize(width, d.sizeHint().height())
    return bool(d.exec())


def form(rows):
    w = QWidget()
    lay = QFormLayout(w)
    lay.setContentsMargins(0, 4, 0, 4)
    lay.setSpacing(12)
    lay.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
    for name, field in rows:
        lay.addRow(name, field)
    return w


def open_path(path):
    if (
        not path
        or not Path(path).exists()
        or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(path).resolve())))
    ):
        raise ValueError("无法打开，请先检查文件或目录是否存在")


class Worker(QThread):
    progress = Signal(int, str)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn
        self.error = None
        self.result = None

    def run(self):
        try:
            self.result = self.fn(self)
        except Exception as e:  # noqa: BLE001 - isolate errors for this task or dialog
            self.error = str(e) or type(e).__name__

    def update(self, i, s):
        self.progress.emit(i, s)
