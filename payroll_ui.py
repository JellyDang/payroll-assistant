from copy import deepcopy
from decimal import Decimal

from PySide6.QtCore import QDate, QDateTime, QSignalBlocker, Signal
from PySide6.QtWidgets import QCheckBox, QTabWidget, QVBoxLayout, QWidget

from payroll import DEFAULT, TITLES, Plan, employees, org, percentage
from widgets import (
    SavedMonthPicker,
    box,
    btn,
    cell,
    chooser,
    combo,
    dialog,
    edit,
    form,
    label,
    line,
    month,
    page,
    spin,
    stack,
    table,
    warn,
)


def percent(weight):
    return f"{Decimal(weight.numerator) * 100 / weight.denominator:f}%"


def weight_fields(initial=""):
    monthly, quarterly = edit(), edit()
    syncing = False

    def sync(value, target):
        nonlocal syncing
        if syncing:
            return
        try:
            other = percent(1 - percentage(value)).removesuffix("%")
        except ValueError:
            other = ""
        syncing = True
        try:
            target.setText(other)
        finally:
            syncing = False

    monthly.textChanged.connect(lambda value: sync(value, quarterly))
    quarterly.textChanged.connect(lambda value: sync(value, monthly))
    monthly.setText(initial)
    return monthly, quarterly


class Payroll(QWidget):
    month_saved = Signal(str)

    def __init__(self, app):
        super().__init__()
        self.app = app
        self.rules = []
        self.inputs = []
        self.tabs = QTabWidget()
        self.tabs.addTab(self.settings(), "公式配置")
        self.tabs.addTab(self.preview(), "核算预览")
        layout = QVBoxLayout(self)
        layout.addWidget(label("薪酬核算", "title"))
        layout.addWidget(self.tabs, 1)
        self.load()
        self.tabs.currentChanged.connect(self.refresh_months)

    def settings(self):
        self.pay_month = month(compact=True)
        self.pay_month.dateChanged.connect(self.select_config)
        self.days = edit()
        self.monthly, self.quarter = weight_fields()
        for field in (self.days, self.monthly, self.quarter):
            field.setFixedWidth(96)
        self.formulas = {}
        rows = [
            ("薪酬月份", box(self.pay_month, None)),
            ("月计薪天数", box(self.days, "天", None)),
        ]
        for col, title in TITLES.items():
            field = edit()
            field.setMaxLength(160)
            precision = combo(["取整", "1 位小数", "2 位小数", "3 位小数", "4 位小数"])
            precision.setFixedWidth(128)
            self.formulas[col] = (field, precision)
            rows.append((col + "  " + title, box((field, 1), precision)))
        self.grid = table(
            ["中心", "部门", "月度权重", "季度权重", "操作"], [0, 0, 104, 104, 130]
        )
        self.grid.setMinimumHeight(222)
        self.grid.cellDoubleClicked.connect(lambda row, _: self.change(row))
        self.state = label("", "note")
        self.fields = [
            self.days,
            self.monthly,
            self.quarter,
            *[v for pair in self.formulas.values() for v in pair],
        ]
        for field in self.fields:
            signal = (
                field.textChanged
                if hasattr(field, "textChanged")
                else field.currentIndexChanged
            )
            signal.connect(self.changed)
        self.add_org = btn("新增组织", self.change, glyph="plus")
        content = stack(
            form(rows),
            label(
                "M 基础岗位工资　P 月度绩效结果　Q 季度绩效结果　U 多退少补",
                "note",
                True,
            ),
            label(
                "支持 +、−、×、÷ 和括号，可引用上方已核算的列。折算系数 = 工作天数 ÷ 计薪天数，在职员工按 1 计算。",
                "note",
                True,
            ),
            line(),
            box(
                label("绩效权重", "heading"),
                None,
                self.add_org,
            ),
            box(
                "默认月度权重",
                self.monthly,
                "%",
                16,
                "季度权重",
                self.quarter,
                "%",
                None,
            ),
            label(
                "按中心和部门同时匹配。未单独配置的组织使用默认权重。修改任一权重，另一项自动补足至 100%。",
                "note",
                True,
            ),
            (self.grid, 1),
            margins=(2, 14, 6, 10),
        )
        content.setStyleSheet("""
            QLineEdit:disabled, QComboBox:disabled, QPushButton:disabled {
                background: #f3f5f9; color: #738198; border-color: #dce2eb;
            }
            QPushButton#link:disabled { background: transparent; color: #8996aa; }
        """)
        self.action = btn("编辑", self.toggle_edit, "primary")
        self.last_saved = label("", "note")
        return page(content, self.last_saved, self.state, None, self.action)

    def show_saved_time(self, cfg):
        self.last_saved.setText(f"最后保存时间：{cfg.get('saved_at') or '暂无记录'}")

    def set_editing(self, enabled):
        self.editing = enabled
        self.pay_month.setEnabled(enabled)
        self.action.setText("保存" if enabled else "编辑")
        for field in self.fields:
            field.setEnabled(enabled)
        self.add_org.setEnabled(enabled)
        # Keep the table scrollable when its rows are locked.
        self.grid.setStyleSheet(
            ""
            if enabled
            else "QTableWidget::item { background: #f3f5f9; color: #738198; }"
        )
        for row in range(self.grid.rowCount()):
            self.grid.cellWidget(row, 4).setEnabled(enabled)

    def toggle_edit(self):
        if self.editing:
            self.save()
        else:
            self.state.clear()
            self.set_editing(True)

    def changed(self):
        self.state.setText("配置尚未保存")

    def load(self):
        stored = self.app.db.get("payroll", DEFAULT)
        if "months" in stored:
            self.months = stored["months"]
            cfg = self.months[stored["latest"]]
        else:
            # Earlier releases kept a single configuration, sometimes without a month.
            cfg = stored
            self.months = {cfg["month"]: cfg} if cfg.get("month") else {}
        saved_month = QDate.fromString(cfg.get("month", ""), "yyyy-MM")
        with QSignalBlocker(self.pay_month):
            self.pay_month.setDate(
                saved_month if saved_month.isValid() else QDate.currentDate()
            )
        self.fill_config(cfg)
        self.set_editing(False)
        self.refresh_months()

    def select_config(self, date):
        cfg = self.months.get(date.toString("yyyy-MM"))
        if cfg:
            self.fill_config(cfg)
            self.set_editing(True)
        else:
            self.show_saved_time({})
            self.changed()

    def fill_config(self, cfg):
        self.days.setText(cfg["days"])
        self.monthly.setText(cfg["monthly"])
        self.rules = deepcopy(cfg["exceptions"])
        for col, (field, precision) in self.formulas.items():
            text, digits = cfg["formulas"][col]
            field.setText(text)
            precision.setCurrentIndex(digits)
        self.refresh()
        self.show_saved_time(cfg)
        self.state.clear()

    def config(self):
        return {
            "month": self.pay_month.date().toString("yyyy-MM"),
            "days": self.days.text().strip(),
            "monthly": self.monthly.text().strip(),
            "exceptions": self.rules,
            "formulas": {
                col: [field.text().strip(), precision.currentIndex()]
                for col, (field, precision) in self.formulas.items()
            },
        }

    def save(self):
        try:
            cfg = self.config()
            Plan(cfg)
            cfg["saved_at"] = QDateTime.currentDateTime().toString(
                "yyyy-MM-dd HH:mm:ss"
            )
            key = cfg["month"]
            months = {**self.months, key: deepcopy(cfg)}
            self.app.db.put("payroll", {"latest": key, "months": months})
            self.months = months
            self.refresh_months(preferred=key)
            self.month_saved.emit(key)
            if self.preview_month.currentData() == key:
                self.results.setRowCount(0)
                if self.inputs:
                    self.summary.setText("配置已保存，请重新核算")
            self.show_saved_time(cfg)
            self.set_editing(False)
            self.state.clear()
        except ValueError as e:
            warn(self, e)

    def refresh(self):
        self.grid.setRowCount(len(self.rules))
        for i, (center, dept, value) in enumerate(self.rules):
            weight = percentage(value)
            for j, v in enumerate([center, dept, percent(weight), percent(1 - weight)]):
                cell(self.grid, i, j, v)
            self.grid.setCellWidget(
                i,
                4,
                box(
                    btn("编辑", lambda n=i: self.change(n), "link"),
                    btn("删除", lambda n=i: self.remove(n), "link"),
                    gap=2,
                ),
            )

    def remove(self, row):
        if not self.editing:
            return
        self.rules.pop(row)
        self.refresh()
        self.changed()

    def change(self, row=None):
        if not self.editing:
            return
        values = self.rules[row] if row is not None else ["", "", "50"]
        center, dept = map(edit, values[:2])
        weight, quarter = weight_fields(values[2])

        def apply():
            a, b, w = [v.text().strip() for v in (center, dept, weight)]
            percentage(w)
            if (
                not a
                or not b
                or any(
                    org(a, b) == org(x, y)
                    for i, (x, y, _) in enumerate(self.rules)
                    if i != row
                )
            ):
                raise ValueError("中心、部门必须填写且组合不能重复")
            if row is None:
                self.rules.append([a, b, w])
            else:
                self.rules[row] = [a, b, w]

        if dialog(
            self,
            "组织绩效权重",
            form(
                [
                    ("中心", center),
                    ("部门", dept),
                    ("月度权重", box((weight, 1), "%")),
                    ("季度权重", box((quarter, 1), "%")),
                ]
            ),
            ok="确定",
            validate=apply,
        ):
            self.refresh()
            self.changed()

    def refresh_months(self, tab=1, *, preferred=None):
        if tab != 1:
            return
        if self.preview_month.refresh(self.months, preferred):
            self.clear_rows()
        available = bool(self.preview_month.count())
        for widget in self.preview_actions:
            widget.setEnabled(available)
        self.month_hint.setText(
            "" if available else "请先在「公式配置」保存今年的薪酬月份"
        )

    def preview_config(self):
        key = self.preview_month.currentData()
        if not key or not key.startswith(f"{QDate.currentDate().year()}-"):
            raise ValueError("请选择今年已保存公式的薪酬月份")
        return self.months[key]

    def preview(self):
        self.preview_month = SavedMonthPicker()
        self.preview_month.currentIndexChanged.connect(self.clear_rows)
        self.month_hint = label("", "note")
        self.preview_actions = (
            btn("读取工资表", self.read),
            btn("单人试算", self.trial),
            btn("重新核算", self.compute, "primary"),
        )
        self.file = edit(hint="选择含员工明细的工资表（.xlsx）")
        self.password = edit(str(QDate.currentDate().year()), "打开密码", secret=True)
        self.password.setMaximumWidth(132)
        self.start = spin(5, 1)
        self.start.setMaximumWidth(90)
        self.results = table(
            [
                "工号",
                "姓名",
                "中心",
                "部门",
                "月 / 季权重",
                "R 基础工资",
                "S 绩效工资",
                "T 工资总额",
                "U 多退少补",
                "V 应发工资",
                "核算状态",
            ],
            [108, 100, 160, 150, 132, 125, 125, 125, 125, 130, 250],
        )
        self.file.textChanged.connect(self.clear_rows)
        self.start.valueChanged.connect(self.clear_rows)
        self.results.cellDoubleClicked.connect(lambda row, _: self.trial(row))
        self.summary = label("", "note", True)
        return stack(
            form(
                [
                    ("薪酬月份", box(self.preview_month, self.month_hint, None)),
                    (
                        "工资表",
                        box(
                            (self.file, 1),
                            self.password,
                            chooser(self.file, workspace=self.app.workspace),
                        ),
                    ),
                    (
                        "明细起始行",
                        box(
                            self.start,
                            self.preview_actions[0],
                            None,
                            *self.preview_actions[1:],
                        ),
                    ),
                ]
            ),
            label(
                "按所选月份已保存的公式试算，不修改原表。AA 列填是否离职，离职员工可在 AB 列填实际工作天数，或双击明细补录。",
                "note",
                True,
            ),
            (self.results, 1),
            self.summary,
            margins=(2, 15, 4, 12),
        )

    def clear_rows(self):
        self.inputs = []
        self.results.setRowCount(0)
        self.summary.setText("")

    def read(self):
        self.clear_rows()
        try:
            rows = employees(self.file.text(), self.password.text(), self.start.value())
        except Exception as e:  # noqa: BLE001 - report invalid workbook formats
            warn(self, e)
            return
        self.inputs = rows
        self.compute()

    def trial(self, row=None):
        vals = (
            self.inputs[row]
            if row is not None
            else ("试算", "", "", "", "", "", "", "", False, "")
        )
        fields = [edit("" if v is None else str(v)) for v in vals[:8]]
        for field in fields[:2]:
            field.setReadOnly(True)
        leaving = QCheckBox("当月离职")
        leaving.setChecked(vals[8])
        days = edit("" if vals[9] is None else str(vals[9]), "实际工作天数")
        days.setEnabled(leaving.isChecked())
        leaving.toggled.connect(days.setEnabled)
        body = form(
            list(
                zip(
                    [
                        "工号",
                        "姓名",
                        "中心",
                        "部门",
                        "M 基础岗位工资",
                        "P 月度绩效结果",
                        "Q 季度绩效结果",
                        "U 多退少补",
                    ],
                    fields,
                )
            )
            + [("工作天数", box(leaving, days))]
        )

        def apply():
            data = tuple(v.text().strip() for v in fields) + (
                leaving.isChecked(),
                days.text().strip(),
            )
            weight, result = Plan(self.preview_config()).calculate(*data[2:])
            if row is None:
                from PySide6.QtWidgets import QMessageBox

                details = [
                    f"月度 / 季度权重　{percent(weight)} / {percent(1 - weight)}"
                ]
                details.extend(
                    f"{key}  {TITLES[key]}　{amount:,f}"
                    for key, amount in result.items()
                )
                QMessageBox.information(self, "单人试算结果", "\n".join(details))
            else:
                self.inputs[row] = data

        if (
            dialog(
                self,
                "单人试算" if row is None else "调整试算数据",
                body,
                ok="试算",
                validate=apply,
            )
            and row is not None
        ):
            self.compute()
            self.results.selectRow(row)

    def compute(self):
        self.results.setRowCount(0)
        self.summary.setText("")
        try:
            cfg = self.preview_config()
            plan = Plan(cfg)
        except ValueError as e:
            warn(self, e)
            return
        if not self.inputs:
            self.summary.setText("请先读取工资表，或点击「单人试算」")
            return
        total = Decimal(0)
        errors = 0
        self.results.setRowCount(len(self.inputs))
        for i, data in enumerate(self.inputs):
            for j, v in enumerate(data[:4]):
                cell(self.results, i, j, v if v is not None else "")
            try:
                monthly, amounts = plan.calculate(*data[2:])
                cell(self.results, i, 4, f"{percent(monthly)} / {percent(1 - monthly)}")
                for j, col in enumerate("RSTUV", 5):
                    val = amounts[col] if col != "U" else Decimal(str(data[7] or 0))
                    cell(self.results, i, j, f"{val:,f}")
                total += amounts["V"]
                cell(self.results, i, 10, "已折算" if data[8] else "已核算")
            except ValueError as e:
                errors += 1
                cell(self.results, i, 10, str(e), color="#c63b24")
        self.summary.setText(
            self.preview_month.currentText()
            + " · "
            + f"{len(self.inputs)} 条明细 · "
            + (
                f"{errors} 条需修正，请查看核算状态"
                if errors
                else f"应发合计 {total:,.{max(2, cfg['formulas']['V'][1])}f} 元"
            )
        )
