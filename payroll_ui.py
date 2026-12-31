from copy import deepcopy
from decimal import Decimal
from pathlib import Path

from PySide6.QtCore import QDate, QDateTime, QSignalBlocker, Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDateEdit,
    QFileDialog,
    QPlainTextEdit,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from payroll import (
    DEFAULT,
    HEAD,
    STAFF,
    TITLES,
    Plan,
    display,
    import_staff,
    next_result,
    number,
    percentage,
    read_rows,
    rounded,
    save_result,
    staff_template,
    upgrade,
    validate_staff,
    weights,
)
from payroll_grid import PayrollGrid, ScoreEditor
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
from workbooks import source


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
    result_changed = Signal(str)

    def __init__(self, app):
        super().__init__()
        self.app = app
        self.result_passwords = {}
        self.snapshot = None
        self.inputs = []
        self.headers = HEAD
        self.pages = QStackedWidget()
        self.pages.addWidget(self.preview())
        self.pages.addWidget(self.settings())
        self.title = label("薪酬核算", "title")
        layout = QVBoxLayout(self)
        layout.addWidget(self.title)
        layout.addWidget(line())
        layout.addWidget(self.pages, 1)
        self.load()

    def open_settings(self):
        self.load(self.preview_month.currentData())
        self.title.setText("薪酬核算 · 高级配置")
        self.pages.setCurrentIndex(1)

    def close_settings(self):
        self.refresh_months()
        self.title.setText("薪酬核算")
        self.pages.setCurrentIndex(0)

    def settings(self):
        self.pay_month = month(compact=True)
        self.pay_month.dateChanged.connect(self.select_config)
        self.days = edit()
        self.days.setFixedWidth(96)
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
            ["方案", "月度权重", "季度权重", "适用组织", "操作"], [90, 100, 100, 0, 130]
        )
        self.grid.setMinimumHeight(155)
        self.grid.horizontalHeader().setMinimumSectionSize(92)
        self.grid.horizontalHeader().sectionResized.connect(self.resize_plans)
        self.grid.setWordWrap(True)
        self.staff_grid = table(
            [*STAFF, "操作"],
            [120, 100, 150, 150, 120, 128, 120, 140, 140, 165, 165, 130],
        )
        self.staff_grid.setMinimumHeight(225)
        self.staff_grid.cellDoubleClicked.connect(lambda i, _: self.edit_person(i))
        self.import_btn = btn("导入 Excel", self.import_people)
        self.add_person = btn("新增人员", self.edit_person, glyph="plus")
        self.grid.cellDoubleClicked.connect(lambda row, _: self.change(row))
        self.state = label("", "note")
        self.fields = [
            self.days,
            *[v for pair in self.formulas.values() for v in pair],
        ]
        for field in self.fields:
            signal = (
                field.textChanged
                if hasattr(field, "textChanged")
                else field.currentIndexChanged
            )
            signal.connect(self.changed)
        self.add_org = btn("新增方案", self.change, glyph="plus")
        content = stack(
            form(rows),
            label(
                "M 基础工资标准　N 绩效工资标准　P 行为考核分数　Q 业绩考核分数　底稿调整额取自 U 列，空白按 0 计",
                "note",
                True,
            ),
            label(
                "P、Q 按百分制输入，公式中 100 分按 1 计算。折算系数 = 工作天数 ÷ 计薪天数，在职员工按 1 计算。",
                "note",
                True,
            ),
            line(),
            box(
                label("绩效权重", "heading"),
                None,
                self.add_org,
            ),
            label(
                "按中心和部门匹配，未指定的组织使用方案1。修改任一权重，另一项自动补足至 100%。",
                "note",
                True,
            ),
            self.grid,
            line(),
            box(
                label("特殊考核人员", "heading"),
                None,
                btn("导出模板", self.export_template),
                self.import_btn,
                self.add_person,
            ),
            label(
                "名单跨月共用，按工号更新。免考周期含起止月份，例如 2027.1-2027.3。行为对应 P 列，业绩对应 Q 列。",
                "note",
                True,
            ),
            (self.staff_grid, 1),
            margins=(2, 14, 6, 10),
        )
        content.setStyleSheet("""
            QLineEdit:disabled, QComboBox:disabled, QPushButton:disabled {
                background: #f3f5f9; color: #738198; border-color: #dce2eb;
            }
            QPushButton#link:disabled { background: transparent; color: #8996aa; }
        """)
        self.close_config = btn("关闭", self.close_settings)
        self.cancel_edit = btn("取消", lambda: self.load(self.edit_key))
        self.action = btn("编辑", self.toggle_edit, "primary")
        self.last_saved = label("", "note")
        return page(
            content,
            self.last_saved,
            self.state,
            None,
            self.close_config,
            self.cancel_edit,
            self.action,
        )

    def show_saved_time(self, cfg):
        self.last_saved.setText(f"最后保存时间：{cfg.get('saved_at') or '暂无记录'}")

    def set_editing(self, enabled):
        self.editing = enabled
        self.close_config.setVisible(not enabled)
        self.cancel_edit.setVisible(enabled)
        self.pay_month.setEnabled(enabled)
        self.action.setText("保存" if enabled else "编辑")
        for field in self.fields:
            field.setEnabled(enabled)
        for button in (self.add_org, self.import_btn, self.add_person):
            button.setEnabled(enabled)
        for grid in (self.grid, self.staff_grid):
            grid.setStyleSheet(
                ""
                if enabled
                else "QTableWidget::item { background: #f3f5f9; color: #738198; }"
            )
            for row in range(grid.rowCount()):
                grid.cellWidget(row, grid.columnCount() - 1).setEnabled(enabled)

    def toggle_edit(self):
        if self.editing:
            self.save()
        else:
            self.edit_key = self.pay_month.date().toString("yyyy-MM")
            self.state.clear()
            self.set_editing(True)

    def changed(self):
        self.state.setText("配置尚未保存")

    def load(self, key=None):
        stored = self.app.db.get("payroll", DEFAULT)
        if "months" in stored:
            self.months = stored["months"]
            cfg = self.months[key if key in self.months else stored["latest"]]
        else:
            # Earlier releases kept a single configuration, sometimes without a month.
            cfg = stored
            self.months = {cfg["month"]: cfg} if cfg.get("month") else {}
        self.staff = stored.get("staff", {})
        self.refresh_staff()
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
        cfg = upgrade(cfg)
        self.plans = cfg["plans"]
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
            "plans": self.plans,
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
            self.app.db.put(
                "payroll", {"latest": key, "months": months, "staff": self.staff}
            )
            self.months = months
            self.refresh_months(preferred=key)
            self.month_saved.emit(key)
            if self.preview_month.currentData() == key:
                self.results.setRowCount(0)
                self.confirm_button.setEnabled(False)
                if self.inputs:
                    self.summary.setText("配置已保存，请重新核算")
            self.show_saved_time(cfg)
            self.set_editing(False)
            self.state.clear()
        except ValueError as e:
            warn(self, e)

    def refresh(self):
        self.grid.setRowCount(0)
        self.grid.setRowCount(len(self.plans))
        for i, (value, orgs) in enumerate(self.plans):
            groups = {}
            for center, dept in orgs:
                groups.setdefault(center, []).append(dept)
            scope = "\n".join(c + "：" + "、".join(ds) for c, ds in groups.items())
            weight = percentage(value)
            for j, v in enumerate(
                [f"方案{i + 1}", percent(weight), percent(1 - weight), scope or "默认"]
            ):
                cell(self.grid, i, j, v)
            actions = [btn("编辑", lambda n=i: self.change(n), "link")]
            if i:
                actions.append(btn("删除", lambda n=i: self.remove(n), "link"))
            self.grid.setCellWidget(i, 4, box(*actions, gap=2))
        self.resize_plans()

    def resize_plans(self):
        for i in range(self.grid.rowCount()):
            self.grid.resizeRowToContents(i)
            self.grid.setRowHeight(i, max(43, self.grid.rowHeight(i)))

    def remove(self, row):
        if self.editing and row:
            self.plans.pop(row)
            self.refresh()
            self.changed()

    def change(self, row=None):
        if not self.editing:
            return
        value, orgs = self.plans[row] if row is not None else ("50", [])
        weight, quarter = weight_fields(value)
        fields = [
            ("月度权重", box((weight, 1), "%")),
            ("季度权重", box((quarter, 1), "%")),
        ]
        if row != 0:
            scope = QPlainTextEdit()
            scope.setPlaceholderText("每行一个中心，例如\n销售中心：销售一部、销售二部")
            scope.setPlainText("\n".join("：".join(pair) for pair in orgs))
            fields.append(("适用组织", scope))
        else:
            fields.append(("适用组织", label("默认，适用于其他方案未指定的组织")))

        def apply():
            w = weight.text().strip()
            percentage(w)
            pairs = []
            if row != 0:
                for entry in scope.toPlainText().splitlines():
                    if not entry.strip():
                        continue
                    center, sep, depts = entry.replace(":", "：").partition("：")
                    if not sep:
                        raise ValueError("请按「中心：部门、部门」填写")
                    pairs.extend(
                        [
                            [center.strip(), d.strip()]
                            for d in depts.replace(",", "、")
                            .replace("，", "、")
                            .split("、")
                        ]
                    )
            plans = self.plans.copy()
            if row is None:
                plans.append([w, pairs])
            else:
                plans[row] = [w, pairs]
            weights(plans)
            self.plans = plans

        if dialog(
            self,
            "新增方案" if row is None else f"编辑方案{row + 1}",
            form(fields),
            ok="确定",
            validate=apply,
        ):
            self.refresh()
            self.changed()

    def refresh_staff(self):
        self.staff_grid.setRowCount(0)
        self.staff_grid.setRowCount(len(self.staff))
        for i, record in enumerate(self.staff.values()):
            for j, value in enumerate(record):
                cell(self.staff_grid, i, j, value)
            self.staff_grid.setCellWidget(
                i,
                len(STAFF),
                box(
                    btn("编辑", lambda n=i: self.edit_person(n), "link"),
                    btn("删除", lambda n=i: self.delete_person(n), "link"),
                    gap=2,
                ),
            )

    def delete_person(self, i):
        if not self.editing:
            return
        code = self.staff_grid.item(i, 0).text()
        del self.staff[code]
        self.refresh_staff()
        self.changed()

    def edit_person(self, i=None):
        if not self.editing:
            return
        code = self.staff_grid.item(i, 0).text() if i is not None else None
        old = self.staff.get(code, [""] * len(STAFF))
        fields = []
        for j, v in enumerate(old):
            if j in (7, 8):
                field = combo(["是", "否"])
                field.setCurrentText(v or "是")
            else:
                field = edit(v, "2027.1-2027.3" if j > 8 else "")
            fields.append(field)

        def apply():
            record = [
                f.currentText() if j in (7, 8) else f.text().strip()
                for j, f in enumerate(fields)
            ]
            validate_staff(record)
            if record[0] != code and record[0] in self.staff:
                raise ValueError("员工编号重复")
            if code and record[0] != code:
                del self.staff[code]
            self.staff[record[0]] = record

        if dialog(
            self,
            "特殊考核人员",
            form(list(zip(STAFF, fields))),
            ok="确定",
            validate=apply,
        ):
            self.refresh_staff()
            self.changed()

    def export_template(self):
        path, _ = QFileDialog.getSaveFileName(
            self,
            "导出特殊考核人员模板",
            str(Path(self.app.workspace.text()) / "特殊考核人员模板.xlsx"),
            "Excel (*.xlsx)",
        )
        if path:
            try:
                Path(path).write_bytes(staff_template())
            except OSError as exc:
                warn(self, exc)

    def import_people(self):
        if not self.editing:
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "导入特殊考核人员", self.app.workspace.text(), "Excel (*.xlsx)"
        )
        if path:
            try:
                records = import_staff(Path(path).read_bytes())
                self.staff.update(records)
                self.refresh_staff()
                self.state.setText(f"已导入 {len(records)} 人，尚未保存")
            except Exception as e:  # noqa: BLE001
                warn(self, e)

    def refresh_months(self, *, preferred=None):
        if self.preview_month.refresh(self.months, preferred):
            self.clear_rows()
        available = bool(self.preview_month.count())
        for widget in self.preview_actions:
            widget.setEnabled(available)
        self.month_hint.setText(
            "" if available else "请先在「高级配置」保存今年的薪酬月份"
        )

    def preview_config(self):
        key = self.preview_month.currentData()
        if not key or not key.startswith(f"{QDate.currentDate().year()}-"):
            raise ValueError("请选择今年已保存公式的薪酬月份")
        return self.months[key]

    def preview(self):
        self.advanced_button = btn("高级配置  ›", self.open_settings, "link")
        self.preview_month = SavedMonthPicker()
        self.preview_month.currentIndexChanged.connect(self.clear_rows)
        self.month_hint = label("", "note")
        self.preview_actions = (
            btn("读取底稿", self.read),
            btn("单人试算", self.trial),
            btn("重新核算", self.compute, "primary"),
        )
        self.file = edit(hint="选择含员工明细的底稿（.xlsx）")
        self.password = edit(str(QDate.currentDate().year()), "打开密码", secret=True)
        self.password.setMaximumWidth(132)
        self.start = spin(5, 1)
        self.start.setMaximumWidth(90)
        self.sheet = PayrollGrid(HEAD)
        self.results = self.sheet.right
        self.results.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.results.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed
        )
        for j in (15, 16):
            editor = ScoreEditor(self.results)
            editor.committed.connect(self.apply_edit)
            self.results.setItemDelegateForColumn(j, editor)
        self.results.itemChanged.connect(self.edit_value)
        self.file.textChanged.connect(self.clear_rows)
        self.start.valueChanged.connect(self.clear_rows)

        self.confirm_button = btn("确认", self.confirm_result, "primary")
        self.confirm_button.setEnabled(False)
        self.summary = label("", "note", True)
        return stack(
            form(
                [
                    (
                        "薪酬月份",
                        box(
                            self.preview_month,
                            self.advanced_button,
                            self.month_hint,
                            None,
                        ),
                    ),
                    (
                        "核算底稿",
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
            box(
                (
                    label(
                        "点击表头筛选。双击 P、Q 修改分数，W 填备注，AA 选「是」填写离职信息。确认保存全部明细。",
                        "note",
                        True,
                    ),
                    1,
                ),
                btn("清除筛选", self.sheet.clear_filters, "link"),
                btn("显示列", self.sheet.columns),
            ),
            (self.sheet, 1),
            box((self.summary, 1), self.confirm_button),
            margins=(2, 15, 4, 12),
        )

    def result_key(self, month):
        workspace = self.app.workspace.text().strip()
        root = str(Path(workspace).expanduser().resolve()) if workspace else ""
        return f"payroll_result:{month}:{root}"

    def clear_rows(self):
        self.confirm_button.setEnabled(False)
        self.snapshot = None
        self.inputs = []
        self.headers = HEAD
        self.results.setRowCount(0)
        self.sheet.reset(HEAD)
        self.summary.setText("")

    def read(self):
        self.clear_rows()
        try:
            self.preview_config()
            data = source(self.file.text(), self.password.text())
            rows, positions, self.headers, groups = read_rows(data, self.start.value())
            self.snapshot = data, positions
            self.sheet.reset(self.headers, groups)
        except Exception as e:  # noqa: BLE001 - report invalid workbook formats
            warn(self, e)
            return
        self.inputs = rows
        self.compute()

    def trial(self):
        from PySide6.QtWidgets import QMessageBox

        titles = [
            "中心",
            "部门",
            "M 基础工资标准",
            "N 绩效工资标准",
            "P 行为考核分数",
            "Q 业绩考核分数",
            "U 多退少补",
        ]
        fields = [edit() for _ in titles]
        leaving = QCheckBox("当月离职")
        days = edit(hint="实际工作天数")
        days.setEnabled(False)
        leaving.toggled.connect(days.setEnabled)

        def apply():
            data = [field.text().strip() for field in fields]
            weight, result = Plan(self.preview_config()).calculate(
                *data, leaving.isChecked(), days.text()
            )
            details = [f"月度 / 季度权重　{percent(weight)} / {percent(1 - weight)}"]
            details.extend(f"{k}  {TITLES[k]}　{v:,f}" for k, v in result.items())
            QMessageBox.information(self, "单人试算结果", "\n".join(details))

        dialog(
            self,
            "单人试算",
            form([*zip(titles, fields), ("工作天数", box(leaving, days))]),
            ok="试算",
            validate=apply,
        )

    def leave(self, i, index):
        employee = self.inputs[i]
        selector = self.results.cellWidget(i, 26)
        if index:
            first = self.preview_month.date()
            last = first.addDays(first.daysInMonth() - 1)
            date = QDateEdit()
            date.setDisplayFormat("yyyy-MM-dd")
            date.setCalendarPopup(True)
            date.setDateRange(first, last)
            date.setDate(
                QDate.fromString(employee.leave_date, "yyyy-MM-dd")
                if employee.leave_date
                else last
            )
            days = edit(employee.days, "实际工作天数")

            def apply():
                if not 0 <= number(days.text(), "工作天数") <= first.daysInMonth():
                    raise ValueError("工作天数须在当月天数范围内")

                employee.leave_date = date.date().toString("yyyy-MM-dd")
                employee.days = days.text().strip()

            if not dialog(
                self,
                "当月离职 · " + display(employee.values[2]),
                form([("离职日期", date), ("工作天数", days)]),
                ok="确定",
                validate=apply,
            ):
                selector.setCurrentIndex(int(bool(employee.leave_date)))
                return
        else:
            employee.leave_date = employee.days = ""
        employee.values[26] = "是" if index else "否"
        selector.setToolTip(
            f"{employee.leave_date} · {employee.days} 天" if index else ""
        )
        self.calculate_row(i)
        self.sheet.row_changed(i)
        self.summarize()

    def edit_value(self, item):
        i, j = item.row(), item.column()
        if j not in (15, 16, 22):
            return
        self.apply_edit(i, j, item.text() if j == 22 else item.text().strip())

    def apply_edit(self, i, j, text):
        self.inputs[i].edit(j, text)
        self.calculate_row(i)
        self.sheet.row_changed(i)
        self.summarize()

    def compute(self):
        self.confirm_button.setEnabled(False)
        self.results.setRowCount(0)
        self.summary.clear()
        try:
            self.plan = Plan(self.preview_config())
        except ValueError as e:
            warn(self, e)
            return
        if not self.inputs:
            self.summary.setText("请先读取底稿，或点击「单人试算」")
            return
        self.calculated = [None] * len(self.inputs)
        self.issues = set()
        self.results.setRowCount(len(self.inputs))
        with QSignalBlocker(self.results):
            for i, employee in enumerate(self.inputs):
                for j in range(15):
                    item = cell(self.results, i, j, display(employee.values[j]))
                    item.setTextAlignment(Qt.AlignCenter)
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                selector = combo(["否", "是"])
                selector.setEditable(True)
                selector.lineEdit().setReadOnly(True)
                selector.lineEdit().setAlignment(Qt.AlignCenter)
                selector.setCurrentIndex(int(bool(employee.leave_date)))
                selector.activated.connect(lambda index, row=i: self.leave(row, index))
                self.results.setCellWidget(i, 26, selector)
                self.calculate_row(i)
        self.sheet.fit()
        self.summarize()

    def calculate_row(self, i):
        employee = self.inputs[i]
        v = employee.values
        self.calculated[i] = None
        self.issues.discard(i)
        for j in range(17, 22):
            v[j] = None
        try:
            issues = employee.assess(
                self.staff.get(display(v[1])),
                self.preview_month.currentData(),
                self.headers,
            )
            _, amounts = employee.compute(self.plan)
            for j, k in zip(range(17, 22), "RSTUV"):
                v[j] = amounts[k]
            self.calculated[i] = amounts
            if issues:
                self.issues.add(i)
            status = "；".join(issues) or (
                f"已折算 · {employee.leave_date} · {employee.days} 天"
                if employee.leave_date
                else "已核算"
            )
        except ValueError as e:
            status = str(e)
            self.issues.add(i)
        with QSignalBlocker(self.results):
            for j in range(15, 26):
                editable = j in (15, 16, 22)
                value = v[j]
                text = (
                    f"{value:,f}"
                    if isinstance(value, Decimal)
                    else (str(value) if j == 22 else display(value))
                )
                if j in (15, 16) and text:
                    try:
                        text = f"{rounded(number(value, '分数'), 2):.2f}"
                    except ValueError:
                        pass
                item = self.results.item(i, j)
                if item is None:
                    item = cell(
                        self.results, i, j, text, color="#125bc8" if editable else None
                    )
                    item.setTextAlignment(Qt.AlignCenter)
                    if not editable:
                        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                else:
                    item.setText(text)
                    item.setToolTip(text)
                if j in (15, 16):
                    item.setData(Qt.UserRole, display(value))
            if employee.defaults:
                status += (
                    " · "
                    + "、".join(
                        "行为" if j == 15 else "业绩" for j in sorted(employee.defaults)
                    )
                    + "免考，已补 100 分"
                )
            item = cell(
                self.results,
                i,
                27,
                status,
                color="#c63b24"
                if i in self.issues
                else ("#087655" if employee.defaults else None),
            )
            item.setTextAlignment(Qt.AlignCenter)
            item.setFlags(item.flags() & ~Qt.ItemIsEditable)

    def summarize(self):
        if self.issues:
            text = f"{len(self.issues)} 条需修正，首条工号 {display(self.inputs[min(self.issues)].values[1])} · {self.results.item(min(self.issues), 27).text()}"
        else:
            total = sum(a["V"] for a in self.calculated)
            places = max(2, self.preview_config()["formulas"]["V"][1])
            text = f"应发合计 {total:,.{places}f} 元"
        filled = sum(bool(e.defaults) for e in self.inputs)
        if filled:
            text += f" · {filled} 人免考已补分"
        self.summary.setText(
            f"{self.preview_month.currentText()} · {len(self.inputs)} 条明细 · {text}"
        )
        self.confirm_button.setEnabled(self.snapshot is not None and not self.issues)

    def confirm_result(self):
        if not self.confirm_button.isEnabled():
            return
        try:
            self.preview_config()
            key = self.preview_month.currentData()
            record_key = self.result_key(key)
            src = Path(self.file.text()).resolve()
            workspace = self.app.workspace.text().strip()
            folder = Path(workspace).expanduser().resolve() if workspace else src.parent
            if not folder.is_dir():
                raise ValueError("工作空间不存在，请重新选择")
            target, version = next_result(
                folder,
                self.preview_month.date().toString("yyyyMM"),
                self.app.db.get(record_key),
            )
            if target.is_symlink() or target in (
                src,
                Path(self.app.split.tmpl.text()).resolve(),
                Path(self.app.mail.contact_file.text()).resolve(),
            ):
                raise ValueError(
                    "结果文件与原表、模板或收件人配置冲突，请更换工作空间或文件名"
                )
            password = self.password.text()
            record = save_result(
                str(src),
                password,
                self.start.value(),
                self.snapshot,
                self.inputs,
                self.calculated,
                target,
            )
            record["version"] = version
            self.app.db.put(record_key, record)
            self.result_passwords[record_key] = password
            self.result_changed.emit(key)
            self.confirm_button.setEnabled(False)
            self.summary.setText(self.summary.text() + f" · 已保存 {target.name}")
            self.summary.setToolTip(str(target))
        except Exception as exc:  # noqa: BLE001 - report workbook and filesystem errors
            warn(self, exc)
