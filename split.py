from pathlib import Path

from PySide6.QtCore import QDate, QPoint, Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QInputDialog,
    QLineEdit,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

import workbooks as wb
from rule_ui import Rules
from widgets import (
    GREEN,
    SavedMonthPicker,
    box,
    btn,
    cell,
    checked,
    chooser,
    combo,
    edit,
    form,
    icon,
    label,
    line,
    page,
    select_all,
    spin,
    stack,
    table,
    warn,
)


class SplitMethodPicker(QComboBox):
    def __init__(self):
        super().__init__()
        self.addItem("按中心和部门")
        self.setMaximumWidth(516)
        self.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        # Use a scrolling list below the field instead of aligning the active item over it.
        self.setStyleSheet("QComboBox { combobox-popup: 0; }")

    def showPopup(self):
        bottom = self.mapToGlobal(QPoint(0, self.height())).y()
        space = self.screen().availableGeometry().bottom() - bottom - 4
        row_height = max(self.view().sizeHintForRow(0), self.fontMetrics().height())
        self.setMaxVisibleItems(max(1, min(8, space // row_height)))
        super().showPopup()


class Split(QWidget):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.groups = []
        self.snapshot = None
        head = label("薪酬拆表", "title")
        self.date = SavedMonthPicker()
        self.month_hint = label("", "note")
        self.preview_button = btn("预览拆分", self.preview)
        self.open_button = btn(
            "打开输出目录", lambda: self.dest.open_selected(), "", "folder-open"
        )
        self.auto_result = None
        self.src = edit(hint="暂无核算结果，可手动选择工资表")
        self.pw = edit(str(QDate.currentDate().year()), hint="打开密码", secret=True)
        self.pw.setMaximumWidth(165)
        self.tmpl = edit(hint="选择或拖入拆表模版（.xlsx）")
        self.tmpl.setReadOnly(True)
        self.dest = edit()
        self.dest.directory = True
        self.dest.setParent(self)
        self.dest.hide()
        self.enc = QCheckBox("加密输出")
        self.enc.setChecked(True)
        self.same = QCheckBox("沿用原表密码")
        self.same.setChecked(True)
        self.outpw = edit(hint="输出密码", secret=True)
        self.outpw.setMaximumWidth(165)

        def enable():
            self.same.setEnabled(self.enc.isChecked())
            self.outpw.setVisible(self.enc.isChecked() and not self.same.isChecked())

        enable()
        self.same.toggled.connect(enable)
        self.enc.toggled.connect(enable)
        self.options = {
            "start": 5,
            "end": 0,
            "first": "B",
            "last": "",
            "write": 5,
            "wcol": "B",
            "rules": [wb.default_rule({})],
            "policy": "跳过",
            "employee": "B",
            "amounts": "V",
            "performance_pay": "S",
            "monthly_pay": "V",
        }

        self.find = edit(hint="搜索组织")
        self.find.setMaximumWidth(220)
        self.find.addAction(icon("search"), self.find.ActionPosition.LeadingPosition)
        self.find.textChanged.connect(self.filter)
        self.summary = label("", "note")
        self.grid = table(
            [
                "",
                "组织名称",
                "人数",
                "月度绩效合计",
                "月度工资合计",
                "输出文件名",
                "状态",
            ],
            [42, 172, 54, 122, 122, 0, 90],
        )
        for column in (3, 4):
            self.grid.horizontalHeaderItem(column).setTextAlignment(
                Qt.AlignRight | Qt.AlignVCenter
            )
        self.grid.itemChanged.connect(self.count)
        self.grid.horizontalHeader().sectionClicked.connect(
            lambda c: self.toggle() if c == 0 else None
        )
        self.refresh_button = btn(
            "刷新", lambda: self.preview(refresh=True), tip="重新读取工资表和模板"
        )
        self.runbtn = btn("开始拆分", self.execute, "primary")
        self.runbtn.setEnabled(False)
        self.to_mail = btn("前往邮件发送", self.jump, "link")
        self.to_mail.hide()
        self.method = SplitMethodPicker()
        self.method.currentIndexChanged.connect(self.rule_changed)
        self.advanced_button = btn("高级设置  ›", self.advanced, "link")
        opts = form(
            [
                ("薪酬月份", box(self.date, self.month_hint, None)),
                (
                    "工资表",
                    box((self.src, 1), self.pw, chooser(self.src, can_open=True)),
                ),
                (
                    "拆表模版",
                    box(
                        (self.tmpl, 1),
                        chooser(self.tmpl, can_open=True, workspace=app.workspace),
                    ),
                ),
                ("拆分方式", box((self.method, 1), self.advanced_button, None)),
            ]
        )
        content = stack(
            opts,
            box(self.enc, self.same, self.outpw, None),
            line(),
            box(
                label("拆分预览", "heading"),
                self.summary,
                None,
                self.find,
                self.refresh_button,
            ),
            (self.grid, 1),
            gap=11,
            margins=(0, 12, 0, 12),
        )
        main = stack(
            head,
            line(),
            (
                page(
                    content,
                    self.open_button,
                    self.to_mail,
                    None,
                    self.preview_button,
                    self.runbtn,
                ),
                1,
            ),
        )
        self.pages = QStackedWidget()
        QVBoxLayout(self).addWidget(self.pages)
        self.pages.addWidget(main)
        for w in (self.src, self.tmpl, self.dest, self.pw, self.outpw):
            w.textChanged.connect(self.invalidate)
        self.date.currentIndexChanged.connect(self.invalidate)
        self.src.textChanged.connect(self.reset_destination)
        self.src.textChanged.connect(self.source_changed)
        self.date.currentIndexChanged.connect(self.load_result)
        self.app.payroll.result_changed.connect(self.result_changed)
        self.app.workspace.textChanged.connect(self.load_result)
        self.app.payroll.month_saved.connect(self.refresh_months)
        self.dest.editingFinished.connect(self.fill_empty_destination)
        for w in (self.enc, self.same):
            w.toggled.connect(self.invalidate)
        cfg = app.db.get("split", {})
        if cfg:
            self.restore(cfg | {"input": "", "custom_dest": False})
        else:
            folder = Path(__file__).resolve().parent.parent / "config"
            if (folder / "template.xlsx").exists():
                self.tmpl.setText(str(folder / "template.xlsx"))
        self.refresh_months()

    def result_changed(self, key):
        if self.date.currentData() == key:
            self.load_result()

    def load_result(self):
        key = self.date.currentData()
        record_key = self.app.payroll.result_key(key)
        result = self.app.db.get(record_key) if key else None
        self.invalidate()
        was_auto = self.using_result()
        self.auto_result = result
        exists = result and Path(result["path"]).is_file()
        self.src.setText(result["path"] if exists else "")
        if exists or was_auto:
            self.pw.setText(
                self.app.payroll.result_passwords.get(
                    record_key, str(QDate.currentDate().year())
                )
            )
        self.reset_destination()
        self.source_changed()

    def source_changed(self):
        if self.date.currentData():
            hint = ""
            if self.using_result():
                hint = "已加载核算结果"
            elif self.auto_result and not self.src.text():
                hint = "核算结果文件不存在，请重新确认"
            self.month_hint.setText(hint)
        else:
            self.month_hint.setText("请先在「薪酬核算 → 高级配置」保存今年的薪酬月份")

    def using_result(self):
        return bool(
            self.auto_result and self.src.text().strip() == self.auto_result["path"]
        )

    def refresh_months(self, preferred=None):
        changed = self.date.refresh(self.app.payroll.months, preferred)
        if changed or (
            self.auto_result
            and (not self.src.text() or self.using_result())
            and Path(self.auto_result["path"]).is_file() != self.using_result()
        ):
            self.load_result()
        available = bool(self.date.count())
        self.source_changed()
        for button in (self.preview_button, self.refresh_button, self.open_button):
            button.setEnabled(available)

    def default_destination(self):
        source = self.src.text().strip()
        if not source or not self.date.date().isValid():
            return ""
        folder = Path(source).expanduser().absolute().parent
        return str(folder / self.date.date().toString("yyyyMM"))

    def reset_destination(self):
        self.dest.setText(self.default_destination())

    def fill_empty_destination(self):
        if not self.dest.text().strip():
            self.reset_destination()

    def invalidate(self):
        self.generated = {}
        self.groups = []
        self.grid.setRowCount(0)
        self.runbtn.setEnabled(False)
        self.to_mail.hide()
        self.summary.clear()

    def set_rules(self, rules, selected):
        self.options["rules"] = rules
        self.method.blockSignals(True)
        self.method.clear()
        self.method.addItems([r["name"] for r in rules])
        self.method.setCurrentIndex(max(0, self.method.findText(selected)))
        self.method.blockSignals(False)
        self.method.setToolTip(self.method.currentText())

    def rule_changed(self):
        self.method.setToolTip(self.method.currentText())
        self.invalidate()
        if self.date.currentData() and self.src.text() and self.tmpl.text():
            self.preview()

    def cfg(self):
        rule = self.options["rules"][self.method.currentIndex()]
        return self.options | {
            "selected_rule": rule["name"],
            "sep": rule["sep"],
            "input": self.src.text().strip(),
            "template": self.tmpl.text().strip(),
            "dest": self.dest.text().strip(),
            "custom_dest": self.dest.text().strip() != self.default_destination(),
            "month": self.date.text(),
            "encrypt": self.enc.isChecked(),
            "same": self.same.isChecked(),
        }

    def restore(self, cfg):
        self.invalidate()
        self.options.update({k: cfg[k] for k in self.options if k in cfg})
        default = wb.default_rule(cfg)
        if tuple(cfg.get("keys", wb.GROUP_COLUMNS)) != wb.GROUP_COLUMNS:
            default["cases"][0]["pattern"] = wb.DEFAULT_PATTERN
        self.set_rules(
            [wb.migrate_rule(r) for r in cfg.get("rules") or [default]],
            cfg.get("selected_rule", ""),
        )
        for w, key in [
            (self.src, "input"),
            (self.tmpl, "template"),
        ]:
            w.setText(cfg[key])
        self.reset_destination()
        if (
            cfg.get("custom_dest")
            and cfg.get("dest")
            and cfg.get("month") == self.date.text()
        ):
            self.dest.setText(cfg["dest"])
        self.enc.setChecked(cfg["encrypt"])
        self.same.setChecked(cfg["same"])
        self.pw.setText(str(QDate.currentDate().year()))
        self.outpw.clear()

    def advanced(self):
        if self.pages.currentIndex() != 0:
            return
        opt = self.options
        fields = {
            k: edit(opt[k])
            for k in [
                "first",
                "last",
                "wcol",
                "employee",
                "amounts",
                "performance_pay",
                "monthly_pay",
            ]
        }
        for k in ["write", "start", "end"]:
            fields[k] = spin(opt[k], int(k != "end"))
        pay_fields = {"performance_pay": "月绩效工资", "monthly_pay": "月度工资"}
        for key, title in pay_fields.items():
            fields[key].setAccessibleName(title)
            fields[key].setPlaceholderText("原表列号")

        fields["last"].setPlaceholderText("自动")
        fields["policy"] = combo(["跳过", "覆盖", "自动重命名"])
        fields["policy"].setCurrentText(opt["policy"])
        f = fields
        panel = form(
            [
                ("明细行", box((f["start"], 1), "至", (f["end"], 1))),
                ("明细列", box((f["first"], 1), "至", (f["last"], 1))),
                ("模板写入位置", box("行", f["write"], "列", f["wcol"])),
                ("核对列", box("工号", f["employee"], "金额", f["amounts"])),
                (
                    "工资列",
                    box(
                        "月绩效工资",
                        (f["performance_pay"], 1),
                        "月度工资",
                        (f["monthly_pay"], 1),
                    ),
                ),
                (
                    "",
                    label(
                        "填原表列号，多列金额用逗号分隔。留空关闭对应核对。",
                        "note",
                        True,
                    ),
                ),
                ("同名文件", f["policy"]),
            ]
        )

        rules = Rules(self)
        error = label("", "note", True)
        error.setStyleSheet("color: #b42318")

        def back():
            self.pages.setCurrentIndex(0)
            self.pages.removeWidget(settings)
            settings.deleteLater()
            self.advanced_button.setFocus()

        def save():
            for key, title in pay_fields.items():
                value = fields[key].text().strip().upper()
                if value and (
                    not value.isascii()
                    or not value.isalpha()
                    or len(value) > 3
                    or wb.col(value) > 16384
                ):
                    error.setText(f"{title}请填写一个有效列号（A 至 XFD）")
                    fields[key].setFocus()
                    fields[key].selectAll()
                    return
            changes = {}
            for k, w in f.items():
                if hasattr(w, "value"):
                    v = w.value()
                elif hasattr(w, "currentText"):
                    v = w.currentText().strip()
                else:
                    v = w.text()
                changes[k] = (
                    v.upper().strip()
                    if k in ("first", "last", "wcol", *pay_fields)
                    else v
                )
            changes["rules"] = rules.rules
            selected = rules.rules[rules.selected]["name"]
            if any(opt[k] != v for k, v in changes.items()):
                opt.update(changes)
                self.set_rules(rules.rules, selected)
                self.invalidate()
            self.app.db.put("split", self.cfg())
            back()

        def module(*items):
            block = stack(*items, gap=10, margins=(16, 12, 16, 14))
            block.setObjectName("splitModule")
            block.setAttribute(Qt.WA_StyledBackground, True)
            block.setStyleSheet(
                "QWidget#splitModule {background:#f9fbff; border:1px solid #d6e0ef; border-radius:8px;}"
            )
            return block

        settings = stack(
            label("高级设置", "title"),
            line(),
            (
                page(
                    stack(
                        module(rules),
                        module(label("后台管理规则", "heading"), line(), panel),
                        None,
                        gap=16,
                        margins=(0, 12, 8, 12),
                    ),
                    (error, 1),
                    btn("关闭", back),
                    btn("保存", save, "primary"),
                ),
                1,
            ),
        )
        self.pages.addWidget(settings)
        self.pages.setCurrentWidget(settings)
        rules.grid.setFocus()

    def toggle(self):
        visible = sum(not self.grid.isRowHidden(i) for i in range(self.grid.rowCount()))
        select_all(self.grid, len(checked(self.grid)) != visible)
        self.count()

    def filter(self):
        for i, g in enumerate(self.groups):
            self.grid.setRowHidden(i, self.find.text().lower() not in g.org.lower())
        self.count()

    def count(self):
        n = len(checked(self.grid))
        self.runbtn.setText(f"开始拆分 ({n})" if n else "开始拆分")
        self.runbtn.setEnabled(bool(n))

    def preview(self, *, refresh=False):
        if self.date.date().year() != QDate.currentDate().year():
            self.refresh_months()
            return warn(self, "请选择今年已保存公式的薪酬月份")
        selections = {}
        if refresh:
            selections = {
                g.org: self.grid.item(i, 0).checkState() == Qt.Checked
                for i, g in enumerate(self.groups)
            }
        self.invalidate()
        cfg = self.cfg()
        if self.using_result() and not Path(cfg["input"]).is_file():
            self.load_result()
            return warn(self, "核算结果文件不存在，请重新确认。")
        if not cfg["input"]:
            return warn(self, "该月暂无核算结果，请先核算或手动选择工资表。")
        if not Path(cfg["template"]).is_file():
            return warn(self, "请选择有效的拆表模版。")
        pw = self.pw.text()
        tpw = None

        def done(result):
            nonlocal tpw
            if isinstance(result, wb.TemplatePasswordRequired):
                tpw, accepted = QInputDialog.getText(
                    self, "模板已加密", str(result), QLineEdit.Password
                )
                if accepted:
                    self.app.work("正在读取工资表", read, done)
                return
            self.groups, self.raw, self.fingerprint, totals, skipped = result
            self.snapshot = cfg
            self.grid.blockSignals(True)
            self.grid.setRowCount(len(self.groups))
            for i, g in enumerate(self.groups):
                cell(self.grid, i, 0, "", selections.get(g.org, not selections))
                mode = f"方式 {g.branch}"
                cell(self.grid, i, 1, g.org).setToolTip(f"{g.org} · {mode}")
                cell(self.grid, i, 2, len(g.rows))
                for column, value in enumerate(totals[i], 3):
                    text = f"{value:,.2f}" if value is not None else "—"
                    cell(self.grid, i, column, text).setTextAlignment(
                        Qt.AlignRight | Qt.AlignVCenter
                    )
                cell(self.grid, i, 5, g.name).setIcon(icon("file-excel", GREEN))
                exists = (Path(cfg["dest"]) / g.name).exists()
                cell(
                    self.grid,
                    i,
                    6,
                    "条件重叠" if g.overlaps else "已存在" if exists else "正常",
                    color="#bd6900" if exists or g.overlaps else GREEN,
                ).setToolTip(
                    (
                        f"{g.overlaps} 行命中多个条件，采用{mode}。"
                        if g.overlaps
                        else mode
                    )
                    + (" 文件已存在" if exists else "")
                )
            self.grid.blockSignals(False)
            self.summary.setText(
                f"{len(self.groups)} 个组织 · {sum(len(g.rows) for g in self.groups)} 人"
                + (f" · 名单外跳过 {skipped} 人" if skipped else "")
            )
            self.filter()

        expected = self.auto_result["sha"] if self.using_result() else None

        read_cfg = cfg | {"start": self.auto_result["start"]} if expected else cfg

        def read(worker):
            stamp = self.files(cfg)
            if expected and stamp[0] != expected:
                raise ValueError("核算结果文件已变更或不存在，请重新核算。")
            try:
                groups, raw, skipped = wb.read_preview(read_cfg, pw, tpw)
            except wb.TemplatePasswordRequired as exc:
                return exc.with_traceback(None)
            if self.files(cfg) != stamp:
                raise ValueError("源文件已更新，请重新预览")
            return (
                groups,
                raw,
                stamp,
                [wb.pay_totals(g.rows, cfg) for g in groups],
                skipped,
            )

        self.app.work("正在读取工资表", read, done)

    @staticmethod
    def files(cfg):
        return tuple(
            wb.digest(Path(cfg[k]).read_bytes()) if Path(cfg[k]).is_file() else None
            for k in ("input", "template")
        )

    def execute(self):
        if self.date.date().year() != QDate.currentDate().year():
            self.refresh_months()
            return warn(self, "请选择今年已保存公式的薪酬月份并重新预览")
        cfg = self.cfg()
        ids = checked(self.grid)
        if not ids or cfg != self.snapshot:
            return warn(self, "请先重新预览")
        if not cfg["dest"]:
            return warn(self, "请先选择原始工资表以确定输出目录")
        password = (
            (self.pw.text() if cfg["same"] else self.outpw.text())
            if cfg["encrypt"]
            else ""
        )
        if cfg["encrypt"] and not password:
            return warn(self, "请填写输出密码，或取消沿用原表密码后单独设置")
        groups = self.groups
        raw = self.raw

        def run(w):
            if self.files(cfg) != self.fingerprint:
                raise ValueError("原表或模板已更新，请重新预览")
            seen = set()
            for i in ids:
                try:
                    wb.metrics(groups[i].rows, cfg, seen)
                except ValueError as exc:
                    raise ValueError(f"{groups[i].org}  {exc}") from exc
            results = {}
            for n, i in enumerate(ids):
                if w.isInterruptionRequested():
                    break
                g = groups[i]
                w.update(n, g.name)
                try:
                    summary = ""
                    result = wb.write_group(g, raw, cfg, password)
                    state = "已跳过"
                    if result != "已跳过":
                        sha, summary = wb.audit(result, g, cfg, password)
                        self.app.db.record_split(cfg["month"], g.org, result, sha)
                        state = "核对通过"
                except Exception as e:  # noqa: BLE001 - isolate errors for this task or dialog
                    self.app.db.record_split(cfg["month"], g.org, None, None)
                    state = "失败"
                    result = str(e)
                results[i] = (state, result, summary)
                self.app.db.log(
                    "拆表",
                    cfg["month"]
                    + " "
                    + cfg["selected_rule"]
                    + " "
                    + g.org
                    + " "
                    + result,
                    state,
                )
            return results

        def done(results):
            count = 0
            generated = {}
            for i, (status, info, summary) in results.items():
                cell(
                    self.grid,
                    i,
                    6,
                    status,
                    color=GREEN if status == "核对通过" else "#bb5205",
                ).setToolTip(summary + " " + info)
                if status == "核对通过":
                    count += 1
                    generated[groups[i].org] = info
            self.generated = generated
            self.to_mail.setVisible(count > 0)
            self.summary.setText(f"核对通过 {count} / {len(ids)} 份")
            if count < len(ids):
                warn(
                    self,
                    "部分文件跳过或核对失败，失败文件请勿使用，请悬停状态查看原因，或查看执行记录。",
                )

        self.app.work("生成工资表", run, done, len(ids))

    def jump(self):
        self.app.mail.use_split(self.cfg(), self.generated)
        self.app.show_page(1)
