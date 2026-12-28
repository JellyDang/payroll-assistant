from pathlib import Path

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QInputDialog,
    QLineEdit,
    QVBoxLayout,
    QWidget,
)

import workbooks as wb
from widgets import (
    GREEN,
    box,
    btn,
    cell,
    checked,
    chooser,
    combo,
    dialog,
    edit,
    form,
    icon,
    label,
    line,
    month,
    page,
    select_all,
    spin,
    stack,
    table,
    warn,
)


class Split(QWidget):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.groups = []
        self.snapshot = None
        head = label("工资表拆分", "title")
        self.date = month()
        self.src = edit(hint="请选择原始工资表")
        self.pw = edit(str(QDate.currentDate().year()), hint="打开密码", secret=True)
        self.pw.setMaximumWidth(165)
        self.tmpl = edit(hint="选择包含表头和格式的模板")
        self.dest = edit(hint="请选择输出目录")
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
            "sep": "-",
            "borders": True,
            "policy": "跳过",
            "pattern": wb.DEFAULT_PATTERN,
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
        self.method = combo(["按中心和部门"])
        self.method.setMinimumWidth(160)
        opts = form(
            [
                (
                    "工资月份",
                    box((self.date, 1), 25, "拆分方式", (self.method, 1)),
                ),
                (
                    "原始工资表",
                    box((self.src, 1), self.pw, chooser(self.src, can_open=True)),
                ),
                (
                    "工资表模板",
                    box((self.tmpl, 1), chooser(self.tmpl, can_open=True)),
                ),
                (
                    "输出目录",
                    box((self.dest, 1), chooser(self.dest, True, can_open=True)),
                ),
            ]
        )
        content = stack(
            opts,
            box(
                self.enc,
                self.same,
                self.outpw,
                None,
                btn("高级设置  ﹀", self.advanced, "link"),
            ),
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
                    btn(
                        "打开输出目录",
                        self.dest.open_selected,
                        "",
                        "folder-open",
                    ),
                    self.to_mail,
                    None,
                    btn("预览拆分", self.preview),
                    self.runbtn,
                ),
                1,
            ),
        )
        QVBoxLayout(self).addWidget(main)
        for w in (self.src, self.tmpl, self.dest, self.pw, self.outpw):
            w.textChanged.connect(self.invalidate)
        self.date.dateChanged.connect(self.invalidate)
        self.src.textChanged.connect(self.reset_destination)
        self.date.dateChanged.connect(self.reset_destination)
        self.dest.editingFinished.connect(self.fill_empty_destination)
        for w in (self.enc, self.same):
            w.toggled.connect(self.invalidate)
        cfg = app.db.get("split", {})
        if cfg:
            self.restore(cfg)
        else:
            folder = Path(__file__).resolve().parent.parent / "config"
            if (folder / "template.xlsx").exists():
                self.tmpl.setText(str(folder / "template.xlsx"))
                self.src.setText(str(folder / "工资表.xlsx"))

    def default_destination(self, date=None):
        source = self.src.text().strip()
        if not source:
            return ""
        folder = Path(source).expanduser().absolute().parent
        return str(folder / (date or self.date.date()).toString("yyyyMM"))

    def reset_destination(self):
        self.dest.setText(self.default_destination())

    def fill_empty_destination(self):
        if not self.dest.text().strip():
            self.reset_destination()

    def invalidate(self):
        self.groups = []
        self.grid.setRowCount(0)
        self.runbtn.setEnabled(False)
        self.to_mail.hide()
        self.summary.clear()

    def cfg(self):
        return self.options | {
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
        if tuple(cfg.get("keys", wb.GROUP_COLUMNS)) != wb.GROUP_COLUMNS:
            self.options["pattern"] = wb.DEFAULT_PATTERN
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
        opt = self.options
        fields = {
            k: edit(opt[k])
            for k in [
                "first",
                "last",
                "wcol",
                "sep",
                "pattern",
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

        def validate():
            for key, title in pay_fields.items():
                value = fields[key].text().strip().upper()
                if value and (
                    not value.isascii()
                    or not value.isalpha()
                    or len(value) > 3
                    or wb.col(value) > 16384
                ):
                    raise ValueError(f"{title}请填写一个有效列号（A 至 XFD）")

        fields["last"].setPlaceholderText("自动")
        fields["policy"] = combo(["跳过", "覆盖", "自动重命名"])
        fields["policy"].setCurrentText(opt["policy"])
        border = QCheckBox("添加数据边框")
        border.setChecked(opt["borders"])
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
                ("分组连接符", f["sep"]),
                ("命名规则", f["pattern"]),
                (
                    "",
                    label(
                        "可用 {年月}、{组织名称}、{字段1}、{字段2}、{D} 等",
                        "note",
                        True,
                    ),
                ),
                ("同名文件", box((f["policy"], 1), border)),
            ]
        )
        if dialog(self, "高级设置", panel, width=600, validate=validate):
            for k, w in f.items():
                if hasattr(w, "value"):
                    v = w.value()
                elif hasattr(w, "currentText"):
                    v = w.currentText().strip()
                else:
                    v = w.text()
                opt[k] = (
                    v.upper().strip()
                    if k in ("first", "last", "wcol", *pay_fields)
                    else v
                )
            opt["borders"] = border.isChecked()
            self.invalidate()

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
        selections = {}
        if refresh:
            selections = {
                g.org: self.grid.item(i, 0).checkState() == Qt.Checked
                for i, g in enumerate(self.groups)
            }
        self.invalidate()
        cfg = self.cfg()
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
            self.groups, self.raw, self.fingerprint, totals = result
            self.snapshot = cfg
            self.grid.blockSignals(True)
            self.grid.setRowCount(len(self.groups))
            for i, g in enumerate(self.groups):
                cell(self.grid, i, 0, "", selections.get(g.org, not selections))
                cell(self.grid, i, 1, g.org)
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
                    "已存在" if exists else "正常",
                    color="#bd6900" if exists else GREEN,
                )
            self.grid.blockSignals(False)
            self.summary.setText(
                f"{len(self.groups)} 个组织 · {sum(len(g.rows) for g in self.groups)} 人"
            )
            self.filter()

        def read(worker):
            stamp = self.files(cfg)
            try:
                groups, raw = wb.read_groups(cfg, pw, tpw)
            except wb.TemplatePasswordRequired as exc:
                return exc.with_traceback(None)
            if self.files(cfg) != stamp:
                raise ValueError("源文件已更新，请重新预览")
            return groups, raw, stamp, [wb.pay_totals(g.rows, cfg) for g in groups]

        self.app.work("正在读取工资表", read, done)

    @staticmethod
    def files(cfg):
        return tuple(
            wb.digest(Path(cfg[k]).read_bytes()) if Path(cfg[k]).is_file() else None
            for k in ("input", "template")
        )

    def execute(self):
        cfg = self.cfg()
        ids = checked(self.grid)
        if not ids or cfg != self.snapshot:
            return warn(self, "请先重新预览")
        if not cfg["dest"]:
            return warn(self, "请选择输出目录")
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
                        self.app.db.put("audit:" + sha, [g.org, cfg["month"]])
                        state = "核对通过"
                except Exception as e:  # noqa: BLE001 - isolate errors for this task or dialog
                    state = "失败"
                    result = str(e)
                results[i] = (state, result, summary)
                self.app.db.log(
                    "工资表拆分",
                    cfg["month"] + " " + g.org + " " + result,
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
            if generated:
                self.app.db.put(
                    "output:" + cfg["month"],
                    str(Path(next(iter(generated.values()))).parent),
                )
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
