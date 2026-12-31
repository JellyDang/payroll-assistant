"""In-window editing of staged payroll rules."""

from copy import deepcopy

from PySide6.QtCore import QDate, Qt
from PySide6.QtWidgets import QCheckBox, QVBoxLayout, QWidget

import workbooks as wb
from widgets import box, btn, cell, edit, form, label, line, page, stack, table


class Rules(QWidget):
    def __init__(self, split):
        super().__init__()
        self.split = split
        self.rules = deepcopy(split.options["rules"])
        self.selected = split.method.currentIndex()
        self.grid = table(["规则名称", "执行方式", "操作"], [0, 120, 178])
        self.grid.setMinimumHeight(92)
        self.grid.cellDoubleClicked.connect(lambda i, j: self.editor(i))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        layout.addWidget(
            box(
                label("拆分规则", "heading"),
                None,
                btn("新增规则", lambda: self.editor(), "", "plus"),
            )
        )
        layout.addWidget(self.grid)
        self.refresh()

    def refresh(self):
        self.grid.setRowCount(0)
        self.grid.setRowCount(len(self.rules))
        self.grid.setFixedHeight(
            self.grid.horizontalHeader().sizeHint().height()
            + min(4, len(self.rules)) * 43
            + 8
        )
        for i, r in enumerate(self.rules):
            cell(self.grid, i, 0, r["name"])
            cell(self.grid, i, 1, str(len(r["cases"])) + " 条")
            remove = btn("删除", lambda n=i: self.remove(n), "link")
            remove.setEnabled(len(self.rules) > 1)
            self.grid.setCellWidget(
                i,
                2,
                box(
                    btn("编辑", lambda n=i: self.editor(n), "link"),
                    btn("复制", lambda n=i: self.editor(n, True), "link"),
                    remove,
                    gap=2,
                ),
            )
        self.grid.selectRow(self.selected)

    def remove(self, i):
        self.rules.pop(i)
        if i == self.selected:
            self.selected = 0
        elif i < self.selected:
            self.selected -= 1
        self.refresh()

    def editor(self, i=None, duplicate=False):
        original = self.rules[i] if i is not None else wb.default_rule({})
        if duplicate:
            i = None
        name = edit(
            original["name"] + " 副本"
            if duplicate
            else original["name"]
            if i is not None
            else "",
            "请输入规则名称",
        )
        sep = edit(original["sep"])
        if i is None and not duplicate:
            original["cases"] = [{}]
        error = label(
            "保存后，请在高级设置页再次点击「保存」以应用修改。", "note", True
        )
        cases = []
        area = stack(gap=12)

        def with_variables(field):
            return box(
                (field, 1),
                self.split.app.mail.variable_button(
                    field,
                    [
                        "年月",
                        "年份",
                        "月份",
                        "规则名称",
                        "组织名称",
                        "字段1",
                        "字段2",
                        "中心",
                        "部门",
                    ],
                ),
            )

        def reorder():
            for n, item in enumerate(cases):
                card, number, up, down, *_ = item
                scope = item[-1]
                if len(cases) > 1 and scope.isChecked():
                    scope.setChecked(False)
                scope.setEnabled(len(cases) == 1)
                area.layout().insertWidget(n, card)
                number.setText(f"方式 {n + 1}")
                up.setEnabled(n > 0)
                down.setEnabled(n + 1 < len(cases))

        def add(case=None):
            data = case or {}
            when = edit(data.get("when", ""), "判断列")
            when.setMaximumWidth(88)
            value = edit(data.get("value", ""), "指定值")
            keys = edit(", ".join(data.get("columns", [])), "如 D, F")
            custom = edit(data.get("pattern", ""), "必填，如 {年月}-{组织名称}.xlsx")
            whole = QCheckBox("全部明细")
            whole.setChecked(data.get("all_rows", False))
            whole.setVisible(whole.isChecked())
            condition = box("当", when, "列 =", (value, 1), "时", gap=6)
            whole.toggled.connect(condition.setHidden)
            condition.setHidden(whole.isChecked())
            number = label("", "note")

            preview = label("", "note", True)
            preview.setTextFormat(Qt.PlainText)

            def example():
                if not custom.text().strip():
                    preview.clear()
                    return
                try:
                    cols = wb.parse_columns(keys.text())
                    test = when.text().strip().upper()
                    v = value.text().strip()
                    samples = {"A": "华东区", "D": "华北中心", "E": "北京部门"}
                    if whole.isChecked():
                        test = v = ""
                    if test and v:
                        samples[test] = wb.condition_values(v)[0]
                    parts = [samples.get(k, k + "列示例") for k in cols]
                    rule = {
                        "name": name.text().strip() or "示例规则",
                        "sep": sep.text(),
                    }
                    branch = {"when": test, "value": v, "columns": cols}
                    values = wb.rule_variables(
                        rule,
                        branch,
                        parts,
                        self.split.date.text()
                        or QDate.currentDate().toString("yyyy年M月"),
                    )
                    preview.setText(
                        "文件名预览  " + wb.filename(custom.text().strip(), values)
                    )
                except ValueError as exc:
                    preview.setText(str(exc) if keys.text().strip() else "")

            for field in (name, sep, when, value, keys, custom):
                field.textChanged.connect(example)
            whole.toggled.connect(example)
            example()

            def move(delta):
                n = cases.index(item)
                cases.insert(n + delta, cases.pop(n))
                reorder()

            def remove():
                for field in (name, sep):
                    field.textChanged.disconnect(example)
                cases.remove(item)
                area.layout().removeWidget(card)
                card.hide()
                card.deleteLater()
                reorder()

            up = btn("", lambda: move(-1), "link", "arrow-up", "上移")
            down = btn("", lambda: move(1), "link", "arrow-down", "下移")
            card = stack(
                line(),
                box(
                    number,
                    whole,
                    (condition, 2),
                    "按",
                    (keys, 1),
                    "拆分",
                    up,
                    down,
                    btn("删除", remove, "link"),
                    gap=7,
                ),
                box("命名规则 *", (with_variables(custom), 1)),
                preview,
            )
            item = (card, number, up, down, when, value, keys, custom, whole)
            cases.append(item)
            reorder()
            if not case:
                when.setFocus()

        for case in original["cases"]:
            add(case)

        def close():
            self.split.pages.setCurrentIndex(1)
            self.split.pages.removeWidget(view)
            view.deleteLater()

        def save():
            try:
                title = name.text().strip()
                if not title or any(
                    n != i and r["name"].casefold() == title.casefold()
                    for n, r in enumerate(self.rules)
                ):
                    raise ValueError("请填写不重复的规则名称")
                rule = {
                    "name": title,
                    "sep": sep.text(),
                    "cases": [],
                }
                seen = set()
                for n, (_, _, _, _, when, value, keys, custom, whole) in enumerate(
                    cases, 1
                ):
                    fields = [(keys, "拆分列"), (custom, "命名规则")]
                    if not whole.isChecked():
                        fields[:0] = [(when, "判断列"), (value, "指定值")]
                    for field, title in fields:
                        if not field.text().strip():
                            field.setFocus()
                            raise ValueError(f"方式 {n} 请填写{title}")
                    branch = {
                        "columns": wb.parse_columns(keys.text()),
                        "pattern": custom.text().strip(),
                    }
                    if whole.isChecked():
                        branch["all_rows"] = True
                    else:
                        test = wb.parse_columns(when.text())
                        v = value.text().strip()
                        if len(test) != 1:
                            raise ValueError(f"方式 {n} 只能填写一个判断列")
                        choices = wb.condition_values(v)
                        condition = (test[0], frozenset(choices))
                        if condition in seen:
                            raise ValueError(f"方式 {n} 的判断条件重复")
                        seen.add(condition)
                        branch.update(when=test[0], value=",".join(choices))
                    rule["cases"].append(branch)
                wb.rule_columns(rule)
                for n, branch in enumerate(rule["cases"], 1):
                    sample = [f"示例{j + 1}" for j in range(len(branch["columns"]))]
                    variables = wb.rule_variables(
                        rule,
                        branch,
                        sample,
                        self.split.date.text()
                        or QDate.currentDate().toString("yyyy年M月"),
                    )
                    try:
                        wb.filename(branch["pattern"], variables)
                    except ValueError as exc:
                        prefix = f"方式 {n}"
                        raise ValueError(f"{prefix}命名规则：{exc}") from exc
            except ValueError as exc:
                error.setStyleSheet("color:#b42318")
                error.setText(str(exc))
                return
            if i is None:
                self.rules.append(rule)
            else:
                self.rules[i] = rule
            self.refresh()
            close()

        body = stack(
            form(
                [
                    ("规则名称", name),
                    ("分组连接符", sep),
                ]
            ),
            line(),
            box(
                label("特殊执行方式", "heading"),
                None,
                btn("新增执行方式", add, "", "plus"),
            ),
            label(
                "指定值用中英文逗号分隔。仅有一条工号条件时，只拆指定工号。其他规则按顺序匹配第一条，未匹配将停止。拆分列可用明细范围外的原表列，如 A 列标签。",
                "note",
                True,
            ),
            area,
            None,
            margins=(0, 12, 8, 12),
        )
        view = stack(
            label("新增规则" if i is None else "编辑规则", "title"),
            line(),
            (
                page(
                    body, (error, 1), btn("关闭", close), btn("保存", save, "primary")
                ),
                1,
            ),
        )
        self.split.pages.addWidget(view)
        self.split.pages.setCurrentWidget(view)
        name.setFocus()
