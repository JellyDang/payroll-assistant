import re
from pathlib import Path

from PySide6.QtCore import QDate, QDateTime, QSignalBlocker, Qt, QTime
from PySide6.QtGui import QColor, QSyntaxHighlighter, QTextCharFormat, QTextListFormat
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QDateTimeEdit,
    QInputDialog,
    QMenu,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QTabWidget,
    QTextBrowser,
    QTextEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

import workbooks as wb
from mail import (
    GRAPH,
    LOCAL,
    READY,
    UNKNOWN,
    Graph,
    addresses,
    connect,
    match_files,
    preflight,
    prepare,
    scan_local,
)
from widgets import (
    BLUE,
    GREEN,
    box,
    btn,
    cell,
    checked,
    chooser,
    combo,
    confirm,
    dialog,
    edit,
    form,
    icon,
    label,
    line,
    month,
    open_path,
    page,
    select_all,
    stack,
    table,
    warn,
)

BODY = """<p>领导，您好！</p>
<p>{组织名称} 的 {年月} 工资已完成核算，请您审阅附件。<br>如有疑问，请于 {审核截止时间} 前反馈。</p>
<p><b>核对说明</b></p><ul><li>绩效工资请查看 S 列。</li><li>应发工资合计请查看 V 列。</li></ul>
<p>文件涉及员工薪酬信息，<span style="color:#cb2828">请勿转发。</span></p><p>{邮件签名}</p>"""
SUBJECT = "【审核工资】{年月}工资-{组织名称}"
DEFAULT = "月度工资审核通知"


class TokenHighlight(QSyntaxHighlighter):
    def highlightBlock(self, text):
        fmt = QTextCharFormat()
        fmt.setBackground(QColor("#e1efff"))
        fmt.setForeground(QColor(BLUE))
        for m in re.finditer(r"\{[\w-]+\}", text):
            start = len(text[: m.start()].encode("utf-16-le")) // 2
            self.setFormat(start, len(m[0]), fmt)


class AttachmentLink(QPushButton):
    def __init__(self):
        super().__init__()
        self.setObjectName("link")
        self.setIcon(icon("file-excel", BLUE))
        self.setCursor(Qt.PointingHandCursor)
        self.setStyleSheet("text-align:left; padding-left:0px;")
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        self.name = ""

    def set_file(self, path):
        self.name = Path(path).name
        self.setAccessibleName(self.name)
        self.setToolTip(path)
        self.update_name()

    def update_name(self):
        width = max(0, self.width() - self.iconSize().width() - 20)
        text = self.fontMetrics().elidedText(self.name, Qt.ElideMiddle, width)
        self.setText(text.replace("&", "&&"))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.update_name()


class Mail(QWidget):
    def __init__(self, app):
        super().__init__()
        self.app = app
        self.db = app.db
        self.edits = {}
        self.origins = []
        self.mode = (
            GRAPH
            if self.db.get("mode") == GRAPH and self.db.get("client", "")
            else LOCAL
        )
        self.detected = False
        self.local_message = ""
        self.graphs = {}
        self.classic = []
        self.rows = []
        self.letters = []
        self.entries = []
        self.batch_names = None
        self.provider = combo(["Outlook"])
        self.provider.setMinimumWidth(138)
        self.provider.setItemIcon(0, icon("envelope", "#007ad7"))
        self.account = combo([])
        self.account.setMinimumWidth(185)
        self.account.setMaximumWidth(340)
        self.status = btn("连接邮箱", self.login, "link")
        self.account.currentTextChanged.connect(self.account_change)
        self.configbtn = btn(
            "", lambda: self.app.show_page(3), "link", "cog", "邮箱设置"
        )
        header = box(
            label("邮件发送", "title"),
            None,
            self.provider,
            (self.account, 1),
            self.status,
            self.configbtn,
        )
        self.tabs = QTabWidget()
        self.tabs.addTab(self.contact_page(), "附件与收件人")
        self.tabs.addTab(self.editor_page(), "邮件内容")
        self.tabs.addTab(self.preview_page(), "预览与创建")
        self.tabs.addTab(self.sending_page(), "发送邮件")
        self.tabs.currentChanged.connect(self.tab_changed)
        main = stack(header, (self.tabs, 1), gap=2)
        QVBoxLayout(self).addWidget(main)
        self.load_cfg(self.db.get("mail", {}))
        self.refresh_accounts()
        self.account.setCurrentText(self.db.get("account", ""))

    def account_change(self):
        account = self.account.currentText()
        ok = bool(
            account and account in (self.graphs if self.mode == GRAPH else self.classic)
        )
        self.status.setText("● 已连接" if ok else "连接邮箱")
        self.account.setToolTip(account)
        self.status.setToolTip("登录或刷新账户")
        self.status.setStyleSheet(f"color:{GREEN if ok else BLUE}")
        if self.mode == LOCAL:
            self.status.setText(
                "● 已连接" if ok else "重新检测" if self.detected else "检测邮箱"
            )
            self.status.setToolTip(self.local_message or "检测本地 Outlook 账户")
        if hasattr(self, "outbox"):
            self.populate()

    def refresh_accounts(self, prefer=""):
        previous = prefer or self.account.currentText()
        names = list(self.graphs) if self.mode == GRAPH else self.classic
        self.account.clear()
        self.account.addItems(names)
        if previous in names:
            self.account.setCurrentText(previous)
        elif len(names) == 1 and not previous:
            self.account.setCurrentIndex(0)
        else:
            self.account.setCurrentIndex(-1)
        self.account.setPlaceholderText("选择邮箱账户")
        self.account_change()

    def login(self):
        if self.mode == GRAPH:
            client, tenant = self.db.get("client", ""), self.db.get("tenant", "common")
            if not client:
                self.app.show_page(3)
                return warn(self, "请先填写 Microsoft 客户端 ID，保存后连接邮箱。")
            graph = Graph()
            sending = self.db.sending_enabled

            def logged(addr):
                self.graphs[addr] = graph
                self.refresh_accounts(addr)

            self.app.work(
                "请在浏览器中完成 Microsoft 授权",
                lambda w: graph.login(client, tenant, sending),
                logged,
            )
        else:
            self.detected = True

            def scan(w):
                try:
                    names = scan_local()
                    return (
                        names,
                        ""
                        if names
                        else "未检测到可用账户。请在 Outlook 添加账户后重新检测，或在高级设置更换接入方式。",
                    )
                except Exception as exc:  # noqa: BLE001 - report platform errors without stopping offline work
                    return (
                        [],
                        str(exc)
                        if isinstance(exc, ValueError)
                        else "检测失败，请检查本地 Outlook 是否安装并已登录。Windows 请使用经典版。",
                    )

            def done(result):
                self.classic, self.local_message = result
                self.refresh_accounts(self.db.get("account", ""))
                self.app.saved.setText(
                    self.local_message
                    or self.account.currentText()
                    or "检测到多个账户，请在邮件发送页选择。"
                )
                if self.local_message:
                    self.account.setPlaceholderText("未检测到可用账户")
                    self.account.setToolTip(self.local_message)

            self.app.work("正在检测本地 Outlook", scan, done)

    def contact_page(self):
        self.date = month()
        self.pattern = edit(wb.DEFAULT_PATTERN)
        self.folder = edit(hint="选择已有的 Excel 附件目录")
        self.contact_file = edit(hint="选择收件人配置文件（.xlsx）")
        self.contact_error = ""
        self.contact_file.textChanged.connect(self.refresh_contacts)
        self.folder.textChanged.connect(self.folder_changed)
        self.date.dateChanged.connect(self.month_change)
        self.pattern.textChanged.connect(self.reset_batch)
        self.match_label = label("请添加收件人", "note", True)
        self.extras = btn("", self.show_extras, "link")
        self.contacts = table(
            ["组织名称", "收件人", "抄送人", "附件", "操作"], [0, 0, 0, 140, 72]
        )
        self.contacts.setMinimumHeight(205)
        self.contacts.cellDoubleClicked.connect(lambda r, c: self.contact_edit(r))
        self.contacts.horizontalHeader().setMinimumSectionSize(68)
        form1 = form(
            [
                (
                    "工资月份",
                    box((self.date, 1), 24, "匹配方式", (label("按文件名匹配"), 1)),
                ),
                ("附件目录", box((self.folder, 1), chooser(self.folder, True))),
                (
                    "收件人配置",
                    box(
                        (self.contact_file, 1),
                        chooser(self.contact_file, can_open=True),
                    ),
                ),
                (
                    "文件名规则",
                    box(
                        (self.pattern, 1),
                        self.variable_button(
                            self.pattern, ["年月", "年份", "月份", "组织名称"]
                        ),
                    ),
                ),
            ]
        )
        self.refresh_button = btn(
            "刷新", self.refresh_contacts, tip="重新读取收件人配置并匹配附件"
        )
        head = box(label("收件人列表", "heading"), None, self.refresh_button)
        content = stack(
            form1, line(), head, (self.contacts, 1), gap=12, margins=(2, 12, 2, 12)
        )
        return page(
            content,
            (self.match_label, 1),
            self.extras,
            btn("重新匹配", self.match),
            btn("下一步：邮件内容  ›", lambda: self.tabs.setCurrentIndex(1), "primary"),
        )

    def reset_batch(self):
        self.batch_names = None
        self.match()

    def split_context(self):
        split = self.app.split
        return split.src.text().strip(), split.date.text(), split.dest.text().strip()

    def monthly_folder(self):
        source, month, dest = self.split_context()
        if self.date.text() == month and dest:
            return dest
        recorded = self.db.get("output:" + self.date.text(), "")
        if recorded and Path(recorded).is_dir():
            return recorded
        if source:
            return self.app.split.default_destination(self.date.date())
        return ""

    def folder_changed(self):
        self.manual_folder = bool(
            self.folder.text().strip()
            and self.folder.text().strip() != self.monthly_folder()
        )
        self.reset_batch()

    def load_month_folder(self):
        self.manual_folder = False
        with QSignalBlocker(self.folder):
            self.folder.setText(self.monthly_folder())
        self.reset_batch()

    def sync_output(self):
        context = self.split_context()
        if context != self.last_split:
            previous = self.last_split
            self.last_split = context
            self.tabs.setCurrentIndex(0)
            if context[1] != previous[1] and self.date.text() != context[1]:
                self.date.setDate(self.app.split.date.date())
            else:
                self.load_month_folder()
        elif self.tabs.currentIndex() == 0:
            self.match()

    def month_change(self):
        self.load_month_folder()
        if hasattr(self, "deadline"):
            self.deadline.setDate(
                self.date.date().addDays(1 - self.date.date().day()).addDays(26)
            )
            self.populate()

    def use_split(self, cfg, generated):
        self.last_split = self.split_context()
        self.date.setDate(QDate.fromString(cfg["month"] + "1日", "yyyy年M月d日"))
        self.folder.setText(cfg["dest"])
        self.manual_folder = False
        self.pattern.setText(cfg["pattern"])
        self.batch_names = {org: Path(path).name for org, path in generated.items()}
        self.tabs.setCurrentIndex(0)
        self.match()

    def refresh_contacts(self):
        path = self.contact_file.text().strip()
        self.rows = []
        self.contact_error = ""
        self.edits.clear()
        if path:
            try:
                if Path(path).suffix.lower() != ".xlsx" or not Path(path).is_file():
                    self.contact_error = "请选择有效的 .xlsx 收件人配置文件"
                else:
                    self.rows = wb.import_contacts(path)
                    if not self.rows:
                        self.contact_error = "配置表没有明细，请从第二行填写收件人"
            except ValueError as exc:
                self.contact_error = str(exc)
            except Exception:  # noqa: BLE001 - Excel readers raise several format-specific errors
                self.contact_error = (
                    "无法读取收件人配置，请检查文件格式、密码和访问权限"
                )
        self.match()

    def contact_edit(self, i):
        org, to, cc = [edit(x) for x in self.rows[i][:3]]
        to.setPlaceholderText("多个地址用分号分隔")
        cc.setPlaceholderText("可选")

        def validate():
            if not org.text().strip():
                raise ValueError("请输入组织名称")
            addresses(to.text())
            addresses(cc.text(), False)

        content = stack(
            form(
                [
                    ("组织名称", org),
                    ("收件人", to),
                    ("抄送人", cc),
                ]
            ),
            label("修改仅对当前列表生效，刷新后会重新读取 Excel 文件。", "note", True),
        )
        if dialog(self, "编辑收件人", content, validate=validate, width=640):
            self.rows[i] = [w.text().strip() for w in (org, to, cc)]
            self.match()

    def show_extras(self):
        listing = QPlainTextEdit("\n".join(self.unmatched))
        listing.setReadOnly(True)
        dialog(self, "未分配附件 · 不会创建草稿", listing, "关闭", 650)

    def match(self):
        self.matches = match_files(
            self.rows,
            self.folder.text().strip(),
            self.date.text(),
            self.pattern.text(),
            batch_names=self.batch_names,
        )
        base = Path(self.folder.text().strip())
        config_path = self.contact_file.text().strip()
        excluded = (
            Path(config_path).resolve()
            if config_path and not self.contact_error
            else None
        )
        if excluded:
            self.matches = [
                (None, "配置文件不能作为附件") if f == excluded else (f, status)
                for f, status in self.matches
            ]
        used = {f for f, status in self.matches if f} | {excluded}
        self.unmatched = []
        if self.folder.text().strip() and base.is_dir():
            self.unmatched = sorted(
                p.name
                for p in base.iterdir()
                if p.is_file()
                and p.suffix.lower() == ".xlsx"
                and not p.name.startswith("~$")
                and p.resolve() not in used
            )
        self.extras.setVisible(bool(self.unmatched))
        self.extras.setText(f"未分配 {len(self.unmatched)} 份")
        self.contacts.setRowCount(len(self.rows))
        count = 0
        for i, (r, (file, status)) in enumerate(zip(self.rows, self.matches)):
            for j, v in enumerate(r[:3]):
                cell(self.contacts, i, j, v or "—")
            if file:
                count += 1
            a = cell(
                self.contacts,
                i,
                3,
                "✓ 已匹配" if file else status,
                color=GREEN if file else "#ae4b10",
            )
            if file:
                a.setToolTip(str(file))
            if self.contacts.cellWidget(i, 4) is None:
                self.contacts.setCellWidget(
                    i, 4, btn("编辑", lambda i=i: self.contact_edit(i), "link")
                )
        self.match_label.setText(
            f"{count} / {len(self.rows)} 个组织已匹配附件"
            if self.rows
            else self.contact_error or "请选择收件人配置文件"
        )

    def editor_page(self):
        self.templates = combo([DEFAULT])
        self.templates.setMinimumWidth(164)
        self.templates.activated.connect(lambda i: self.load_template())
        self.deadline = QDateTimeEdit(
            QDateTime(
                QDate.currentDate().addDays(27 - QDate.currentDate().day()),
                QTime(17, 0),
            )
        )
        self.deadline.setDisplayFormat("yyyy-MM-dd HH:mm")
        self.deadline.setCalendarPopup(True)
        self.deadline.setMinimumWidth(192)
        self.subject = edit(SUBJECT)
        self.body = QTextEdit()
        self.body.setMinimumHeight(235)
        self.body.setAcceptRichText(True)
        self.body.document().setDefaultStyleSheet("p { margin: 9px 0px; }")
        self.body.setHtml(BODY)
        self.highlight = TokenHighlight(self.body.document())
        self.custom = {}

        def tools(name, desc, action):
            w = QToolButton()
            w.setIcon(icon(name))
            w.setToolTip(desc)
            w.clicked.connect(lambda: action())
            return w

        family = combo(
            ["微软雅黑", "宋体", "楷体", "PingFang SC", "Arial", "Calibri"], True
        )
        size = combo([str(n) for n in (10, 11, 12, 14, 16, 18, 20, 24, 28, 32)], True)
        size.setCurrentText("12")
        size.setMinimumWidth(68)
        size.setMaximumWidth(74)
        family.activated.connect(
            lambda i: self.body.setFontFamily(family.currentText())
        )
        size.currentTextChanged.connect(
            lambda s: (
                self.body.setFontPointSize(float(s))
                if s.isdigit() and 6 <= int(s) <= 80
                else None
            )
        )

        def color():
            c = QColorDialog.getColor(self.body.textColor(), self)
            if c.isValid():
                self.body.setTextColor(c)

        def bullet():
            self.body.textCursor().createList(QTextListFormat.ListDisc)

        toolsbar = box(
            (family, 1),
            size,
            tools(
                "bold",
                "加粗",
                lambda: self.body.setFontWeight(
                    400 if self.body.fontWeight() > 500 else 700
                ),
            ),
            tools(
                "italic",
                "斜体",
                lambda: self.body.setFontItalic(not self.body.fontItalic()),
            ),
            tools(
                "underline",
                "下划线",
                lambda: self.body.setFontUnderline(not self.body.fontUnderline()),
            ),
            tools("font", "字体颜色", color),
            tools("list-ul", "项目符号", bullet),
            tools("undo", "撤销", self.body.undo),
            tools("redo", "重做", self.body.redo),
            self.variable_button(self.body, toolbar=True),
            btn("变量设置", self.custom_settings, "link"),
            gap=5,
        )
        content = stack(
            box(
                "邮件模板",
                (self.templates, 1),
                btn("保存模板", self.save_template),
                None,
                "审核截止时间",
                self.deadline,
            ),
            box(
                "邮件主题",
                (self.subject, 1),
                self.variable_button(self.subject),
            ),
            line(),
            toolsbar,
            (self.body, 1),
            margins=(2, 18, 2, 10),
        )
        return page(
            content,
            btn("上一步", lambda: self.tabs.setCurrentIndex(0)),
            None,
            btn("保存方案", self.save_plan),
            btn("下一步：预览  ›", lambda: self.tabs.setCurrentIndex(2), "primary"),
        )

    def custom_settings(self):
        fields = QPlainTextEdit("\n".join(k + "=" + v for k, v in self.custom.items()))
        signature = QPlainTextEdit(self.db.get("signature", "人力资源部"))
        signature.setMaximumHeight(95)
        pw = edit(
            self.attachment_pw, "外部附件核验用，仅在插入密码变量时写入正文", True
        )

        def validate():
            for s in fields.toPlainText().splitlines():
                if s.strip() and not re.fullmatch(r"[\w-]+=.+", s):
                    raise ValueError("请按 名称=内容 填写，每行一条。")

        if dialog(
            self,
            "变量设置",
            stack(
                "自定义变量（每行一条，例如 绩效工资列=S）",
                fields,
                "邮件签名",
                signature,
                "附件密码",
                pw,
            ),
            validate=validate,
        ):
            self.custom = dict(
                s.split("=", 1) for s in fields.toPlainText().splitlines() if s.strip()
            )
            self.db.put("signature", signature.toPlainText())
            self.attachment_pw = pw.text()

    def variables(self):
        return (
            wb.months(self.date.text())
            | self.custom
            | {
                "审核截止时间": self.deadline.dateTime().toString("yyyy年M月d日 HH:mm"),
                "邮件签名": self.db.get("signature", "人力资源部"),
                "附件密码": self.attachment_pw,
            }
        )

    def variable_button(self, field, names=None, *, toolbar=False):
        button = btn(
            "插入变量" if toolbar else "插入变量 ﹀",
            lambda: self.variable_menu(button, field, names),
            "link" if toolbar else "",
        )
        return button

    def variable_menu(self, button, field, names):
        menu = QMenu(button)
        for k in names or [*self.variables(), "组织名称", "收件人", "附件名称"]:
            menu.addAction(k)
        size = menu.sizeHint()
        anchor = button.mapToGlobal(button.rect().bottomLeft())
        anchor.setX(anchor.x() + button.width() - size.width())
        anchor.setY(anchor.y() + 3)
        screen = button.screen().availableGeometry()
        above = anchor.y() - button.height() - size.height() - 4
        if anchor.y() + size.height() > screen.bottom() + 1 and above >= screen.top():
            anchor.setY(above)
        a = menu.exec(anchor)
        menu.deleteLater()
        if not a:
            return
        value = "{" + a.text() + "}"
        if field == self.body:
            field.insertPlainText(value)
        else:
            field.insert(value)
        field.setFocus()

    def template(self):
        return {
            "subject": self.subject.text(),
            "body": self.body.toHtml(),
            "custom": self.custom,
        }

    def save_template(self):
        name, ok = QInputDialog.getText(
            self, "保存模板", "模板名称", text=self.templates.currentText()
        )
        if ok and name.strip():
            name = name.strip()
            templates = self.db.get("templates", {})
            templates[name] = self.template()
            self.db.put("templates", templates)
            if self.templates.findText(name) < 0:
                self.templates.addItem(name)
            self.templates.setCurrentText(name)

    def load_template(self, cfg=None):
        data = (
            cfg
            if cfg is not None
            else self.db.get("templates", {}).get(self.templates.currentText(), {})
        )
        self.subject.setText(data.get("subject", SUBJECT))
        self.body.setHtml(data.get("body", BODY))
        self.custom = data.get("custom", {})

    def cfg(self):
        return self.template() | {
            "folder": self.folder.text(),
            "manual_folder": self.manual_folder
            and self.last_split == self.split_context(),
            "pattern": self.pattern.text(),
            "template": self.templates.currentText(),
            "account": self.account.currentText(),
            "contact_file": self.contact_file.text().strip(),
            "rows": []
            if self.contact_file.text().strip()
            else [r[:3] for r in self.rows],
            "deadline": self.deadline.dateTime().toString(Qt.ISODate),
            "month": self.date.text(),
        }

    def load_cfg(self, cfg):
        self.attachment_pw = ""
        contacts = cfg.get("rows", self.db.get("rows", []))
        self.templates.clear()
        self.templates.addItems(
            list(dict.fromkeys([DEFAULT, *self.db.get("templates", {})]))
        )
        self.templates.setCurrentText(cfg.get("template", DEFAULT))
        self.load_template(cfg)
        self.last_split = self.split_context()
        folder = self.monthly_folder()
        if cfg.get("month") == self.date.text() and (
            cfg.get("manual_folder") or not folder
        ):
            folder = cfg.get("folder", "") or folder
        self.manual_folder = False
        self.folder.setText(folder)
        self.pattern.setText(cfg.get("pattern", wb.DEFAULT_PATTERN))
        self.batch_names = None
        with QSignalBlocker(self.contact_file):
            self.contact_file.setText(cfg.get("contact_file", ""))
        if self.contact_file.text().strip():
            self.refresh_contacts()
        else:
            self.rows = [r[:3] for r in contacts]
        if hasattr(self, "list"):
            self.letters = []
            self.list.setRowCount(0)
            self.display(-1)
            self.update_count()
            self.tabs.setCurrentIndex(0)
        if cfg.get("month") == self.date.text() and cfg.get("deadline"):
            self.deadline.setDateTime(QDateTime.fromString(cfg["deadline"], Qt.ISODate))
        self.match()

    def save_plan(self):
        name, ok = QInputDialog.getText(self, "保存邮件方案", "方案名称")
        if ok and name.strip():
            plans = self.db.get("plans", {})
            name = name.strip()
            if name in plans and not confirm(self, "覆盖已有方案？", name):
                return
            plans[name] = self.cfg()
            self.db.put("plans", plans)

    def preview_page(self):
        self.list = table(["待创建邮件"], [0])
        self.list.horizontalHeader().hide()
        self.list.verticalHeader().setDefaultSectionSize(77)
        self.list.currentCellChanged.connect(lambda i, *_: self.display(i))
        self.list.itemChanged.connect(self.update_count)
        self.pick = QCheckBox("全选")
        self.pick.clicked.connect(lambda state: self.pick_all(state))
        self.n = label("", "note")
        self.blocked = label("", "note", True)
        self.title = edit(hint="输入邮件标题")
        self.address = edit(hint="多个地址用分号分隔")
        self.copy_to = edit(hint="选填")
        self.active = None
        self.attachment = AttachmentLink()
        self.attachment.clicked.connect(self.open_attachment)
        self.preview_fields = form(
            [
                ("标题", self.title),
                ("收件人", self.address),
                ("抄送人", self.copy_to),
                ("附件", self.attachment),
            ]
        )
        self.view = QTextEdit()
        self.view.setPlaceholderText("编辑此邮件的正文")
        for field in (self.title, self.address, self.copy_to, self.view):
            field.textChanged.connect(self.remember)
        self.just = btn("仅创建草稿", lambda: self.create(False))
        self.next = btn("创建草稿并下一步  ›", lambda: self.create(True), "primary")
        self.preview_split = QSplitter()
        self.preview_split.addWidget(
            stack(
                box(self.pick, None, self.n),
                self.blocked,
                (self.list, 1),
                margins=(0, 15, 5, 12),
            )
        )
        self.preview_split.addWidget(
            stack(
                self.preview_fields,
                (self.view, 1),
                margins=(10, 15, 0, 12),
            )
        )
        self.preview_split.setChildrenCollapsible(False)
        self.preview_split.setSizes([300, 680])
        return page(
            self.preview_split,
            (label("逐封修改仅对当前预览生效", "note", True), 1),
            btn("上一步", lambda: self.tabs.setCurrentIndex(1)),
            self.just,
            self.next,
        )

    def pick_all(self, state):
        select_all(self.list, state)
        self.update_count()

    def update_count(self):
        count = len(checked(self.list))
        self.n.setText(f"已选 {count} 封")
        self.pick.setChecked(count > 0 and count == len(self.letters))
        self.just.setEnabled(count > 0)
        self.next.setEnabled(count > 0)

    def remember(self):
        if self.active is None:
            return
        i = self.active
        msg = self.letters[i]

        def parse(field):
            return [
                x.strip().lower()
                for x in re.split("[,，;；]", field.text())
                if x.strip()
            ]

        msg.to = parse(self.address)
        msg.cc = parse(self.copy_to)
        msg.subject = self.title.text().strip()
        if self.sender() is self.view:
            msg.body = self.view.toHtml()
        self.edits[self.origins[i]] = msg
        with QSignalBlocker(self.list):
            self.list.item(i, 0).setText(msg.org + " · 已修改\n" + "; ".join(msg.to))

    def display(self, i):
        self.active = None
        valid = 0 <= i < len(self.letters)
        self.preview_fields.layout().setRowVisible(self.attachment, valid)
        for field in (self.title, self.address, self.copy_to, self.view):
            field.setEnabled(valid)
        if not valid:
            self.title.clear()
            self.address.clear()
            self.copy_to.clear()
            self.view.clear()
            return
        msg = self.letters[i]
        self.title.setText(msg.subject)
        self.address.setText("; ".join(msg.to))
        self.copy_to.setText("; ".join(msg.cc))
        self.attachment.set_file(msg.file)
        self.view.setHtml(msg.body)
        self.active = i

    def open_attachment(self):
        msg = self.letters[self.list.currentRow()]
        msg.data()
        open_path(msg.file)

    def tab_changed(self, i):
        if i == 2:
            self.preview()
        elif i == 3:
            self.populate()
        elif i == 0:
            self.match()

    def preview(self):
        previous = {
            self.origins[i]: i in checked(self.list) for i in range(len(self.letters))
        }
        self.match()
        self.letters = []
        self.list.setRowCount(0)
        self.display(-1)
        self.update_count()
        self.blocked.clear()
        pairs = [(row[:], f) for row, (f, _) in zip(self.rows, self.matches) if f]
        bad = len(self.rows) - len(pairs)
        self.blocked.setVisible(bad > 0)
        if bad:
            self.blocked.setText(f"{bad} 条异常已排除，请返回检查。")
        if not pairs:
            return
        subject = self.subject.text()
        if not self.body.toPlainText().strip():
            return warn(self, "邮件正文不能为空")
        if "{附件密码}" in subject:
            return warn(self, "邮件标题不能含附件密码")
        if "{附件密码}" in subject + self.body.toPlainText() and not self.attachment_pw:
            return warn(self, "请先在变量设置填写附件密码")
        html = self.body.toHtml()
        if "<img " in html.lower():
            return warn(self, "暂不支持正文内嵌图片，请删除图片后预览。")
        values = self.variables()

        def build(w):
            letters = []
            for row, file in pairs:
                if w.isInterruptionRequested():
                    return []
                letters.append(prepare(row, file, subject, html, values))
            return letters

        def fill(letters):
            self.origins = [m.key(self.date.text()) for m in letters]
            self.letters = [self.edits.get(k, m) for k, m in zip(self.origins, letters)]
            letters = self.letters
            with QSignalBlocker(self.list):
                self.list.setRowCount(len(letters))
                for i, m in enumerate(letters):
                    cell(
                        self.list,
                        i,
                        0,
                        m.org
                        + (" · 已修改" if self.origins[i] in self.edits else "")
                        + "\n"
                        + "; ".join(m.to),
                        previous.get(self.origins[i], True),
                    )
            self.list.setCurrentCell(0, 0)
            self.display(0)
            self.update_count()

        self.app.work("正在核对附件并生成预览", build, fill)

    def context(self):
        account = self.account.currentText()
        if not account:
            raise ValueError(
                self.local_message
                if self.mode == LOCAL and self.local_message
                else "请先在右上方连接并选择邮箱账户"
            )
        return self.mode, account, self.graphs.get(account)

    def create(self, go):
        mode, account, graph = self.context()
        selected = [self.letters[i] for i in checked(self.list)]
        if not selected:
            return
        month = self.date.text()
        if not confirm(
            self,
            f"在 {account} 创建 {len(selected)} 封草稿？",
            "此步骤会将邮件和附件保存到该邮箱的草稿箱，不会发送。",
            "创建草稿",
        ):
            return

        cfg, pw = self.app.split.cfg(), self.attachment_pw

        def run(w):
            failures = preflight(self.db, selected, month, cfg, pw, mode)
            if failures:
                self.db.log(
                    "创建草稿",
                    month + " " + " / ".join(failures),
                    "整批拦截",
                )
                return [], failures
            created = []
            with connect(mode, account, graph) as provider:
                for i, m in enumerate(selected):
                    if w.isInterruptionRequested():
                        break
                    w.update(i, m.org)
                    try:
                        created.append(self.db.create(provider, mode, month, m))
                        status = "已创建"
                    except Exception as e:  # noqa: BLE001 - isolate errors for this task or dialog
                        status = str(e)
                        failures.append(f"{m.org}  {e}")
                    self.db.log(
                        "创建草稿",
                        month + " " + m.org,
                        status,
                    )
            return created, failures

        def done(result):
            created, failures = result
            if go and created:
                self.tabs.setCurrentIndex(3)
                self.search.clear()
                self.filter.setCurrentIndex(0)
                self.populate(created)
            self.app.report(
                "草稿处理结果",
                len(selected),
                len(created),
                failures,
            )

        self.app.work(
            "创建 Outlook 草稿",
            run,
            done,
            len(selected),
        )

    def sending_page(self):
        self.current_keys = set()
        self.only_current = QCheckBox("仅看本次")
        self.only_current.hide()
        self.only_current.toggled.connect(self.apply_filter)
        self.filter = combo(["全部状态", READY, "检查失败", UNKNOWN, "已提交"])
        self.filter.setMinimumWidth(120)
        self.search = edit(hint="搜索组织或收件人")
        self.search.setMaximumWidth(200)
        self.send_month = month()
        self.send_month.dateChanged.connect(self.send_month_changed)
        self.send_month.setToolTip("查看此月份的发送记录")
        self.outbox = table(
            ["", "组织名称", "收件人 / 抄送人", "附件", "状态", "操作"],
            [43, 0, 0, 0, 95, 132],
        )
        self.outbox.horizontalHeader().setMinimumSectionSize(42)
        self.outbox.verticalHeader().setDefaultSectionSize(76)
        self.outbox.setWordWrap(True)
        self.outbox.itemChanged.connect(self.count_send)
        self.outbox.horizontalHeader().sectionClicked.connect(
            lambda c: self.choose_visible() if c == 0 else None
        )
        self.batch = btn(
            "批量发送",
            lambda: self.send(checked(self.outbox)),
            "primary",
            "paper-plane",
        )
        self.choose = QCheckBox("全选待发送")
        self.choose.clicked.connect(lambda enabled: self.choose_visible(enabled))
        self.selected = label("已选择 0 封")
        self.number = label("", "note")
        self.hint = label("", "note", True)
        self.filter.currentIndexChanged.connect(self.apply_filter)
        self.search.textChanged.connect(self.apply_filter)
        content = stack(
            box(
                label("发送列表", "heading"),
                self.send_month,
                self.number,
                self.only_current,
                None,
                self.filter,
                self.search,
            ),
            (self.outbox, 1),
            self.hint,
            label("各组织的邮件将独立发送，请核对收件人和附件。", "note", True),
            margins=(2, 15, 2, 15),
        )
        return page(
            content,
            self.choose,
            self.selected,
            btn("取消选择", lambda: self.choose_visible(False), "link"),
            None,
            btn("上一步", lambda: self.tabs.setCurrentIndex(2)),
            btn("检查所选", lambda: self.send(checked(self.outbox), True)),
            self.batch,
        )

    def send_month_changed(self):
        self.populate(month=self.send_month.text())

    def populate(self, focus=None, month=None):
        if not month:
            with QSignalBlocker(self.send_month):
                self.send_month.setDate(self.date.date())
        self.entries = self.db.drafts(
            self.mode,
            self.account.currentText(),
            self.send_month.text(),
        )
        if focus is not None:
            self.current_keys = set(focus)
        if not any(e["k"] in self.current_keys for e in self.entries):
            self.current_keys.clear()
        self.only_current.setVisible(bool(self.current_keys))
        with QSignalBlocker(self.only_current):
            if focus is not None or not self.current_keys:
                self.only_current.setChecked(bool(self.current_keys))
        t = self.outbox
        with QSignalBlocker(t):
            t.setRowCount(0)
            t.setRowCount(len(self.entries))
            for i, e in enumerate(self.entries):
                m = e["meta"]
                state = e["status"]
                eligible = state in [READY, "检查失败"]
                item = cell(t, i, 0, "", False if eligible else None)
                if not eligible:
                    item.setFlags(Qt.NoItemFlags)
                cell(t, i, 1, m["org"])
                cell(
                    t,
                    i,
                    2,
                    "; ".join(m["to"])
                    + ("\n抄送 " + "; ".join(m["cc"]) if m["cc"] else ""),
                )
                name = Path(m["file"]).name
                attach = cell(t, i, 3, "…" + name[-12:] if len(name) > 18 else name)
                attach.setToolTip(name)
                attach.setIcon(icon("file-excel", GREEN))
                cell(
                    t,
                    i,
                    4,
                    state,
                    color=GREEN
                    if state == "已提交"
                    else BLUE
                    if state == READY
                    else "#b54810",
                ).setToolTip(e["err"] or state)
                action = btn(
                    "发送",
                    lambda i=i: self.send([i]),
                    "link",
                )
                action.setEnabled(eligible)
                if state == UNKNOWN:
                    action = btn("核实", lambda e=e: self.resolve(e), "link")
                t.setCellWidget(
                    i,
                    5,
                    box(
                        btn("预览", lambda e=e: self.inspect(e), "link"), action, gap=0
                    ),
                )
        self.hint.setText(
            "仅显示本工具在当前账户、当前月份创建的草稿。已提交不代表送达。"
            if self.entries
            else "本月暂无记录。请先连接账户，并在「预览与创建」生成草稿。"
        )
        self.apply_filter()
        if focus:
            first = next(
                (i for i, e in enumerate(self.entries) if e["k"] in focus), None
            )
            if first is not None:
                self.outbox.scrollToItem(self.outbox.item(first, 1))

    def resolve(self, e):
        msg = e["meta"]
        detail = (
            msg["org"]
            + "\n"
            + e["err"]
            + "\n请在 Outlook 核实。仅在确认未发送、未排队且无重复草稿后解锁。"
        )
        if not confirm(self, "已确认此次操作没有成功？", detail, "确认未成功，解锁"):
            return
        if e["ref"]:
            self.db.state(e["k"], READY)
        else:
            with self.db.db() as db:
                db.execute(
                    "DELETE FROM drafts WHERE k=? AND status=?", (e["k"], UNKNOWN)
                )
        self.db.log("人工核实", msg["org"], "解锁")
        self.populate(month=e["month"])

    def inspect(self, e):
        m = e["meta"]

        def show(content):
            browser = QTextBrowser()
            browser.setOpenLinks(False)
            browser.setHtml(content)
            browser.setMinimumHeight(290)
            dialog(
                self,
                "邮件详情",
                stack(
                    label(m["subject"], "heading", True),
                    label(
                        "收件人  "
                        + "; ".join(m["to"])
                        + "\n抄送人  "
                        + ("; ".join(m["cc"]) or "—"),
                        "",
                        True,
                    ),
                    label("附件  " + Path(m["file"]).name, "", True),
                    browser,
                ),
                ok="关闭",
                width=700,
            )

        if not e["ref"] or (e["status"] == "已提交"):
            return show("请在 Outlook 中核实邮件。")
        mode, account, graph = self.context()

        def read(w):
            with connect(mode, account, graph) as provider:
                return provider.inspect(e["ref"])

        self.app.work("读取草稿", read, show)

    def apply_filter(self):
        n = 0
        with QSignalBlocker(self.outbox):
            for i, e in enumerate(self.entries):
                m = e["meta"]
                hide = (
                    self.filter.currentIndex() > 0
                    and self.filter.currentText() != e["status"]
                ) or self.search.text().lower() not in (
                    m["org"] + " ".join(m["to"] + m["cc"])
                ).lower()
                hide = hide or (
                    self.only_current.isChecked() and e["k"] not in self.current_keys
                )
                self.outbox.setRowHidden(i, hide)
                if hide and self.outbox.item(i, 0).checkState() == Qt.Checked:
                    self.outbox.item(i, 0).setCheckState(Qt.Unchecked)
                if not hide:
                    n += 1
        self.number.setText(f"共 {n} 封")
        self.count_send()

    def choose_visible(self, flag=None):
        if flag is None:
            flag = not self.choose.isChecked()
        select_all(self.outbox, flag)
        self.count_send()

    def count_send(self):
        count = len(checked(self.outbox))
        self.selected.setText(f"已选择 {count} 封")
        self.batch.setText(f"批量发送 ({count})")
        self.batch.setEnabled(count > 0)
        self.choose.setChecked(
            bool(count)
            and count
            == sum(
                not self.outbox.isRowHidden(i) and e["status"] in [READY, "检查失败"]
                for i, e in enumerate(self.entries)
            )
        )

    def send(self, ids, check_only=False):
        if not ids:
            return warn(self, "请先勾选待发送草稿")
        if not check_only and not self.db.sending_enabled:
            return warn(self, "请在系统设置开启发送权限并重新连接 Outlook。")
        mode, account, graph = self.context()
        entries = [self.entries[i] for i in ids]
        if any(e["account"] != account or e["mode"] != mode for e in entries):
            return warn(self, "账户已变化，请重新选择")
        info = QPlainTextEdit()
        info.setReadOnly(True)
        info.setPlainText(
            "\n\n".join(
                f"{n}. {m['org']} · {m['subject']}\n收件人  {'; '.join(m['to'])}\n抄送人  {'; '.join(m['cc']) or '—'}\n附件  {Path(m['file']).name}"
                for n, m in enumerate((e["meta"] for e in entries), 1)
            )
        )
        info.setMinimumHeight(215)
        if not check_only and not dialog(
            self,
            "确认发送",
            stack(
                label(f"从 {account} 发送 {len(ids)} 封独立邮件", "heading", True),
                info,
                label(
                    "确认后将提交给 Outlook。请再次核对收件人及工资附件。",
                    "note",
                    True,
                ),
            ),
            ("确认发送") + f" ({len(ids)})",
            650,
        ):
            return

        cfg, pw = self.app.split.cfg(), self.attachment_pw
        month = self.send_month.text()

        def run(w):
            ok = 0
            fails = []
            with connect(mode, account, graph) as provider:
                fails = preflight(self.db, entries, month, cfg, pw, mode, provider)
                if check_only:
                    return len(ids) - len(fails), fails
                if fails:
                    self.db.log(
                        "发送邮件",
                        month + " " + " / ".join(fails),
                        "整批拦截",
                    )
                    return 0, fails
                for i, e in enumerate(entries):
                    if w.isInterruptionRequested():
                        break
                    org = e["meta"]["org"]
                    w.update(i, org)
                    try:
                        self.db.deliver(provider, e)
                        status = "已提交"
                        ok += 1
                    except Exception as ex:  # noqa: BLE001 - surface provider errors per message
                        status = str(ex)
                        fails.append(org + "  " + status)
                    self.db.log(
                        "发送邮件",
                        month + " " + org,
                        status,
                    )
            return ok, fails

        def done(result):
            if check_only:
                return self.app.report("完整性检查（未发送）", len(ids), *result)
            self.populate(month=self.send_month.text())
            self.app.report("邮件提交结果", len(ids), *result)

        self.app.work(
            "检查所选草稿" if check_only else "完整性检查与提交",
            run,
            done,
            len(ids),
        )
