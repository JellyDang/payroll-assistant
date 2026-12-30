import csv
import sys
import traceback
from pathlib import Path

from PySide6.QtCore import QLockFile, QSize, QStandardPaths, Qt, QTemporaryDir, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QFont, QPalette
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFrame,
    QMainWindow,
    QMessageBox,
    QProgressDialog,
    QStackedWidget,
    QVBoxLayout,
)

import updates
from mail import GRAPH, LOCAL, Store
from mail_ui import Mail
from payroll_ui import Payroll
from split import Split
from widgets import (
    BLUE,
    CSS,
    INK,
    Worker,
    box,
    btn,
    cell,
    chooser,
    combo,
    confirm,
    edit,
    form,
    icon,
    label,
    line,
    logo,
    logo_pixmap,
    page,
    stack,
    table,
    warn,
)


class Main(QMainWindow):
    def __init__(self, db):
        super().__init__()
        self.db = db
        self.job = None
        self.setWindowTitle("薪酬助手")
        self.setMinimumSize(820, 560)
        self.nav = QButtonGroup(self)
        self.pages = QStackedWidget()
        self.brand = label("薪酬助手", "brand")
        self.mark = label("")
        mark = logo_pixmap(80)
        mark.setDevicePixelRatio(2)
        self.mark.setPixmap(mark)
        self.links = [
            "薪酬拆表",
            "邮件发送",
            "执行记录",
            "系统设置",
            "工作空间",
            "薪酬核算",
        ]
        self.glyphs = [
            "table",
            "envelope",
            "clipboard-list",
            "cog",
            "folder-open",
            "calculator",
        ]
        for i, title in enumerate(self.links):
            b = btn(title, lambda n=i: self.show_page(n), "nav", tip=title)
            b.setIconSize(QSize(19, 19))
            b.setCheckable(True)
            self.nav.addButton(b, i)
        self.side = QFrame()
        self.side.setObjectName("side")
        nav = QVBoxLayout(self.side)
        nav.setContentsMargins(10, 18, 10, 20)
        nav.setSpacing(8)
        nav.addWidget(box(self.mark, self.brand, None, margins=(4, 0, 0, 0)))
        nav.addSpacing(17)
        for i in (4, 5, 0, 1, 2):
            nav.addWidget(self.nav.button(i))
        nav.addStretch()
        nav.addWidget(self.nav.button(3))
        workspace = self.workspace_page()
        self.payroll = Payroll(self)
        self.split = Split(self)
        self.mail = Mail(self)
        for w in [
            self.split,
            self.mail,
            self.history_page(),
            self.settings_page(),
            workspace,
            self.payroll,
        ]:
            self.pages.addWidget(w)
        self.setCentralWidget(box(self.side, (self.pages, 1), gap=8))
        self.show_page(0)
        self.resize(*db.get("window", [1240, 800]))
        size = QApplication.primaryScreen().availableGeometry()
        if QApplication.platformName() != "offscreen":
            self.resize(
                min(size.width() - 20, self.width()),
                min(size.height() - 40, self.height()),
            )

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if hasattr(self, "side"):
            compact = self.width() < 1100
            self.side.setFixedWidth(68 if compact else 193)
            self.brand.setVisible(not compact)
            for i, name in enumerate(self.links):
                self.nav.button(i).setText("" if compact else "  " + name)
            if hasattr(self, "mail"):
                g = self.mail.outbox
                g.setColumnWidth(0, 44)
                g.setColumnWidth(4, 90)
                g.setColumnWidth(5, 120)
                self.mail.preview_split.setSizes(
                    [int(self.width() * 0.235), int(self.width() * 0.59)]
                )

    def show_page(self, i):
        self.nav.button(i).setChecked(True)
        self.pages.setCurrentIndex(i)
        for j, g in enumerate(self.glyphs):
            self.nav.button(j).setIcon(icon(g, BLUE if i == j else INK))
        if i == 0:
            self.split.refresh_months()
        if i == 1:
            self.mail.sync_output()
        if i == 2:
            self.refresh_history()
        if i == 3:
            self.load_settings()

    def workspace_page(self):
        self.workspace = edit(self.db.get("workspace", ""), "选择或拖入工作空间文件夹")
        self.workspace.textChanged.connect(lambda path: self.db.put("workspace", path))

        self.workspace_template = edit(hint="选择或拖入工资表模板（.xlsx）")
        self.workspace_contacts = edit(hint="选择或拖入收件人配置文件（.xlsx）")

        def path_row(field):
            directory = field is self.workspace
            field.setReadOnly(True)
            choose = chooser(
                field,
                directory,
                can_open=True,
                workspace=None if directory else self.workspace,
            )
            if directory:
                choose.setText("选择文件夹")
            choose.setFixedWidth(106)
            row = box((field, 1), choose)
            row.setMaximumWidth(746)
            return row

        return stack(
            label("工作空间", "title"),
            line(),
            6,
            form(
                [
                    ("工作空间", path_row(self.workspace)),
                    ("模板", path_row(self.workspace_template)),
                    ("收件人配置", path_row(self.workspace_contacts)),
                ]
            ),
            None,
            margins=(9, 8, 9, 0),
        )

    def history_page(self):
        self.logs = table(["执行时间", "任务", "明细", "结果"], [177, 128, 0, 180])
        self.kind = combo(["全部任务", "拆表", "创建草稿", "发送邮件"])
        self.period = combo(["全部月份"])
        self.kind.currentIndexChanged.connect(self.refresh_history)
        self.period.currentIndexChanged.connect(self.refresh_history)
        self.logfilter = edit(hint="搜索月份、组织、任务或结果")
        self.logfilter.textChanged.connect(self.refresh_history)
        return stack(
            box(
                label("执行记录", "title"),
                None,
                self.kind,
                self.period,
                self.logfilter,
                btn("刷新", self.refresh_history),
            ),
            line(),
            (self.logs, 1),
            box(
                label("显示最近 2000 条操作，悬停查看详情。", "note", True),
                None,
                btn("清空记录", self.clear_history),
                btn("导出记录", self.export_history),
            ),
            margins=(10, 16, 18, 18),
        )

    def refresh_history(self):
        records = [
            (at, "拆表" if kind == "工资表拆分" else kind, detail, status)
            for at, kind, detail, status in self.db.records()
        ]
        for value in sorted({r[0][:7] for r in records}, reverse=True):
            if self.period.findText(value) < 0:
                self.period.addItem(value)
        self.hist = [
            r
            for r in records
            if (not self.kind.currentIndex() or self.kind.currentText() in r[1])
            and (
                not self.period.currentIndex()
                or r[0].startswith(self.period.currentText())
            )
            if self.logfilter.text().lower() in " ".join(r).lower()
        ]
        self.logs.setRowCount(len(self.hist))
        for i, row in enumerate(self.hist):
            for j, s in enumerate(row):
                cell(self.logs, i, j, s)

    def clear_history(self):
        if confirm(self, "清空全部执行记录？", "保留草稿与发送状态。"):
            with self.db.db() as db:
                db.execute("DELETE FROM history")
            self.refresh_history()

    def export_history(self):
        path = QFileDialog.getSaveFileName(
            self, "导出记录", "执行记录.csv", "CSV (*.csv)"
        )[0]
        if path:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["执行时间", "任务", "明细", "结果"])
                for row in self.hist:
                    writer.writerow(
                        [
                            (
                                "'" + v
                                if v.lstrip().startswith(("=", "-", "@", "+"))
                                else v
                            )
                            for v in row
                        ]
                    )

    def settings_page(self):
        self.mode = combo([LOCAL, GRAPH])
        self.client = edit(hint="Microsoft Entra 应用程序（客户端）ID")
        self.tenant = edit("common", "公共租户 common 或组织租户 ID")
        self.sending = QCheckBox("允许发送邮件（仍需逐次确认）")
        self.graph_fields = stack(
            form([("客户端 ID", self.client), ("租户 ID", self.tenant)]),
            label(
                "使用桌面应用登录，重定向地址为 http://localhost。需要 User.Read、Mail.ReadWrite，开启发送时另需 Mail.Send。登录信息仅保留在本次会话。",
                "note",
                True,
            ),
        )
        self.mode.currentTextChanged.connect(
            lambda s: self.graph_fields.setVisible(s == GRAPH)
        )
        self.advanced = btn("高级设置  ▾", lambda: None, "link")
        self.advanced.setCheckable(True)
        self.advanced_panel = stack(form([("接入方式", self.mode)]), self.graph_fields)
        self.advanced.toggled.connect(self.advanced_panel.setVisible)
        self.advanced_panel.hide()
        self.connection = label("", "note", True)
        self.connect_button = btn(
            "检测邮箱", lambda: self.save_settings(True), "primary"
        )
        self.mode.currentTextChanged.connect(self.mode_changed)
        self.saved = label("", "note", True)
        self.update_status = label("", "note", True)
        self.update_button = btn("检查更新", self.check_updates)
        self.release_link = btn(
            "版本记录", lambda: QDesktopServices.openUrl(QUrl(updates.RELEASES)), "link"
        )
        panel = stack(
            label("Outlook 账户", "heading"),
            box((self.connection, 1), self.sending),
            box(self.connect_button, btn("断开连接", self.disconnect), (self.saved, 1)),
            box(self.advanced, None),
            self.advanced_panel,
            line(),
            label("软件更新", "heading"),
            box(
                label(f"当前版本  v{updates.VERSION}"),
                None,
                self.release_link,
                self.update_button,
            ),
            self.update_status,
            None,
            margins=(2, 12, 10, 15),
        )
        return stack(
            label("系统设置", "title"),
            line(),
            (page(panel, None, btn("保存设置", self.save_settings, "primary")), 1),
            margins=(10, 16, 14, 0),
        )

    def check_updates(self):
        self.update_status.clear()

        def checked(release):
            if not release:
                self.update_status.setText("已是最新版本")
                return
            info = f"发现新版本 {release.tag}（{release.size / 1048576:.1f} MB）"
            self.update_status.setText(info)
            if not confirm(
                self, info, release.notes or "从 GitHub 下载并校验安装包。", "下载更新"
            ):
                return
            folder = (
                Path(QStandardPaths.writableLocation(QStandardPaths.CacheLocation))
                / "updates"
            )

            def downloaded(path):
                if not path:
                    self.update_status.setText("已取消下载")
                    return
                self.update_status.setText(f"校验通过，安装包已保存至 {path}")
                tip = (
                    "将薪酬助手拖入应用程序文件夹并替换旧版。"
                    if path.suffix == ".dmg"
                    else "按安装向导完成升级。"
                )
                if confirm(
                    self,
                    "打开安装包并退出薪酬助手？",
                    "请先保存正在编辑的内容。" + tip,
                    "打开并退出",
                ):
                    if QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
                        self.close()
                    else:
                        warn(self, f"请手动打开安装包：{path}")

            self.work(
                "正在下载更新",
                lambda worker: updates.download(release, folder, worker),
                downloaded,
                100,
            )

        self.work("正在检查更新", lambda worker: updates.check(), checked)

    def mode_changed(self, mode):
        self.connection.setText("本地 Outlook" if mode == LOCAL else GRAPH)
        self.connect_button.setText("检测邮箱" if mode == LOCAL else "保存并连接邮箱")

    def load_settings(self):
        self.advanced.setChecked(False)
        self.mode_changed(self.mail.mode)
        self.mode.setCurrentText(self.mail.mode)
        self.graph_fields.setVisible(self.mail.mode == GRAPH)
        self.client.setText(self.db.get("client", ""))
        self.tenant.setText(self.db.get("tenant", "common"))
        self.sending.setChecked(self.db.sending_enabled)
        self.saved.setText(
            self.mail.account.currentText() or self.mail.local_message or "未连接"
        )

    def disconnect(self):
        self.mail.local_message = ""
        self.mail.graphs.clear()
        self.mail.classic = []
        self.mail.refresh_accounts()
        self.saved.setText("未连接")

    def save_settings(self, login=False):
        opts = {
            "mode": self.mode.currentText(),
            "client": self.client.text().strip(),
            "tenant": self.tenant.text().strip() or "common",
            "sending": self.sending.isChecked(),
        }
        if opts["mode"] == GRAPH and not opts["client"]:
            return warn(self, "请在高级设置填写 Microsoft 客户端 ID。")
        if self.mail.mode != opts["mode"] or (
            opts["mode"] == GRAPH and any(self.db.get(k) != v for k, v in opts.items())
        ):
            self.mail.detected = False
            self.disconnect()
        self.mail.mode = opts["mode"]
        self.mail.account_change()
        for k, v in opts.items():
            self.db.put(k, v)
        self.saved.setText(
            self.mail.account.currentText() or self.mail.local_message or "设置已保存"
        )
        if self.mail.tabs.currentIndex() == 2:
            self.mail.tabs.setCurrentIndex(1)
        if login:
            if self.mail.mode == GRAPH:
                self.show_page(1)
            self.mail.login()

    def work(self, title, fn, done, total=0):
        if self.job:
            raise ValueError("请等待当前任务结束")
        job = Worker(fn)
        self.job = job
        progress = QProgressDialog(title, "停止", 0, total, self)
        progress.setWindowTitle("薪酬助手")
        progress.setWindowModality(Qt.ApplicationModal)
        progress.setMinimumDuration(0)
        progress.setAutoClose(False)
        progress.setAutoReset(False)
        progress.setMinimumWidth(460)
        if not total:
            progress.setCancelButton(None)
        progress.canceled.connect(job.requestInterruption)
        self.centralWidget().setEnabled(False)

        def update(n, text):
            progress.setLabelText(f"{title}   {n + 1}/{total}\n{text}")
            progress.setValue(n)

        def finished():
            progress.close()
            progress.deleteLater()
            self.centralWidget().setEnabled(True)
            self.job = None
            job.deleteLater()
            if job.error:
                warn(self, job.error)
            else:
                done(job.result)

        job.progress.connect(update, Qt.QueuedConnection)
        job.finished.connect(finished, Qt.QueuedConnection)
        progress.show()
        job.start()

    def report(self, title, total, ok, failures):
        m = QMessageBox(self)
        m.setWindowTitle(title)
        m.setTextFormat(Qt.PlainText)
        m.setText(f"{title}    成功 {ok} / {total}")
        if failures:
            m.setInformativeText("\n".join(failures[:4]))
            m.setDetailedText("\n".join(failures))
        m.addButton("完成", QMessageBox.AcceptRole)
        m.exec()

    def persist(self):
        self.db.put("window", [self.width(), self.height()])
        self.db.put("split", self.split.cfg())
        self.db.put("mail", self.mail.cfg())
        if self.mail.account.currentText():
            self.db.put("account", self.mail.account.currentText())

    def closeEvent(self, e):
        if self.job:
            e.ignore()
            return
        self.persist()
        e.accept()


def setup():
    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("薪酬助手")
    app.setApplicationVersion(updates.VERSION)
    app.setStyle("Fusion")
    font = QFont("PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI")
    font.setPixelSize(15)
    app.setFont(font)
    palette = QPalette()
    for role, col in [
        (QPalette.Window, "#ffffff"),
        (QPalette.Base, "#ffffff"),
        (QPalette.Text, INK),
        (QPalette.Button, "#ffffff"),
        (QPalette.ButtonText, INK),
        (QPalette.WindowText, INK),
        (QPalette.Highlight, BLUE),
        (QPalette.HighlightedText, "#ffffff"),
        (QPalette.PlaceholderText, "#8993a7"),
    ]:
        palette.setColor(role, QColor(col))
    app.setPalette(palette)
    app.icons = QTemporaryDir()
    arrow = app.icons.filePath("arrow.png")
    check = app.icons.filePath("check.png")
    icon("chevron-down", "#47556e").pixmap(24, 24).save(arrow)
    icon("check", "white").pixmap(26, 26).save(check)
    app.setStyleSheet(
        CSS
        + f"""
    QComboBox::down-arrow,QDateEdit::down-arrow,QDateTimeEdit::down-arrow {{image:url('{arrow}');height:11px;width:11px;}}
    QCheckBox::indicator,QTableWidget::indicator {{width:15px;height:15px;border:1px solid #96a2b6;background:white;border-radius:3px;}}
    QCheckBox::indicator:checked,QTableWidget::indicator:checked {{image:url('{check}');background:#1955fa;border-color:#1955fa;}}
    """
    )
    app.setWindowIcon(logo())
    return app


def main():
    app = setup()

    def exception(typ, exc, tb):
        if sys.stderr:
            traceback.print_exception(typ, exc, tb)
        warn(app.activeWindow(), str(exc) or typ.__name__)

    sys.excepthook = exception
    if "--smoke-test" in sys.argv:
        import tempfile

        import msal
        from PySide6.QtCore import QTimer

        from workbooks import Workbook, encode, plain

        if sys.platform == "win32":
            import importlib

            for module in ("win32com.client", "pythoncom"):
                importlib.import_module(module)
        with tempfile.TemporaryDirectory() as td:
            w = Main(Store(Path(td) / "smoke.sqlite"))
            w.show()
            for i in range(w.pages.count()):
                w.show_page(i)
                app.processEvents()
            if not plain(encode(Workbook(), "demo"), "demo").startswith(b"PK"):
                raise RuntimeError("Excel smoke test failed")
            QTimer.singleShot(120, w.close)
            app.exec()
            print("PayrollAssistant smoke test passed", msal.__version__)
        return
    root = Path(QStandardPaths.writableLocation(QStandardPaths.AppLocalDataLocation))
    root.mkdir(exist_ok=True, parents=True, mode=0o700)
    lock = QLockFile(str(root / "run.lock"))
    lock.setStaleLockTime(0)
    if not lock.tryLock(100):
        warn(None, "薪酬助手已在运行，请切换到已有窗口。")
        return
    w = Main(Store(root / "local.sqlite"))
    w.show()
    app.exec()


if __name__ == "__main__":
    main()
