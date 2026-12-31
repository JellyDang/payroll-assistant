import os
import time
from io import BytesIO
from pathlib import Path

import pytest

os.environ["QT_QPA_PLATFORM"] = "offscreen"
from openpyxl import Workbook, load_workbook
from PySide6.QtCore import Qt

import app
import mail
import mail_ui
import split
import workbooks as wb
from widgets import checked


@pytest.fixture(autouse=True)
def offline(monkeypatch):
    import mac_outlook

    def forbidden(*args, **kwargs):
        pytest.fail("禁止外部连接")

    for obj, key in [
        (mail_ui, "scan_local"),
        (mail, "scan_local"),
        (mail, "Classic"),
        (mail.Graph, "login"),
        (mail.requests.Session, "request"),
        (mac_outlook, "invoke"),
    ]:
        monkeypatch.setattr(obj, key, forbidden)


@pytest.fixture(scope="session")
def qt():
    return app.setup()


@pytest.fixture
def sample(tmp_path):
    src = tmp_path / "工资表.xlsx"
    tpl = tmp_path / "模板.xlsx"
    book = Workbook()
    s = book.active
    s["D3"] = "中心"
    s["E3"] = "部门"
    s["AH3"] = "分管领导"
    book.save(tpl)
    for i, (center, dept, lead) in enumerate(
        [
            ("华北中心", "北京销售部", "甲"),
            ("华北中心", "天津销售部", "甲"),
            ("华南中心", "广东销售部", "乙"),
            ("华东中心", "江苏销售部", "丙"),
            ("华北中心", "北京销售部", "甲"),
        ],
        5,
    ):
        s.cell(i, 2, i)
        s.cell(i, 4, center)
        s.cell(i, 5, dept)
        s.cell(i, 34, lead)
        s.cell(i, 19, 500.25 + i)
        s.cell(i, 22, 1000 + i)
    src.write_bytes(wb.encode(book, "demo"))
    return {
        "input": str(src),
        "template": str(tpl),
        "dest": str(tmp_path / "拆分结果"),
        "keys": ["D", "E"],
        "first": "B",
        "last": "W",
        "start": 5,
        "end": 0,
        "sep": "-",
        "pattern": wb.DEFAULT_PATTERN,
        "month": "2026年12月",
        "borders": True,
        "policy": "跳过",
        "write": 5,
        "wcol": "B",
        "encrypt": True,
        "same": True,
        "method": 0,
    }


def configured_store(path):
    from PySide6.QtCore import QDate

    from payroll import DEFAULT

    db = mail.Store(path)
    year = QDate.currentDate().year()
    keys = [f"{year}-01", f"{year}-12"]
    db.put("payroll", {"latest":keys[-1], "months":{k:{**DEFAULT,"month":k} for k in keys}})
    return db


def test_first_sheets_and_template_password(qt, tmp_path, sample, monkeypatch):
    for key, password in [("input", "demo"), ("template", "tpl-secret")]:
        path = Path(sample[key])
        book = load_workbook(BytesIO(wb.plain(path.read_bytes(), "demo")))
        book.create_sheet("第二张")
        book.active = 1
        path.write_bytes(wb.encode(book, password))
    w = app.Main(configured_store(tmp_path / "db"))
    s = w.split
    s.restore(sample | {"sheet": "第二张", "tsheet": "第二张"})
    assert not {"sheet", "tsheet"} & s.cfg().keys()
    s.pw.setText("demo")
    replies = iter([("", False), ("wrong", True), ("tpl-secret", True)])
    prompts = []

    def ask(parent, title, prompt, mode):
        prompts.append(prompt)
        assert mode == split.QLineEdit.Password
        return next(replies)

    monkeypatch.setattr(split.QInputDialog, "getText", ask)
    monkeypatch.setattr(w, "work", lambda title, fn, done: done(fn(None)))
    s.preview()
    assert not s.groups and not s.runbtn.isEnabled()
    s.preview()
    assert len(prompts) == 3 and "错误" in prompts[-1]
    assert len(s.groups) == 4
    book = load_workbook(
        BytesIO(wb.template_xml.render(s.raw, s.groups[0].rows, sample))
    )
    sheet = book.active
    assert book.sheetnames == ["Sheet"] and sheet["D3"].value == "中心"
    Path(sample["template"]).write_bytes(s.raw)
    s.preview(refresh=True)
    assert len(prompts) == 3 and len(s.groups) == 4
    w.close()


def test_roundtrip(sample):
    groups, temp = wb.read_groups(sample, "demo", "")
    assert [len(g.rows) for g in groups] == [2, 1, 1, 1]
    path = Path(wb.write_group(groups[0], temp, sample, "new"))
    assert wb.write_group(groups[0], temp, sample, "new") == "已跳过"
    with pytest.raises(ValueError):
        wb.plain(path.read_bytes(), "wrong")
    sh = load_workbook(BytesIO(wb.plain(path.read_bytes(), "new"))).active
    assert (
        sh["V6"].value == 1009
        and sh["E5"].value == "北京销售部"
        and sh["B7"].value is None
        and sh["AH5"].value is None
    )
    for row in sh["B5:W6"]:
        for cell in row:
            assert all(
                getattr(cell.border, side).style == "thin"
                for side in ("left", "right", "top", "bottom")
            )
    for coord in ("A5", "B7", "X6"):
        assert sh[coord].border.left.style is None


def test_groups(sample):
    with pytest.raises(ValueError):
        wb.read_groups(sample, "wrong", "")
    groups, _ = wb.read_groups(sample | {"keys": ["D", "AH"]}, "demo", "")
    assert (
        len(groups) == 4
        and groups[0].org == "华北中心-北京销售部"
        and len(groups[0].rows) == 2
    )
    groups, _ = wb.read_groups(sample | {"first": "E", "employee": ""}, "demo", "")
    assert groups[0].org == "华北中心-北京销售部"
    assert groups[0].rows[0][0] == "北京销售部"
    with pytest.raises(ValueError, match="起止行、列"):
        wb.read_groups(sample | {"first": "X"}, "demo", "")
    with pytest.raises(ValueError):
        wb.read_groups(sample | {"pattern": "{年月}.xlsx"}, "demo", "")


def test_template(sample):
    original = Path("../config/template.xlsx")
    if not original.exists():
        pytest.skip("external template")
    raw = original.read_bytes()
    path = wb.write_group(
        wb.Group(
            "test", (), [[1, 2, "示例中心", "示例部门"] + [100] * 18], "check.xlsx"
        ),
        raw,
        sample,
        "",
    )
    out = load_workbook(path).active
    assert out["D5"].value == "示例中心" and out["D3"].value == "中心"
    from zipfile import ZipFile

    with ZipFile(original) as src, ZipFile(path) as dst:
        assert set(src.namelist()) == set(dst.namelist())
        assert [
            name for name in src.namelist() if src.read(name) != dst.read(name)
        ] == ["xl/styles.xml", "xl/worksheets/sheet1.xml"]
    template_sheet = load_workbook(original).active
    assert out["I5"].number_format == template_sheet["I5"].number_format
    for address, column in [("S5", "R"), ("V5", "V")]:
        assert (
            out[address].number_format
            == template_sheet.column_dimensions[column].number_format
        )
        assert out[address].alignment.horizontal == "center"


def test_match(tmp_path):
    row = ["华北-北京", "a@example.com；b@example.com", "cc@example.com", ""]
    (tmp_path / "2025年2月-销售组织薪酬-华北-北京.xlsx").write_bytes(b"fake")
    assert not mail.match_files([row], {})[0][0]
    assert mail.addresses(row[1]) == ["a@example.com", "b@example.com"]
    with pytest.raises(ValueError):
        mail.addresses("nan")
    with pytest.raises(ValueError):
        wb.filename("../data", {})
    with pytest.raises(ValueError):
        mail.render("{未知}", {})
    assert mail.render("{组织}", {"组织": "A&B"}, True) == "A&amp;B"
    wb.export_contacts(tmp_path / "list.xlsx", [row])
    assert wb.import_contacts(tmp_path / "list.xlsx") == [row[:3]]


class Fake:
    account = "hr@example.com"

    def __init__(self):
        self.created = []
        self.sent = []

    def create(self, msg):
        self.created.append(msg)
        return {"id": len(self.created)}

    def inspect(self, ref):
        return self.created[ref["id"] - 1].body

    def send(self, ref):
        self.sent.append(ref["id"])


def test_idempotent(tmp_path):
    provider = Fake()
    db = mail.Store(tmp_path / "x.db")
    file = tmp_path / "zz.xlsx"
    file.write_bytes(b"test")
    msg = mail.prepare(
        ["x", "test@example.com", "", ""], file, "{年月}", "b", {"年月": "test"}
    )
    db.create(provider, mail.GRAPH, "test", msg)
    with pytest.raises(ValueError):
        db.create(provider, mail.GRAPH, "test", msg)
    e = db.drafts(mail.GRAPH, provider.account, "test")[0]
    db.deliver(provider, e)
    with pytest.raises(ValueError):
        db.deliver(provider, e)
    assert provider.sent == [1]
    file.write_bytes(b"edited")
    with pytest.raises(ValueError):
        msg.data()


def test_uncertain(tmp_path):
    db = mail.Store(tmp_path / "x.db")
    provider = Fake()
    file = tmp_path / "f.xlsx"
    file.write_bytes(b"hi")
    letter = mail.prepare(["a", "a@example.com", "", ""], file, "s", "b", {})
    db.create(provider, mail.GRAPH, "m", letter)

    def drafts():
        return db.drafts(mail.GRAPH, provider.account, "m")

    provider.send = lambda ref: (_ for _ in ()).throw(TimeoutError())
    with pytest.raises(TimeoutError):
        db.deliver(provider, drafts()[0])
    assert drafts()[0]["status"] == mail.UNKNOWN
    with pytest.raises(ValueError):
        db.deliver(provider, drafts()[0])


def test_ui(qt, tmp_path, sample, monkeypatch):
    w = app.Main(configured_store(tmp_path / "db"))
    w.show()
    assert w.db.sending_enabled
    errors = []
    for mod in [app, mail_ui, split]:
        monkeypatch.setattr(mod, "warn", lambda w, s: errors.append(s))

    def wait():
        deadline = time.monotonic() + 12
        while w.job and time.monotonic() < deadline:
            qt.processEvents()
            time.sleep(0.01)
        qt.processEvents()
        assert w.job is None
        assert not errors

    def snap(name):
        for width, height in [(1440, 900), (1024, 680), (860, 600)]:
            w.resize(width, height)
            qt.processEvents()
            if name == "preview":
                assert (
                    m.preview_fields.layout().labelForField(m.attachment).text()
                    == "附件"
                )
                assert m.attachment.x() == m.copy_to.x()
                assert m.attachment.isVisible()
                if width == 1440:
                    assert m.attachment.text() == Path(m.letters[0].file).name
            if os.getenv("SHOTS"):
                w.grab().save(f"build/{name}{width}.png")

    reports = []
    monkeypatch.setattr(w, "report", lambda *args: reports.append(args))
    monkeypatch.setattr(
        split, "confirm", lambda *args: pytest.fail("拆分不应弹出确认框"), raising=False
    )
    s = w.split
    from PySide6.QtWidgets import QPushButton

    assert "公式重算" not in [b.text() for b in s.findChildren(QPushButton)]
    m = w.mail
    s.restore(sample | {"method": 1, "keys": ["D", "AH"], "pattern": "{分管领导}.xlsx"})
    assert "keys" not in s.cfg() and "method" not in s.cfg()
    assert wb.active_rule(s.cfg())["cases"][0]["pattern"] == wb.DEFAULT_PATTERN
    s.pw.setText("demo")
    s.preview()
    wait()
    assert len(checked(s.grid)) == 4
    assert [s.grid.item(0, j).text() for j in range(2, 6)] == [
        "2",
        "1,014.50",
        "2,014.00",
        s.groups[0].name,
    ]
    s.options.update(performance_pay="V", monthly_pay="")
    s.preview(refresh=True)
    wait()
    assert [s.grid.item(0, j).text() for j in (3, 4)] == ["2,014.00", "—"]
    s.options.update(performance_pay="S", monthly_pay="V")
    s.grid.item(1, 0).setCheckState(Qt.Unchecked)
    s.find.setText("北京")
    s.refresh_button.click()
    wait()
    assert s.find.text() == "北京" and checked(s.grid) == [0]
    s.find.clear()
    assert checked(s.grid) == [0, 2, 3]
    s.grid.item(1, 0).setCheckState(Qt.Checked)
    snap("split")
    s.runbtn.click()
    wait()
    snap("audit")
    assert [s.grid.item(0, j).text() for j in (3, 4, 6)] == [
        "1,014.50",
        "2,014.00",
        "核对通过",
    ]
    assert len(s.generated) == 4
    assert {
        org: r["path"] for org, r in w.db.split_results(s.date.text()).items()
    } == s.generated
    expected = Path(sample["input"]).parent / s.date.date().toString("yyyyMM")
    assert all(Path(path).parent == expected for path in s.generated.values())
    provider = Fake()
    m.mode = mail.GRAPH
    m.graphs[provider.account] = provider
    m.refresh_accounts(provider.account)
    m.rows = [
        [g.org, suffix + "@example.com", "lead@example.com" if i < 2 else ""]
        for i, (g, suffix) in enumerate(zip(s.groups, ["bj", "tj", "gd", "js"]))
    ]
    wb.export_contacts(tmp_path / "收件人配置.xlsx", m.rows)
    m.contact_file.setText(str(tmp_path / "收件人配置.xlsx"))
    s.jump()
    wait()
    snap("contacts")
    m.tabs.setCurrentIndex(1)
    snap("body")
    m.tabs.setCurrentIndex(2)
    wait()
    assert len(m.letters) == 4 and "北京销售部" in m.letters[0].body
    m.title.setText("独立修改")
    m.address.setText("edited@example.invalid")
    m.copy_to.setText("copy@example.invalid")
    m.view.setPlainText("核对工资明细")
    m.list.setCurrentCell(1, 0)
    assert m.title.text() != "独立修改"
    m.tabs.setCurrentIndex(1)
    m.tabs.setCurrentIndex(2)
    wait()
    assert m.title.text() == "独立修改" and m.view.toPlainText() == "核对工资明细"
    snap("preview")
    monkeypatch.setattr(mail_ui, "confirm", lambda *args: True)
    m.create(True)
    wait()
    assert (
        len(provider.created) == 4 and not provider.sent and checked(m.outbox) == []
    ), reports
    assert provider.created[0].to == ["edited@example.invalid"] and provider.created[
        0
    ].cc == ["copy@example.invalid"]
    m.outbox.item(0, 0).setCheckState(Qt.Checked)
    m.outbox.item(1, 0).setCheckState(Qt.Checked)
    snap("send")
    m.send_month.setCurrentIndex(1)
    assert not m.entries and not m.outbox.rowCount()
    m.send_month.setCurrentIndex(0)
    assert len(m.entries) == 4 and checked(m.outbox) == []
    monkeypatch.setattr(mail_ui, "dialog", lambda *args, **kwargs: False)
    m.send([0, 1], check_only=True)
    wait()
    assert reports[-1][2] == 2 and not provider.sent
    m.send([0])
    assert not provider.sent
    monkeypatch.setattr(mail_ui, "dialog", lambda *args, **kwargs: True)
    m.populate([m.entries[1]["k"]])
    m.choose_visible(True)
    assert checked(m.outbox) == [1]
    m.only_current.setChecked(False)
    m.search.setText("天津")
    m.choose_visible(True)
    assert checked(m.outbox) == [1]
    m.search.clear()
    m.send([0])
    wait()
    assert provider.sent == [1]
    assert m.entries[0]["meta"]["org"] == "华北中心-北京销售部"
    path = Path(m.entries[2]["meta"]["file"])
    original = path.read_bytes()
    path.write_bytes(b"changed")
    m.send([1, 2])
    wait()
    assert provider.sent == [1] and "变化" in str(reports[-1])
    path.write_bytes(original)
    m.send([1, 2])
    wait()
    assert provider.sent == [1, 2, 3]
    m.choose_visible(True)
    assert checked(m.outbox) == [3]
    m.send([3])
    wait()
    assert provider.sent == [1, 2, 3, 4]
    w.show_page(2)
    snap("history")
    w.show_page(3)
    snap("settings")
    w.close()


def test_graph_envelope_and_change_checks(tmp_path):
    path = tmp_path / "北京.xlsx"
    path.write_bytes(b"sample")
    msg = mail.prepare(
        ["北京", "a@example.com;b@example.com", "c@example.com", ""],
        path,
        "{组织名称}",
        "<p>{组织名称}</p>",
        {},
    )
    calls = []
    remote = {
        "isDraft": True,
        "changeKey": "v1",
        "hasAttachments": True,
        "body": {"content": "abc"},
    }

    def call(method, route, **kw):
        calls.append((method, route, kw))
        if method == "GET":
            return remote
        return {"id": "draft/1", "changeKey": "v1"}

    api = mail.Graph()
    api.account = "hr@example.com"
    api.call = call
    db = mail.Store(tmp_path / "db")
    db.create(api, mail.GRAPH, "Month", msg)
    assert len(calls) == 1 and calls[0][:2] == ("POST", "/messages")
    payload = calls[0][2]["json"]
    assert len(payload["toRecipients"]) == 2
    assert payload["ccRecipients"][0]["emailAddress"]["address"] == "c@example.com"
    assert payload["attachments"][0]["contentBytes"] == "c2FtcGxl"
    draft = db.drafts(mail.GRAPH, api.account, "Month")[0]
    remote["changeKey"] = "v2"
    with pytest.raises(ValueError):
        db.deliver(api, draft)
    assert calls[-1][0] == "GET"
    remote["changeKey"] = "v1"
    db.deliver(api, draft)
    assert calls[-1][:2] == ("POST", "/messages/draft%2F1/send")


def test_wrong_account(tmp_path):
    provider = Fake()
    db = mail.Store(tmp_path / "data")
    file = tmp_path / "p.xlsx"
    file.write_bytes(b"x")
    letter = mail.prepare(["a", "a@example.com", "", ""], file, "s", "b", {})
    db.create(provider, mail.GRAPH, "x", letter)
    entry = db.drafts(mail.GRAPH, provider.account, "x")[0]
    provider.account = "other@example.com"
    with pytest.raises(ValueError):
        db.deliver(provider, entry)
    assert provider.sent == []


def test_shared_attachment(tmp_path):
    file = tmp_path / "a.xlsx"
    file.write_bytes(b"test")
    rows = [[k, "a@example.com", "", str(file)] for k in ("北京", "天津")]
    outputs = {
        r[0]: {"path": str(file), "sha": wb.digest(file.read_bytes())} for r in rows
    }
    assert all(not result[0] for result in mail.match_files(rows, outputs))
    rows[1][0] = "北京"
    assert all(not result[0] for result in mail.match_files(rows, outputs))


def test_settings_saved_without_passwords(qt, tmp_path):
    from PySide6.QtCore import QDate

    db = configured_store(tmp_path / "data.db")
    w = app.Main(db)
    today = QDate.currentDate()
    assert w.split.pw.text() == str(today.year())
    w.split.pw.clear()
    w.split.date.setCurrentIndex(1)
    assert not w.split.pw.text()
    w.split.pw.setText("secret-SOURCE")
    w.split.date.setCurrentIndex(0)
    assert w.split.pw.text() == "secret-SOURCE"
    w.split.outpw.setText("secret-DST")
    w.mail.attachment_pw = "secret-ATTACH"
    w.mail.rows = [["北京", "a@example.com", ""]]
    w.mail.match()
    w.mail.subject.setText("工资通知")
    w.persist()
    assert b"secret-" not in (tmp_path / "data.db").read_bytes()
    w2 = app.Main(db)
    assert w2.mail.rows == w.mail.rows
    assert w2.mail.subject.text() == "工资通知"
    assert w2.split.pw.text() == str(today.year())
    w.close()
    w2.close()


def test_month_only_picker(qt, tmp_path):
    from PySide6.QtCore import QDate
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QCalendarWidget

    window = app.Main(mail.Store(tmp_path / "months.db"))
    window.show()
    window.payroll.advanced_button.click()
    window.payroll.action.click()
    try:
        for page, tab, picker, width in [
            (4, 0, window.payroll.pay_month, 1440),
            (4, 0, window.payroll.pay_month, 1024),
            (4, 0, window.payroll.pay_month, 860),
        ]:
            window.resize(width, 640)
            window.show_page(page)
            window.mail.tabs.setCurrentIndex(tab)
            picker.setDate(QDate(2026, 12, 28))
            qt.processEvents()
            changes = []
            picker.dateChanged.connect(changes.append)
            QTest.mouseClick(picker, Qt.LeftButton)
            qt.processEvents()
            assert picker.popup.isVisible()
            assert not picker.popup.findChildren(QCalendarWidget)
            assert [b.text() for b in picker.buttons] == [
                f"{i}月" for i in range(1, 13)
            ]
            assert all(b.isVisible() for b in picker.buttons)
            assert picker.buttons[11].isChecked()
            QTest.mouseClick(picker.prev, Qt.LeftButton)
            assert picker.year_label.text() == "2025年"
            QTest.keyClick(picker.popup, Qt.Key_Escape)
            assert not changes and picker.text() == "2026年12月"
            QTest.mouseClick(picker, Qt.LeftButton)
            QTest.mouseClick(picker.next, Qt.LeftButton)
            QTest.mouseClick(picker.buttons[1], Qt.LeftButton)
            assert changes == [QDate(2027, 2, 1)]
            assert not picker.popup.isVisible()
            assert picker.text() == "2027年2月"
        assert window.mail.deadline.calendarPopup()
    finally:
        window.close()


def test_manual_local_outlook(qt, tmp_path, monkeypatch):
    calls = []

    def fake_scan():
        calls.append(1)
        return [] if len(calls) == 1 else ["demo@example.com"]

    monkeypatch.setattr(mail_ui, "scan_local", fake_scan)
    w = app.Main(mail.Store(tmp_path / "outlook.db"))
    w.show()

    def complete():
        until = time.monotonic() + 4
        while w.job and time.monotonic() < until:
            qt.processEvents()
        assert w.job is None

    assert not calls
    w.show_page(1)
    w.show_page(3)
    assert not calls and not w.job and not w.mail.account.currentText()
    assert w.connect_button.isVisible() and w.sending.isVisible()
    assert w.sending.isChecked()
    assert w.windowTitle() == "薪酬助手"
    if os.getenv("SHOTS"):
        for width, height in [(860, 600), (1024, 680), (1440, 900)]:
            w.resize(width, height)
            qt.processEvents()
            w.grab().save(f"build/settings{width}.png")
    w.connect_button.click()
    complete()
    assert len(calls) == 1 and w.mail.mode == mail.LOCAL
    assert not w.client.isVisible() and not w.mode.isVisible()
    assert "未检测到" in w.saved.text()
    w.connect_button.click()
    complete()
    assert w.mail.account.currentText() == "demo@example.com"
    w.show_page(1)
    w.show_page(3)
    assert len(calls) == 2
    w.sending.setChecked(False)
    w.save_settings()
    w.load_settings()
    assert not w.sending.isChecked() and not w.db.sending_enabled
    w.advanced.click()
    assert w.mode.isVisible() and not w.tenant.isVisible()
    w.mode.setCurrentText(mail.GRAPH)
    assert w.client.isVisible() and w.tenant.isVisible()
    w.client.setText("demo")
    w.save_settings()
    assert w.mail.mode == mail.GRAPH and not w.mail.account.currentText()
    w.close()


def test_mac_stub(monkeypatch, tmp_path):
    import mac_outlook

    calls = []

    def fake(operation, account="", *args):
        calls.append(operation)
        return {
            "scan": "demo@example.com",
            "create": "42\nv1",
            "inspect": "demo",
            "send": "submitted",
        }[operation]

    monkeypatch.setattr(mac_outlook, "invoke", fake)
    addr = mac_outlook.MacOutlook.scan()[0]
    f = tmp_path / "file.xlsx"
    f.write_bytes(b"fake")
    msg = mail.prepare(["demo", "test@example.com", "", ""], f, "s", "b", {})
    with mail.connect(mail.MAC, addr, None) as api:
        ref = api.create(msg)
        assert api.inspect(ref) == "demo"
        assert calls == ["scan", "create", "inspect"]
        api.send(ref)
    assert calls[-1] == "send"


def test_audit_and_preflight(tmp_path, sample):
    groups, raw = wb.read_groups(sample, "demo", "")
    g = groups[0]
    path = Path(wb.write_group(g, raw, sample, "demo"))
    key, summary = wb.audit(path, g, sample, "demo")
    assert "2014.00" in summary
    db = mail.Store(tmp_path / "audit.db")
    m = mail.prepare([g.org, "a@example.invalid", "", ""], path, "工资", "正文", {})

    def check():
        return mail.preflight(db, [m], sample["month"], mail.LOCAL)

    assert check()
    db.record_split(sample["month"], g.org, path, key)
    assert not check()
    m.org = "其他部门"
    assert "组织" in str(check())
    m.org = g.org
    db.record_split(sample["month"], g.org, path, "different")
    assert "月份" in str(check())
    db.record_split(sample["month"], g.org, path, key)
    m.cc = m.to
    assert "重复" in str(check())
    m.cc = []
    m.body = "<p>{未填写}</p>"
    assert "变量" in str(check())
    m.body = "<p><br></p>"
    assert "正文" in str(check())
    g.rows[0][-2] = 0
    with pytest.raises(ValueError, match="V5"):
        wb.audit(path, g, sample, "demo")
    g.rows[0][0] = g.rows[1][0]
    with pytest.raises(ValueError, match="工号"):
        wb.metrics(g.rows, sample)


def test_split_open_paths(qt, tmp_path, monkeypatch):
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QPushButton, QToolButton

    import widgets

    opened, errors = [], []
    monkeypatch.setattr(
        widgets.QDesktopServices,
        "openUrl",
        lambda url: opened.append(url.toLocalFile()) or True,
    )
    monkeypatch.setattr(widgets, "warn", lambda parent, text: errors.append(text))
    w = app.Main(configured_store(tmp_path / "open.db"))
    w.show()
    w.resize(860, 600)
    qt.processEvents()
    s = w.split
    for field, name in [
        (s.src, "工资 表.xlsx"),
        (s.tmpl, "模板.XLSX"),
    ]:
        w.show_page(0)
        path = tmp_path / name
        path.touch()
        field.setText(str(path))
        qt.processEvents()
        QTest.mouseDClick(field, Qt.LeftButton)
        button = field.findChild(QToolButton)
        QTest.mouseClick(button, Qt.LeftButton)
        assert opened[-2:] == [str(path.resolve())] * 2
    w.show_page(0)
    assert not s.dest.isVisible()
    Path(s.dest.text()).mkdir()
    next(b for b in s.findChildren(QPushButton) if b.text() == "打开输出目录").click()
    assert len(opened) == 5 and opened[-1] == s.dest.text() and not errors
    s.dest.setText(s.src.text())
    s.dest.open_selected()
    s.src.setText(str(tmp_path / "missing.xlsx"))
    s.src.open_selected()
    assert len(errors) == 2 and len(opened) == 5
    w.close()


def test_month_destination(qt, tmp_path, sample):
    from PySide6.QtCore import QDate

    w = app.Main(configured_store(tmp_path / "monthly.db"))
    s = w.split
    year = QDate.currentDate().year()
    assert not s.date.isEditable()
    assert s.date.currentText() == f"{year}年12月"
    s.restore(sample | {"dest": str(tmp_path / "output")})
    assert s.dest.text() == str(tmp_path / f"{year}12")
    assert not (tmp_path / f"{year}12").exists()
    s.date.setCurrentIndex(1)
    assert s.cfg()["month"] == f"{year}年1月"
    assert not s.src.text() and not s.dest.text()
    s.src.setText(sample["input"])
    assert s.dest.text() == str(tmp_path / f"{year}01")
    s.src.setText(str(tmp_path / "测算" / "工资表.xlsx"))
    assert s.dest.text() == str(tmp_path / "测算" / f"{year}01")
    s.dest.setText(str(tmp_path / "指定目录"))
    cfg = s.cfg()
    s.restore(cfg)
    assert s.dest.text() == str(tmp_path / "指定目录")
    s.dest.clear()
    s.dest.editingFinished.emit()
    assert s.dest.text() == str(tmp_path / "测算" / f"{year}01")
    s.src.clear()
    assert not s.dest.text()
    w.close()


def test_mail_split_results(qt, tmp_path):
    from PySide6.QtCore import QDate
    from PySide6.QtWidgets import QLabel

    year = QDate.currentDate().year()
    db = configured_store(tmp_path / "monthly-mail.db")
    w = app.Main(db)
    m = w.mail
    m.rows = [
        ["中心-部门", "demo@example.invalid", ""],
        ["东区", "east@example.com", ""],
    ]
    files = [
        tmp_path / name for name in ("专项 (2).xlsx", "另一种格式.xlsx", "下月.xlsx")
    ]
    for path, month, org in zip(
        files,
        [f"{year}年12月", f"{year}年12月", f"{year}年1月"],
        ["中心-部门", "东区", "中心-部门"],
    ):
        path.write_bytes(path.name.encode())
        db.record_split(month, org, path, wb.digest(path.read_bytes()))
    w.show_page(1)
    assert not {"文件名规则", "匹配方式"} & {
        f.text() for f in m.tabs.widget(0).findChildren(QLabel)
    }
    assert not {"pattern", "folder", "manual_folder"} & m.cfg().keys()
    m.date.setCurrentIndex(0)
    m.match()
    assert [f for f, _ in m.matches] == files[:2]
    m.date.setCurrentIndex(1)
    assert m.deadline.date() == QDate(year, 1, 27)
    assert m.send_month.currentData() == m.date.currentData()
    assert [f for f, _ in m.matches] == [files[2], None]
    assert m.date.findData(f"{year}-02") == -1
    m.date.setCurrentIndex(0)
    w.close()
    w = app.Main(mail.Store(tmp_path / "monthly-mail.db"))
    w.show_page(1)
    assert [f for f, _ in w.mail.matches] == files[:2]
    files[0].unlink()
    files[1].write_bytes(b"replaced")
    w.mail.match()
    assert not any(f for f, _ in w.mail.matches)
    w.close()


def test_legacy_results(tmp_path):
    db = mail.Store(tmp_path / "legacy.db")
    month = "2026年12月"
    db.put("output:" + month, str(tmp_path))
    for name, org in [
        ("未核对.xlsx", None),
        ("自动重命名 (2).xlsx", "北京"),
        ("版本1.xlsx", "上海"),
        ("版本2.xlsx", "上海"),
    ]:
        path = tmp_path / name
        path.write_bytes(name.encode())
        if org:
            db.put("audit:" + wb.digest(path.read_bytes()), [org, month])
    outputs = db.split_results(month)
    assert list(outputs) == ["北京"]
    assert outputs["北京"]["path"] == str(tmp_path / "自动重命名 (2).xlsx")
    db.record_split(month, "北京", None, None)
    assert not db.split_results(month)


def test_recipient_file_refresh(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QFileDialog, QPushButton

    db = configured_store(tmp_path / "address.db")
    w = app.Main(db)
    w.show()
    w.show_page(1)
    m = w.mail
    path = tmp_path / "配置.xlsx"
    rows = [["东区", "a@example.com", "cc@example.com"]]
    wb.export_contacts(path, rows)
    (tmp_path / "东区.xlsx").write_bytes(b"fixture")
    db.record_split(
        m.date.text(), "东区", tmp_path / "东区.xlsx", wb.digest(b"fixture")
    )
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *args: (str(path), ""))
    buttons = {b.text(): b for b in m.tabs.widget(0).findChildren(QPushButton)}
    assert not {"导入 Excel", "导出", "新增"} & buttons.keys()
    buttons["选择文件"].click()
    assert m.rows == rows and m.contacts.item(0, 2).text() == "cc@example.com"
    assert m.matches[0][0] and not m.unmatched
    rows[0][1] = "b@example.com"
    wb.export_contacts(path, rows)
    buttons["刷新"].click()
    assert m.rows == rows and m.contacts.item(0, 1).text() == "b@example.com"
    db.record_split(m.date.text(), "东区", path, wb.digest(path.read_bytes()))
    m.match()
    assert not m.matches[0][0]
    w.close()
    w = app.Main(db)
    m = w.mail
    assert m.rows == rows and m.contact_file.text() == str(path)
    path.write_bytes(b"invalid")
    m.refresh_button.click()
    assert not m.rows and m.contacts.rowCount() == 0 and m.contact_error
    path.unlink()
    m.refresh_button.click()
    assert not m.matches and m.contact_error
    w.close()


def test_variable_button_anchor(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QMenu, QPushButton

    w = app.Main(mail.Store(tmp_path / "anchor.db"))
    w.show()
    w.show_page(1)
    m = w.mail
    positions = []

    def choose(menu, pos):
        positions.append((menu.parent(), pos, menu.sizeHint()))
        return menu.actions()[0]

    monkeypatch.setattr(mail_ui, "QMenu", type("TestMenu", (QMenu,), {"exec": choose}))
    for width, height in [(860, 600), (1024, 680), (1440, 900)]:
        w.resize(width, height)
        for tab, field, caption in [
            (1, m.subject, "插入变量 ﹀"),
            (1, m.body, "插入变量"),
        ]:
            m.tabs.setCurrentIndex(tab)
            qt.processEvents()
            button = next(
                b
                for b in m.tabs.currentWidget().findChildren(QPushButton)
                if b.text() == caption
            )
            if field is m.body:
                field.setPlainText("正文")
            else:
                field.clear()
            button.click()
            parent, pos, size = positions.pop()
            assert parent is button
            assert (
                pos.x() + size.width()
                == button.mapToGlobal(button.rect().bottomRight()).x() + 1
            )
            assert pos.y() == button.mapToGlobal(button.rect().bottomLeft()).y() + 3
            assert "{年月}" in (
                field.toPlainText() if field is m.body else field.text()
            )
    w.close()


def test_only_center_department(sample, qt, tmp_path):
    w = app.Main(configured_store(tmp_path / "db"))
    s = w.split
    w.show_page(w.pages.indexOf(s))
    s.restore(sample | {"custom_columns": "D"})
    w.show()
    assert s.method.count() == 1 and s.method.currentText() == "按中心和部门"
    assert not s.method.isEditable() and "custom_columns" not in s.cfg()
    for width in (860, 1024, 1440):
        w.resize(width, 750)
        qt.processEvents()
        assert s.method.isVisible() and s.method.width() == 516
        assert s.advanced_button.isVisible()
        assert (
            s.advanced_button.geometry().center().y()
            == s.method.geometry().center().y()
        )
        assert 0 < s.advanced_button.x() - s.method.geometry().right() <= 16
        assert (
            s.src.mapToGlobal(s.src.rect().bottomLeft()).y()
            < s.method.mapToGlobal(s.method.rect().topLeft()).y()
        )
        assert (
            s.method.mapToGlobal(s.method.rect().bottomLeft()).y()
            < s.enc.mapToGlobal(s.enc.rect().topLeft()).y()
        )
    groups, _ = wb.read_groups(s.cfg(), "demo", "")
    assert len(groups) == 4 and groups[0].org == "华北中心-北京销售部"
    w.close()


def test_pay_columns(qt, tmp_path):
    from PySide6.QtWidgets import QLabel, QLineEdit, QPushButton

    w = app.Main(mail.Store(tmp_path / "db"))
    s = w.split
    w.show_page(w.pages.indexOf(s))
    rows = [[1] + [0] * 20]
    rows[0][17] = 45
    rows[0][20] = 300
    summary = wb.metrics(rows, s.cfg())
    assert "S 合计 45.00" in summary and summary.count("V 合计 300.00") == 1

    w.show()
    for action, width in [("关闭", 860), ("关闭", 1024), ("保存", 1440)]:
        w.resize(width, 640)
        s.advanced_button.click()
        qt.processEvents()
        panel = s.pages.currentWidget()
        assert panel.window() is w and not s.method.isVisible()
        modules = panel.findChildren(type(panel), "splitModule")
        assert len(modules) == 2
        assert modules[0].geometry().bottom() < modules[1].y()
        for module, title in zip(modules, ["拆分规则", "后台管理规则"]):
            assert title in {item.text() for item in module.findChildren(QLabel)}
        buttons = {btn.text(): btn for btn in panel.findChildren(QPushButton)}
        assert "返回" not in buttons
        fields = {i.accessibleName(): i for i in panel.findChildren(QLineEdit)}
        a, b = fields["月绩效工资"], fields["月度工资"]
        assert (a.text(), b.text()) == ("S", "V")
        a.setText("XFE")
        buttons["保存"].click()
        assert s.pages.currentWidget() is panel
        assert any("月绩效工资请填写" in x.text() for x in panel.findChildren(QLabel))
        a.setText("t")
        b.setText("U")
        buttons[action].click()
        assert s.method.isVisible() and s.pages.count() == 1
        if action != "保存":
            assert s.cfg()["performance_pay"] == "S"
    cfg = w.db.get("split", {})
    assert cfg["performance_pay"] == "T" and cfg["monthly_pay"] == "U"
    rows[0][18] = "错误"
    with pytest.raises(ValueError, match="T 列"):
        wb.metrics(rows, cfg)
    w.close()


def test_preserve_detail_styles_and_remove_old_rows(sample):
    from zipfile import ZipFile

    from openpyxl.styles import Alignment, Border, Side

    book = Workbook()
    sheet = book.active
    sheet.freeze_panes = "H1"
    sheet["B1"] = "公共表头"
    sheet.column_dimensions.group("R", "T", hidden=False)
    sheet.column_dimensions["R"].number_format = "#,##0"
    sheet.column_dimensions["R"].alignment = Alignment(horizontal="center")
    sheet.column_dimensions["V"].number_format = "#,##0.00"
    sheet.row_dimensions[5].height = 35
    sheet["I5"].border = Border(bottom=Side(style="double"))
    sheet["V6"].number_format = "0.000"
    sheet["B7"] = "历史明细"
    book.create_sheet("旧表")["B5"] = "旧表数据"
    book.active = 1
    raw = wb.encode(book)
    rows = [[None] * 22 for _ in range(2)]
    for i, row in enumerate(rows):
        row[0] = i + 1
        row[1] = "=1+1"
        row[17] = 1250
        row[20] = 1234.5
    group = wb.Group("demo", (), rows, "style.xlsx")
    path = wb.write_group(group, raw, sample, "demo")
    wb.audit(path, group, sample, "demo")
    data = wb.plain(Path(path).read_bytes(), "demo")
    with ZipFile(BytesIO(data)) as z:
        assert "xl/worksheets/sheet2.xml" not in z.namelist()
        for name in z.namelist():
            assert "旧表数据".encode() not in z.read(name)
            assert "历史明细".encode() not in z.read(name)
    out = load_workbook(BytesIO(data)).active
    assert out.freeze_panes == "H1" and out["B1"].value == "公共表头"
    assert out["C5"].data_type == "s"
    assert (
        out["S5"].number_format == "#,##0"
        and out["S6"].alignment.horizontal == "center"
    )
    assert out["V5"].number_format == "#,##0.00" and out["V6"].number_format == "0.000"
    assert out["I5"].border.bottom.style == "double"
    assert out["I5"].border.left.style == "thin"
    assert out["B7"].value is None and out.row_dimensions[5].height == 35


def test_template_format_verification(sample):
    from zipfile import ZipFile

    raw = Path(sample["template"]).read_bytes()
    data = wb.template_xml.render(raw, [[1, 2, 3]], sample)
    buf = BytesIO()
    with ZipFile(BytesIO(data)) as original, ZipFile(buf, "w") as modified:
        for name in original.namelist():
            content = original.read(name)
            if name == "xl/worksheets/sheet1.xml":
                content = content.replace(b'r="B5" s="', b'r="B5" s="99')
            modified.writestr(name, content)
    with pytest.raises(ValueError, match="B5"):
        wb.template_xml.verify(raw, buf.getvalue(), sample, [[1, 2, 3]])


def test_special_routing(sample):
    rule = wb.default_rule(sample)
    rule["cases"] = [
        {
            "when": "D",
            "value": "华北中心",
            "columns": ["D"],
            "pattern": wb.DEFAULT_PATTERN,
        },
        {
            "when": "E",
            "value": "北京销售部",
            "columns": ["E"],
            "pattern": wb.DEFAULT_PATTERN,
        },
        {
            "when": "D",
            "value": "华南中心",
            "columns": ["E"],
            "pattern": "{年月}-专项-{E}.xlsx",
        },
    ]
    cfg = sample | {"rules": [rule], "selected_rule": rule["name"]}
    with pytest.raises(ValueError, match="第 8 行未匹配"):
        wb.read_groups(cfg, "demo", "")
    rule["cases"].append(
        {
            "when": "D",
            "value": "华东中心",
            "columns": ["D", "E"],
            "pattern": wb.DEFAULT_PATTERN,
        }
    )
    groups, raw = wb.read_groups(cfg, "demo", "")
    assert [(g.branch, len(g.rows), g.overlaps) for g in groups] == [
        (1, 3, 2),
        (3, 1, 0),
        (4, 1, 0),
    ]
    assert sorted(row[0] for g in groups for row in g.rows) == list(range(5, 10))
    for g in groups:
        path = Path(wb.write_group(g, raw, cfg, "demo"))
        assert path.name == sample["month"] + (
            "-专项-广东销售部.xlsx" if g.branch == 3 else f"-销售组织薪酬-{g.org}.xlsx"
        )
        wb.audit(path, g, cfg, "demo")
        wb.check_external(path.read_bytes(), path, g.org, cfg["month"], cfg, "demo")
    rule["cases"][2]["pattern"] = "{年月}-销售组织薪酬-华北中心.xlsx"
    with pytest.raises(ValueError, match="多个分组"):
        wb.read_groups(cfg, "demo", "")


def test_rule_editor(qt, tmp_path):
    from PySide6.QtWidgets import QLineEdit, QPushButton

    from rule_ui import Rules

    w = app.Main(mail.Store(tmp_path / "db"))
    s = w.split
    s.advanced_button.click()
    panel = s.pages.currentWidget()
    rules = panel.findChild(Rules)
    rules.editor(0, True)
    editor = s.pages.currentWidget()

    def click(page, title):
        next(b for b in page.findChildren(QPushButton) if b.text() == title).click()

    click(editor, "删除")
    qt.processEvents()
    for value in ("甲， 丙", "乙"):
        click(editor, "新增执行方式")
        for key, text in [
            ("判断列", "AH"),
            ("指定值", value),
            ("如 D, F", "d，f"),
            ("必填，如 {年月}-{组织名称}.xlsx", wb.DEFAULT_PATTERN),
        ]:
            click(editor, "保存")
            assert s.pages.currentWidget() == editor
            [f for f in editor.findChildren(QLineEdit) if f.placeholderText() == key][
                -1
            ].setText(text)
    next(
        b
        for b in editor.findChildren(QPushButton)
        if b.toolTip() == "下移" and b.isEnabled()
    ).click()
    click(editor, "保存")
    assert len(s.options["rules"]) == 1
    click(panel, "保存")
    s.src.clear()  # Keep rule selection independent of local payroll files.
    s.method.setCurrentIndex(1)
    rule = wb.active_rule(s.cfg())
    assert [c["value"] for c in rule["cases"]] == ["乙", "甲,丙"]
    assert rule["cases"][0]["columns"] == ["D", "F"]
    s.restore(s.cfg())
    assert wb.active_rule(s.cfg()) == rule
    w.close()


def test_no_implicit_grouping():
    rule = wb.default_rule({})
    assert "columns" not in rule
    old = rule | {"columns": ["E"], "cases": []}
    assert wb.migrate_rule(old)["cases"][0]["columns"] == ["E"]
    case = {"when": "D", "value": "甲", "columns": ["E"], "pattern": wb.DEFAULT_PATTERN}
    converted = wb.migrate_rule(old | {"cases": [case]})
    assert "columns" not in converted and converted["cases"] == [case]
    with pytest.raises(ValueError, match="未匹配"):
        wb.route(converted, {"D": "乙", "E": "部门"}, 9)
    with pytest.raises(ValueError, match="判断列"):
        wb.rule_columns(rule | {"cases": [*rule["cases"], case]})
    with pytest.raises(ValueError, match="至少"):
        wb.rule_columns(old)


def test_required_case_fields():
    rule = wb.default_rule({})
    assert "pattern" not in rule
    legacy = {
        "name": "历史",
        "sep": "-",
        "pattern": "原-{组织名称}.xlsx",
        "cases": [
            {"when": "D", "value": "甲", "columns": ["E"], "pattern": ""},
            {
                "when": "D",
                "value": "乙",
                "columns": ["D"],
                "pattern": "新-{组织名称}.xlsx",
            },
        ],
    }
    migrated = wb.migrate_rule(legacy)
    assert "pattern" not in migrated
    assert [c["pattern"] for c in migrated["cases"]] == [
        legacy["pattern"],
        legacy["cases"][1]["pattern"],
    ]
    for key in ["when", "value", "columns", "pattern"]:
        with pytest.raises(ValueError):
            wb.rule_columns(rule | {"cases": [migrated["cases"][0] | {key: ""}]})


def test_multiple_condition_values(sample):
    rule = wb.default_rule(sample)
    case = {
        "when": "B",
        "value": " 8, 9，8 ",
        "columns": ["G"],
        "pattern": wb.DEFAULT_PATTERN,
    }
    rule["cases"] = [case, case | {"value": "5，6,7"}]
    cfg = sample | {"rules": [rule], "selected_rule": rule["name"]}
    src = Path(sample["input"])
    book = load_workbook(BytesIO(wb.plain(src.read_bytes(), "demo")))
    for row in range(5, 10):
        book.active.cell(row, 7, "特殊组织" if row >= 8 else "其他组织")
    book.active["B9"] = "9"
    src.write_bytes(wb.encode(book, "demo"))
    groups, raw = wb.read_groups(cfg, "demo", "")
    assert [(g.org, len(g.rows)) for g in groups] == [("其他组织", 3), ("特殊组织", 2)]
    special = groups[1]
    assert [r[0] for r in special.rows] == [8, "9"]
    path = Path(wb.write_group(special, raw, cfg, "demo"))
    wb.audit(path, special, cfg, "demo")
    wb.check_external(path.read_bytes(), path, special.org, cfg["month"], cfg, "demo")
    with pytest.raises(ValueError, match="未匹配"):
        wb.route(rule, {"B": "18", "G": "其他组织"}, 10)
    with pytest.raises(ValueError, match="指定值"):
        wb.condition_values(" ，, ")


def test_split_method_opens_below(qt, tmp_path):
    from PySide6.QtCore import QPoint

    w = app.Main(mail.Store(tmp_path / "db"))
    w.resize(860, 640)
    w.move(0, 0)
    w.show()
    qt.processEvents()
    picker = w.split.method
    for count in (2, 30):
        rules = [wb.default_rule({}) | {"name": f"规则 {n}"} for n in range(count)]
        w.split.set_rules(rules, rules[-1]["name"])
        picker.showPopup()
        qt.processEvents()
        view = picker.view()
        bottom = picker.mapToGlobal(QPoint(0, picker.height())).y()
        assert view.viewport().mapToGlobal(QPoint()).y() >= bottom
        assert view.viewport().rect().intersects(view.visualRect(view.currentIndex()))
        picker.hidePopup()
    w.close()


def test_workspace_folder(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QPushButton

    db = mail.Store(tmp_path / "workspace.db")
    w = app.Main(db)
    w.show()
    w.nav.button(3).click()
    qt.processEvents()
    assert w.workspace.isVisible() and not w.workspace.text()
    assert "工作空间" not in w.links
    assert w.workspace.mapTo(w, w.workspace.rect().bottomLeft()).y() < w.connection.mapTo(w, w.connection.rect().topLeft()).y()
    assert w.nav.button(4).y() < w.nav.button(0).y()
    dest = w.split.dest.text()
    folder = tmp_path / "工资资料"
    folder.mkdir()
    choices = iter([str(folder), ""])
    monkeypatch.setattr(
        app.QFileDialog, "getExistingDirectory", lambda *args: next(choices)
    )
    choose = next(
        b
        for b in w.pages.currentWidget().findChildren(QPushButton)
        if b.text() == "选择文件夹"
    )
    choose.click()
    assert db.get("workspace") == str(folder)
    choose.click()
    assert w.workspace.text() == str(folder) and w.split.dest.text() == dest
    template = folder / "模板.xlsx"
    Workbook().save(template)
    contacts = folder / "收件人.xlsx"
    wb.export_contacts(contacts, [["华北", "north@example.com", ""]])
    selections = iter([template, contacts])

    def pick(parent, title, start, filters):
        assert start == str(folder)
        return str(next(selections)), ""

    monkeypatch.setattr(app.QFileDialog, "getOpenFileName", pick)
    assert not w.split.tmpl.isVisible()
    assert not w.mail.contact_file.isVisible()
    for index, field in [(0, w.split.tmpl), (1, w.mail.contact_file)]:
        w.show_page(index)
        qt.processEvents()
        assert field.isVisible()
        field.parentWidget().findChild(QPushButton).click()
    assert w.split.tmpl.text() == str(template)
    assert w.mail.rows[0][0] == "华北"
    w.close()
    reopened = app.Main(db)
    reopened.show_page(3)
    assert reopened.workspace.text() == str(folder)
    assert reopened.split.tmpl.text() == str(template)
    assert reopened.mail.contact_file.text() == str(contacts)
    reopened.close()


def test_payroll_page(qt, tmp_path, monkeypatch):
    db = mail.Store(tmp_path / "test.sqlite")
    w = app.Main(db)
    p = w.payroll
    assert w.nav.checkedId() == w.pages.indexOf(p)
    assert w.pages.currentWidget() is p
    assert p.pages.currentIndex() == 0 and p.advanced_button.isEnabled()
    p.advanced_button.click()
    assert p.pages.currentIndex() == 1
    assert not p.pay_month.isEnabled()
    assert p.pay_month.width() == w.split.date.width()
    selected_month = p.pay_month.date().addMonths(-1 if p.pay_month.date().month()==12 else 1)
    assert p.last_saved.text() == "最后保存时间：暂无记录"
    assert p.action.text() == "编辑" and not p.add_org.isEnabled()
    assert all(not field.isEnabled() for field in p.fields)
    p.action.click()
    assert p.action.text() == "保存" and p.add_org.isEnabled()
    assert p.pay_month.isEnabled()
    p.pay_month.setDate(selected_month)
    assert p.state.text() == "配置尚未保存"
    assert all(field.isEnabled() for field in p.fields)
    monkeypatch.setattr("payroll_ui.warn", lambda *_: None)
    p.days.setText("0")
    p.action.click()
    assert p.days.isEnabled() and db.get("payroll") is None
    p.days.setText("20")
    from payroll import Employee
    from payroll_ui import weight_fields

    monthly, quarter = weight_fields("30")
    assert quarter.text() == "70"
    quarterly_values = [("100", "0"), ("101", ""), ("20.5", "79.5"), ("20", "80")]
    for value, expected in quarterly_values:
        quarter.setText(value)
        assert monthly.text() == expected
    monthly.setText("60")
    assert quarter.text() == "40"
    p.plans = [["80", []], ["50", [["A", "B"]]]]
    p.refresh()
    p.action.click()
    stamp = db.get("payroll")["months"][selected_month.toString("yyyy-MM")]["saved_at"]
    assert len(stamp) == 19 and p.last_saved.text() == f"最后保存时间：{stamp}"
    assert p.action.text() == "编辑" and not p.grid.cellWidget(0, 4).isEnabled()
    assert all(not field.isEnabled() for field in p.fields)
    p.grid.cellDoubleClicked.emit(0, 0)
    p.remove(0)
    assert len(p.plans) == 2
    p.action.click()
    p.days.setText("0")
    p.action.click()
    assert p.last_saved.text().endswith(stamp) and p.editing
    p.days.setText("18")
    p.pay_month.setDate(selected_month.addMonths(1))
    p.last_saved.clear()
    p.load()
    assert p.last_saved.text().endswith(stamp)
    assert not p.pay_month.isEnabled() and p.pay_month.date() == selected_month
    assert p.days.text() == "20" and p.plans[0][0] == "80"
    p.inputs = [
        Employee(
            ["", "01", "Test", "A", "B"]
            + [None] * 7
            + [100, 100, None, 10, 20, None, None, None, 0, None, "", "", "", "", "是"],
            "2026-01-10",
            "10",
        )
    ]
    p.compute()
    assert p.results.item(0, 21).text() == "58.00"
    p.action.click()
    assert p.grid.cellWidget(0, 4).isEnabled()
    p.remove(0)
    assert len(p.plans) == 2
    p.remove(1)
    p.compute()
    assert p.results.item(0, 21).text() == "58.00"
    p.action.click()
    assert p.results.rowCount() == 0
    p.compute()
    assert p.results.item(0, 21).text() == "56.00"
    p.file.setText("other.xlsx")
    assert not p.inputs and p.results.rowCount() == 0
    w.close()


def test_preview_months(qt, tmp_path):
    from PySide6.QtCore import QDate

    from payroll import DEFAULT

    db = mail.Store(tmp_path / "months.sqlite")
    w = app.Main(db)
    p = w.payroll
    picker = p.preview_month
    assert not w.split.date.isEnabled() and not w.split.preview_button.isEnabled()
    assert not w.mail.date.isEnabled() and not w.mail.send_month.isEnabled()
    assert not w.mail.entries and w.mail.month_hint.text()
    assert not w.split.dest.text()
    assert not picker.isEditable() and not picker.isEnabled()
    assert all(not b.isEnabled() for b in p.preview_actions)
    year = QDate.currentDate().year()
    db.put("payroll", {**DEFAULT, "month": f"{year}-03"})
    p.load()
    assert picker.currentData() == f"{year}-03"
    for y, m in [(year-1, 12), (year, 11), (year+1, 1), (year, 7)]:
        p.action.click()
        p.pay_month.setDate(QDate(y, m, 1))
        p.formulas["V"][0].setText(f"T+{m}")
        p.action.click()
    w.close()
    w = app.Main(db)
    p = w.payroll
    assert p.pages.currentIndex() == 0
    picker = p.preview_month
    assert [picker.itemData(i) for i in range(picker.count())] == [
        f"{year}-11", f"{year}-07", f"{year}-03"
    ]
    assert picker.currentIndex() == 0
    for field in (w.mail.date, w.mail.send_month):
        assert not field.isEditable() and field.width() == picker.width()
        assert [field.itemData(i) for i in range(field.count())] == [
            f"{year}-11", f"{year}-07", f"{year}-03"
        ]
    w.show_page(0)
    assert w.split.preview_button.isEnabled()
    assert [w.split.date.itemData(i) for i in range(w.split.date.count())] == [
        f"{year}-11", f"{year}-07", f"{year}-03"
    ]
    w.show_page(4)
    from payroll import Employee
    for i, amount in enumerate(["111.00", "107.00", "100.00"]):
        picker.setCurrentIndex(i)
        assert p.results.rowCount() == 0 and not p.inputs
        p.inputs = [Employee(["","01","Test","A","B"]+[None]*7+[100,100,None,0,0,None,None,None,0,None,"","","","","否"])]
        p.compute()
        assert p.results.item(0, 21).text() == amount
    p.action.click()
    p.pay_month.setDate(QDate(year, 11, 1))
    assert p.formulas["V"][0].text() == "T+11"
    w.close()


def test_confirmed_payroll_split(qt, tmp_path, sample, monkeypatch):
    from PySide6.QtCore import QDate

    import payroll_ui

    errors = []
    monkeypatch.setattr(payroll_ui, "warn", lambda parent, e: errors.append(str(e)))
    db = configured_store(tmp_path / "confirm.db")
    w = app.Main(db)
    folder = tmp_path / "workspace"
    folder.mkdir()
    w.workspace.setText(str(folder))
    year = QDate.currentDate().year()
    p, s = w.payroll, w.split
    s.tmpl.setText(sample["template"])
    w.show_page(4)
    assert p.pages.currentIndex() == 0
    src = Path(sample["input"])
    book = load_workbook(BytesIO(wb.source(src, "demo")))
    for i in range(5, 10):
        for col, value in zip("MNPQU", (100, 100, 10, 20, 3)):
            book.active[f"{col}{i}"] = value
    book.active["A4"]="分组标签"
    book.active["A5"]="区域A"
    book.active["A6"]=0
    book.active["AB5"] = "保留"
    book.active["AB6"] = 0
    book.active["V5"] = "=T5+U5"
    book.active.insert_rows(6)
    original = wb.encode(book, "demo")
    src.write_bytes(original)
    p.file.setText(str(src))
    p.password.setText("demo")
    p.read()
    assert [p.results.horizontalHeaderItem(i).text() for i in range(5)] == [
        "分组标签", "工号", "姓名", "中心", "部门"
    ]
    assert [p.results.item(i, 0).text() for i in range(3)] == ["区域A", "0", ""]
    assert p.results.item(0, 1).text() == "5"
    assert p.results.item(0, 27).text() == "已核算"
    target = folder / f"{year}12-销售组织薪酬-V1.xlsx"
    assert not target.exists() and p.confirm_button.isEnabled()
    p.confirm_button.click()
    assert not errors and target.is_file() and src.read_bytes() == original
    assert not target.read_bytes().startswith(b"PK")
    sheet = load_workbook(BytesIO(wb.source(target, "demo"))).active
    assert [sheet[c+"5"].value for c in "RSTUV"] == [100, 17, 117, 3, 120]
    assert not sheet["B6"].value and sheet["V7"].value == 120
    assert sheet["AH5"].value == "甲"
    assert sheet["AB5"].value == "保留" and sheet["AB7"].value == 0
    w.show_page(0)
    assert s.src.text() == str(target) and s.pw.text() == "demo"
    s.preview()
    deadline = time.monotonic()+10
    while w.job and time.monotonic()<deadline:
        qt.processEvents()
        time.sleep(.01)
    assert len(s.groups) == 4
    assert wb.pay_totals(s.groups[0].rows, s.cfg()) == (34, 240)
    s.date.setCurrentIndex(1)
    assert not s.src.text() and not s.groups
    s.date.setCurrentIndex(0)
    assert s.src.text() == str(target)
    saved = target.read_bytes()
    p.compute()
    p.confirm_button.click()
    assert target.read_bytes() == saved
    target = folder / f"{year}12-销售组织薪酬-V2.xlsx"
    assert target.exists() and s.src.text()==str(target)
    w.close()
    w = app.Main(db)
    assert w.split.src.text() == str(target)
    assert w.split.pw.text() != "demo"
    w.show_page(3)
    target.unlink()
    w.show_page(0)
    assert not w.split.src.text() and not w.split.dest.text()
    w.close()
    w = app.Main(db)
    assert not w.split.src.text()
    w.close()


def test_no_confirmed_result_ignores_saved_input(qt, tmp_path, sample):
    db = configured_store(tmp_path / "manual.db")
    w = app.Main(db)
    w.split.src.setText(sample["input"])
    w.split.tmpl.setText(sample["template"])
    w.close()
    assert db.get("split")["input"] == sample["input"]
    w = app.Main(db)
    assert not w.split.src.text() and not w.split.dest.text()
    assert w.split.tmpl.text() == sample["template"]
    w.close()


def test_cancel_formula_edit(qt, tmp_path):
    db = mail.Store(tmp_path / "cancel.db")
    w = app.Main(db)
    w.show_page(4)
    w.show()
    p = w.payroll
    p.advanced_button.click()
    assert p.cancel_edit.isHidden()
    p.action.click()
    p.days.clear()
    p.cancel_edit.click()
    assert db.get("payroll") is None and p.days.text() == "21.75"
    p.action.click()
    p.plans.append(["50",[["中心","部门"]]])
    p.refresh()
    p.action.click()
    stored = db.get("payroll")
    stamp = p.last_saved.text()
    for width in (820, 1240, 1440):
        w.resize(width, 680)
        p.action.click()
        qt.processEvents()
        assert p.cancel_edit.isVisible() and p.cancel_edit.x() < p.action.x()
        p.pay_month.setDate(p.pay_month.date().addMonths(1))
        p.days.setText("0")
        p.formulas["T"][0].setText("R+")
        p.formulas["T"][1].setCurrentIndex(0)
        p.plans[0][0]="20"
        p.remove(1)
        p.cancel_edit.click()
        assert p.cancel_edit.isHidden() and p.action.text() == "编辑"
        assert not p.days.isEnabled() and not p.grid.cellWidget(0, 4).isEnabled()
        assert p.last_saved.text() == stamp and not p.state.text()
        assert p.plans[0][0] == "30"
        assert p.config() | {"saved_at": stamp.split("：")[1]} == stored["months"][stored["latest"]]
        assert db.get("payroll") == stored
    w.close()


def test_advanced_config_for_preview_month(qt, tmp_path):
    w = app.Main(configured_store(tmp_path / "advanced.db"))
    w.show_page(4)
    w.show()
    p = w.payroll
    p.preview_month.setCurrentIndex(1)
    for width in (820, 1240, 1440):
        w.resize(width, 680)
        qt.processEvents()
        assert p.preview_month.isVisible() and p.advanced_button.isVisible()
        assert p.advanced_button.x() > p.preview_month.geometry().right()
        p.advanced_button.click()
        assert p.pay_month.date() == p.preview_month.date()
        p.action.click()
        p.pay_month.setDate(p.pay_month.date().addMonths(1))
        p.cancel_edit.click()
        assert p.pay_month.date() == p.preview_month.date()
        p.close_config.click()
        assert p.pages.currentIndex() == 0 and p.preview_month.currentIndex() == 1
    w.close()


def test_special_scores_leave_and_notes(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QFileDialog, QLineEdit

    import payroll_ui
    from payroll import HEAD, STAFF

    errors = []
    monkeypatch.setattr(payroll_ui, "warn", lambda _, e: errors.append(str(e)))
    w = app.Main(configured_store(tmp_path / "staff.db"))
    w.workspace.setText(str(tmp_path))
    w.show_page(4)
    w.show()
    p = w.payroll
    year = p.preview_month.date().year()
    staff = Workbook()
    staff.active.append(STAFF)
    staff.active.append(
        [
            "001",
            "员工",
            "A",
            "B",
            "销售",
            "2026-01-01",
            "新人",
            "否",
            "否",
            f"{year}.10-{year}.12",
            f"{year}.12",
        ]
    )
    path = tmp_path / "人员.xlsx"
    staff.save(path)
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *_: (str(path), ""))
    p.open_settings()
    p.action.click()
    p.import_btn.click()
    p.action.click()
    p.action.click()
    p.delete_person(0)
    assert not p.staff
    p.cancel_edit.click()
    assert "001" in p.staff
    p.close_settings()
    src = Workbook()
    headers = HEAD.copy()
    headers[5] = "岗位名称"
    src.active.append(headers)
    src.active.append(
        [
            "标签A",
            "001",
            "员工",
            "A",
            "B",
            "销售",
            *([None] * 6),
            2175,
            2175,
            None,
            90,
            None,
            *([None] * 9),
            "是",
        ]
    )
    path = tmp_path / "底稿.xlsx"
    src.save(path)
    p.file.setText(str(path))
    p.start.setValue(2)
    p.password.clear()
    p.read()
    t = p.results
    assert not errors
    assert [t.horizontalHeaderItem(i).text() for i in range(27)] == headers
    assert t.item(0, 5).text() == "销售"
    assert not t.item(0, 5).flags() & Qt.ItemIsEditable
    assert t.item(0, 15).text() == "90.00" and t.item(0, 16).text() == "100.00"
    assert "业绩免考，已补 100 分" in t.item(0,27).text()
    assert not p.confirm_button.isEnabled() and "行为" in t.item(0, 27).text()
    t.item(0, 15).setText("100")
    t.item(0, 22).setText("=备注")
    assert p.confirm_button.isEnabled()
    selector = t.cellWidget(0, 26)
    assert selector.currentText() == "否"

    def leave_dialog(parent, title, body, ok, validate):
        body.findChild(QLineEdit, "", Qt.FindDirectChildrenOnly).setText("10")
        validate()
        return True

    monkeypatch.setattr(payroll_ui, "dialog", leave_dialog)
    selector.setCurrentIndex(1)
    selector.activated.emit(1)
    assert t.item(0, 21).text() == "2,000.00"
    p.compute()
    p.confirm_button.click()
    assert not errors
    sheet = load_workbook(tmp_path / f"{year}12-销售组织薪酬-V1.xlsx").active
    assert [sheet[f"{c}2"].value for c in "PQRV"] == [100, 100, 1000, 2000]
    assert [sheet.cell(2, j).value for j in range(23, 28)] == [
        "=备注",
        "新人",
        "否",
        "否",
        "是",
    ]
    assert sheet["W2"].data_type == "s"
    assert f"{year}-12-31" in sheet["AA2"].comment.text
    w.close()


def test_payroll_headers_filters_columns(qt, tmp_path, monkeypatch):
    from payroll import HEAD

    w = app.Main(configured_store(tmp_path / "headers.db"))
    w.show()
    p = w.payroll
    book = Workbook()
    s = book.active
    s["A3"] = "标签"
    s.merge_cells("A3:A4")
    s["P3"] = "绩效结果"
    s.merge_cells("P3:Q3")
    for j, title in enumerate(HEAD[1:], 2):
        s.cell(4, j, title)
    for i in range(35):
        s.append(
            [
                "内勤",
                i + 1,
                "员工",
                "超长中心名称测试" * 2,
                "销售部" if i % 2 else "人事部",
                *([None] * 7),
                100,
                100,
                None,
                90,
                73.2130156349206,
            ]
        )
    path = tmp_path / "sheet.xlsx"
    book.save(path)
    p.file.setText(str(path))
    p.password.clear()
    p.read()
    grid = p.sheet
    t = p.results
    assert grid.spans[15] == (15, 16)
    assert grid.labels[0] == "标签"
    assert t.item(0, 16).text() == "73.21"
    assert p.inputs[0].values[16] == 73.2130156349206
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QLineEdit

    t.editItem(t.item(0, 16))
    qt.processEvents()
    editor = qt.focusWidget()
    assert isinstance(editor, QLineEdit) and editor.text() == "73.2130156349206"
    editor.selectAll()
    QTest.keyClicks(editor, "73.214")
    QTest.keyClick(editor, Qt.Key_Return)
    qt.processEvents()
    assert t.item(0, 16).text() == "73.21"
    assert p.inputs[0].values[16] == "73.214"
    for width in (820, 1240, 1440):
        w.resize(width, 700)
        qt.processEvents()
        t.horizontalScrollBar().setValue(420)
        t.verticalScrollBar().setValue(80)
        qt.processEvents()
        assert grid.left.columnViewportPosition(0) == 0
        assert grid.left.rowViewportPosition(3) == t.rowViewportPosition(3)
        assert grid.left.rowHeight(0) == t.rowHeight(0)
        assert (
            grid.left.columnViewportPosition(4) + grid.left.columnWidth(4)
            <= grid.left.viewport().width()
        )
    monkeypatch.setattr(
        grid, "choose", lambda title, options, selected, apply: apply({"销售部"})
    )
    grid.filter_column(4)
    assert grid.left.isRowHidden(0) and t.isRowHidden(0) and not t.isRowHidden(1)
    grid.clear_filters()
    assert not t.isRowHidden(0)
    monkeypatch.setattr(
        grid,
        "choose",
        lambda title, options, selected, apply: apply(set(range(28)) - {0, 15}),
    )
    grid.columns()
    assert grid.left.isColumnHidden(0) and t.isColumnHidden(15)
    monkeypatch.setattr(
        grid, "choose", lambda title, options, selected, apply: apply(set(range(28)))
    )
    grid.columns()
    assert not grid.left.isColumnHidden(0) and not t.isColumnHidden(15)
    w.close()


def test_employee_list_split_by_label(sample):
    case = {
        "when": "B",
        "value": "1200,87,858,1047,1273,1276,10385,10219",
        "columns": ["A"],
        "pattern": "{年月}-销售组织薪酬-{A}",
    }
    rule = {"name": "省区销售经理", "sep": "-", "cases": [case]}
    cfg = sample | {"rules": [rule], "selected_rule": rule["name"], "employee": "B"}
    src = Path(cfg["input"])
    book = load_workbook(BytesIO(wb.source(src, "demo")))
    sheet = book.active
    for i, (label, code) in enumerate(
        [("华东", 1200), ("华南", "87"), ("华东", 858), (None, 187), ("华东", "087")], 5
    ):
        sheet[f"A{i}"] = label
        sheet[f"B{i}"] = code
    src.write_bytes(wb.encode(book, "demo"))
    groups, raw, skipped = wb.read_preview(cfg, "demo", "")
    assert skipped == 2
    assert [(g.org, len(g.rows)) for g in groups] == [("华东", 2), ("华南", 1)]
    first = groups[0]
    assert first.name == "2026年12月-销售组织薪酬-华东.xlsx"
    assert [r[0] for r in first.rows] == [1200, 858]
    path = Path(wb.write_group(first, raw, cfg, "demo"))
    wb.audit(path, first, cfg, "demo")
    result = load_workbook(BytesIO(wb.source(path, "demo"))).active
    assert result["A5"].value is None and result["B5"].value == 1200
    assert result["S5"].value == sheet["S5"].value
    assert result["V6"].value == sheet["V7"].value
    case["value"] = "999"
    with pytest.raises(ValueError, match="没有匹配指定工号"):
        wb.read_groups(cfg, "demo", "")
    case["value"] = "187"
    with pytest.raises(ValueError, match="缺少拆分列 A"):
        wb.read_groups(cfg, "demo", "")
    case["columns"] = ["AI"]
    with pytest.raises(ValueError, match="超出原表末列"):
        wb.read_groups(cfg, "demo", "")
