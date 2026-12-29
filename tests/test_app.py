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


def test_first_sheets_and_template_password(qt, tmp_path, sample, monkeypatch):
    for key, password in [("input", "demo"), ("template", "tpl-secret")]:
        path = Path(sample[key])
        book = load_workbook(BytesIO(wb.plain(path.read_bytes(), "demo")))
        book.create_sheet("第二张")
        book.active = 1
        path.write_bytes(wb.encode(book, password))
    w = app.Main(mail.Store(tmp_path / "db"))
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
    with pytest.raises(ValueError):
        wb.read_groups(sample | {"first": "E"}, "demo", "")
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
    assert not mail.match_files([row], str(tmp_path), "2026年12月", wb.DEFAULT_PATTERN)[
        0
    ][0]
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
    w = app.Main(mail.Store(tmp_path / "db"))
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
    assert s.cfg()["pattern"] == wb.DEFAULT_PATTERN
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
    assert all(
        not result[0]
        for result in mail.match_files(rows, str(tmp_path), "2026年12月", "a.xlsx")
    )
    rows[1][0] = "北京"
    assert all(
        not result[0]
        for result in mail.match_files(rows, str(tmp_path), "2026年12月", "a.xlsx")
    )


def test_settings_saved_without_passwords(qt, tmp_path):
    from PySide6.QtCore import QDate

    db = mail.Store(tmp_path / "data.db")
    w = app.Main(db)
    today = QDate.currentDate()
    assert w.split.pw.text() == str(today.year())
    w.split.pw.clear()
    w.split.date.setDate(today.addYears(-1))
    assert not w.split.pw.text()
    w.split.pw.setText("secret-SOURCE")
    w.split.date.setDate(today.addYears(1))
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
    try:
        for page, tab, picker, width in [
            (0, 0, window.split.date, 1440),
            (1, 0, window.mail.date, 1024),
            (1, 3, window.mail.send_month, 860),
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
        assert window.mail.deadline.date() == QDate(2027, 2, 27)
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
        return mail.preflight(db, [m], sample["month"], sample, "demo", mail.LOCAL)

    assert not check()
    m.org = "其他部门"
    assert "组织" in str(check())
    m.org = g.org
    db.put("audit:" + key, [g.org, "2025年12月"])
    assert "月份" in str(check())
    db.put("audit:" + key, [g.org, sample["month"]])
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
    from PySide6.QtWidgets import QToolButton

    import widgets

    opened, errors = [], []
    monkeypatch.setattr(
        widgets.QDesktopServices,
        "openUrl",
        lambda url: opened.append(url.toLocalFile()) or True,
    )
    monkeypatch.setattr(widgets, "warn", lambda parent, text: errors.append(text))
    w = app.Main(mail.Store(tmp_path / "open.db"))
    w.show()
    w.resize(860, 600)
    qt.processEvents()
    s = w.split
    for field, name in [
        (s.src, "工资 表.xlsx"),
        (s.tmpl, "模板.XLSX"),
        (s.dest, "输出目录"),
    ]:
        path = tmp_path / name
        if field is s.dest:
            path.mkdir()
        else:
            path.touch()
        field.setText(str(path))
        qt.processEvents()
        QTest.mouseDClick(field, Qt.LeftButton)
        button = field.findChild(QToolButton)
        QTest.mouseClick(button, Qt.LeftButton)
        assert opened[-2:] == [str(path.resolve())] * 2
    assert len(opened) == 6 and not errors
    s.dest.setText(s.src.text())
    s.dest.open_selected()
    s.src.setText(str(tmp_path / "missing.xlsx"))
    s.src.open_selected()
    assert len(errors) == 2 and len(opened) == 6
    w.close()


def test_month_destination(qt, tmp_path, sample):
    from PySide6.QtCore import QDate

    w = app.Main(mail.Store(tmp_path / "monthly.db"))
    s = w.split
    s.date.setDate(QDate(2026, 12, 1))
    s.restore(sample | {"dest": str(tmp_path / "output")})
    assert s.dest.text() == str(tmp_path / "202612")
    assert not (tmp_path / "202612").exists()
    s.date.setDate(QDate(2027, 1, 1))
    assert s.dest.text() == str(tmp_path / "202701")
    s.src.setText(str(tmp_path / "测算" / "工资表.xlsx"))
    assert s.dest.text() == str(tmp_path / "测算" / "202701")
    s.dest.setText(str(tmp_path / "指定目录"))
    cfg = s.cfg()
    s.restore(cfg)
    assert s.dest.text() == str(tmp_path / "指定目录")
    s.dest.clear()
    s.dest.editingFinished.emit()
    assert s.dest.text() == str(tmp_path / "测算" / "202701")
    s.src.clear()
    assert not s.dest.text()
    w.close()


def test_mail_month_folder(qt, tmp_path):
    from PySide6.QtCore import QDate

    db = mail.Store(tmp_path / "monthly-mail.db")
    w = app.Main(db)
    s, m = w.split, w.mail
    s.src.setText(str(tmp_path / "工资表.xlsx"))
    s.date.setDate(QDate(2026, 12, 1))
    m.rows = [["中心-部门", "demo@example.invalid", ""]]
    for month, name in [("202612", "2026年12月"), ("202701", "2027年1月")]:
        directory = tmp_path / month
        directory.mkdir()
        (directory / f"{name}-销售组织薪酬-中心-部门.xlsx").write_bytes(b"test")
    w.show_page(1)
    assert m.folder.text() == str(tmp_path / "202612")
    old = m.matches[0][0]
    assert old and old.parent == tmp_path / "202612"
    m.use_split(s.cfg(), {"中心-部门": str(old)})
    m.date.setDate(QDate(2027, 1, 1))
    assert m.batch_names is None
    assert m.folder.text() == str(tmp_path / "202701")
    assert m.matches[0][0].parent == tmp_path / "202701"
    m.date.setDate(QDate(2027, 2, 1))
    assert not m.matches[0][0] and not (tmp_path / "202702").exists()
    custom = tmp_path / "其他"
    custom.mkdir()
    db.put("output:2027年3月", str(custom))
    m.date.setDate(QDate(2027, 3, 1))
    assert m.folder.text() == str(custom)
    m.date.setDate(QDate(2026, 12, 1))
    s.dest.setText(str(custom))
    w.show_page(1)
    assert m.folder.text() == str(custom)
    m.folder.setText(str(tmp_path))
    w.show_page(0)
    w.show_page(1)
    assert m.folder.text() == str(tmp_path)
    w.close()


def test_filename_only(qt, tmp_path):
    db = mail.Store(tmp_path / "match.db")
    db.put(
        "mail", {"rule": 2, "rows": [["北京", "hr@example.invalid", "", "old.xlsx"]]}
    )
    w = app.Main(db)
    m = w.mail
    assert "rule" not in m.cfg() and m.pattern.isEnabled()
    m.folder.setText(str(tmp_path))
    (tmp_path / "北京.xlsx").write_bytes(b"old")
    m.pattern.setText("通知-{组织名称}.xlsx")
    assert not m.matches[0][0]
    expected = tmp_path / "通知-北京.xlsx"
    expected.write_bytes(b"new")
    m.match()
    assert m.matches[0][0] == expected
    renamed = tmp_path / "通知-北京 (2).xlsx"
    renamed.write_bytes(b"verified")
    cfg = w.split.cfg() | {"pattern": m.pattern.text(), "dest": str(tmp_path)}
    m.use_split(cfg, {"北京": str(renamed)})
    assert m.matches[0][0] == renamed
    renamed.unlink()
    m.match()
    assert not m.matches[0][0]
    w.close()


def test_recipient_file_refresh(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QFileDialog, QPushButton

    db = mail.Store(tmp_path / "address.db")
    w = app.Main(db)
    w.show()
    w.show_page(1)
    m = w.mail
    path = tmp_path / "配置.xlsx"
    rows = [["东区", "a@example.com", "cc@example.com"]]
    wb.export_contacts(path, rows)
    m.folder.setText(str(tmp_path))
    m.pattern.setText("{组织名称}.xlsx")
    (tmp_path / "东区.xlsx").write_bytes(b"fixture")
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
    m.pattern.setText("配置.xlsx")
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
            (0, m.pattern, "插入变量 ﹀"),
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
    w = app.Main(mail.Store(tmp_path / "db"))
    s = w.split
    s.restore(sample | {"custom_columns": "D"})
    w.show()
    assert s.method.count() == 1 and s.method.currentText() == "按中心和部门"
    assert not s.method.isEditable() and "custom_columns" not in s.cfg()
    for width in (860, 1024, 1440):
        w.resize(width, 750)
        qt.processEvents()
        assert s.method.isVisible() and s.method.width() >= 160
    groups, _ = wb.read_groups(s.cfg(), "demo", "")
    assert len(groups) == 4 and groups[0].org == "华北中心-北京销售部"
    w.close()


def test_pay_columns(qt, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QLineEdit

    w = app.Main(mail.Store(tmp_path / "db"))
    s = w.split
    rows = [[1] + [0] * 20]
    rows[0][17] = 45
    rows[0][20] = 300
    summary = wb.metrics(rows, s.cfg())
    assert "S 合计 45.00" in summary and summary.count("V 合计 300.00") == 1

    def configure(parent, title, panel, width, validate):
        fields = {i.accessibleName(): i for i in panel.findChildren(QLineEdit)}
        a, b = fields["月绩效工资"], fields["月度工资"]
        assert (a.text(), b.text()) == ("S", "V")
        a.setText("XFE")
        with pytest.raises(ValueError, match="月绩效工资"):
            validate()
        a.setText("t")
        b.setText("U")
        validate()
        return True

    monkeypatch.setattr(split, "dialog", configure)
    s.advanced()
    w.persist()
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
