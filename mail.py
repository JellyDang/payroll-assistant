"""Message preparation, exact matches, Outlook adapters and durable delivery states."""

import json
import re
import sqlite3
import sys
import time
import uuid
from base64 import b64encode
from collections import Counter
from contextlib import contextmanager
from dataclasses import asdict, dataclass
from html import escape
from pathlib import Path
from urllib.parse import quote

import requests

from workbooks import digest

GRAPH = "Microsoft Graph"
COM = "本地 Outlook（经典版）"
MAC = "本地 Outlook（Mac）"
LOCAL = MAC if sys.platform == "darwin" else COM
READY = "待发送"
UNKNOWN = "待核实"


def addresses(text, required=True):
    items = [s.strip().lower() for s in re.split("[,，;；\n]", text) if s.strip()]
    if required and not items:
        raise ValueError("缺少收件人")
    for x in items:
        if not re.fullmatch(r"[\w.+%'-]+@[\w.-]+\.[a-z]{2,}", x):
            raise ValueError("请检查邮箱地址")
    if len(set(items)) != len(items):
        raise ValueError("邮箱地址重复")
    return items


def match_files(rows, outputs):
    counts = Counter(r[0].casefold() for r in rows)
    results = []
    for row in rows:
        org, to, cc = row[:3]
        file = None
        try:
            if not org:
                raise ValueError("缺少组织")
            record = outputs.get(org)
            if not record:
                raise ValueError("未匹配拆表结果")
            file = Path(record["path"])
            if (
                file.is_symlink()
                or not file.is_file()
                or file.suffix.lower() != ".xlsx"
            ):
                raise ValueError("附件不存在或已移动")
            if not file.stat().st_size or digest(file.read_bytes()) != record["sha"]:
                raise ValueError("附件已变化，请重新拆表")
            if set(addresses(to)) & set(addresses(cc, False)):
                raise ValueError("收件人与抄送重复")
            if counts[org.casefold()] > 1:
                raise ValueError("组织重复")
            results.append((file, "已匹配"))
        except (OSError, ValueError) as e:
            results.append((None, str(e)))
    by_file = {}
    for i, (file, status) in enumerate(results):
        if file:
            by_file.setdefault(file, []).append(i)
    for indexes in by_file.values():
        if len(indexes) > 1:
            for i in indexes:
                results[i] = (None, "附件重复")
    return results


def render(text, values, html=False):
    def subst(m):
        k = m[1]
        if k not in values:
            raise ValueError(f"请配置变量 {{{k}}}")
        v = values[k]
        return escape(v).replace("\n", "<br>") if html else v

    return re.sub(r"\{([^{}\s:;<>]+)\}", subst, text)


@dataclass
class Letter:
    org: str
    to: list
    cc: list
    subject: str
    body: str
    file: str
    sha: str

    def data(self):
        blob = Path(self.file).read_bytes()
        if digest(blob) != self.sha:
            raise ValueError("附件在预览后发生变化，请重新预览")
        return blob

    def metadata(self):
        return {k: v for k, v in asdict(self).items() if k != "body"}

    def key(self, account):
        return digest(json.dumps([account, asdict(self)], sort_keys=True).encode())


def prepare(row, file, subject, body, values):
    org, to, cc = row[:3]
    fields = values | {"组织名称": org, "收件人": to, "附件名称": file.name}
    title = render(subject, fields).strip()
    if not title or "\n" in title or "\r" in title:
        raise ValueError("请检查主题")
    return Letter(
        org,
        addresses(to),
        addresses(cc, False),
        title,
        render(body, fields, True),
        str(file),
        digest(file.read_bytes()),
    )


class Graph:
    base = "https://graph.microsoft.com/v1.0/me"

    def __init__(self):
        self.session = None
        self.account = ""
        self.app = None
        self.user = None

    def login(self, client, tenant, sending):
        import msal

        if not re.fullmatch(r"[a-zA-Z0-9.-]+", tenant):
            raise ValueError("请检查租户 ID")
        try:
            uuid.UUID(client)
        except ValueError:
            raise ValueError("请在系统设置填写 Microsoft 应用程序客户端 ID")
        scopes = ["User.Read", "Mail.ReadWrite"] + (["Mail.Send"] if sending else [])
        app = msal.PublicClientApplication(
            client, authority=f"https://login.microsoftonline.com/{tenant}"
        )
        result = app.acquire_token_interactive(
            scopes=scopes, prompt="select_account", timeout=180
        )
        if not result.get("access_token"):
            raise ValueError(
                "微软登录未成功，请检查应用注册及用户授权。" + result.get("error", "")
            )
        self.app = app
        self.scopes = scopes
        users = app.get_accounts()
        if len(users) != 1:
            raise ValueError("请仅选择一个 Microsoft 账户并重新连接。")
        self.user = users[0]
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Authorization": "Bearer " + result["access_token"],
                "Prefer": 'IdType="ImmutableId"',
            }
        )
        profile = self.call("GET", "?$select=mail,userPrincipalName")
        self.account = (profile.get("mail") or profile["userPrincipalName"]).lower()
        return self.account

    def call(self, method, path, **kwargs):
        token = self.app.acquire_token_silent(self.scopes, account=self.user)
        if not token or "access_token" not in token:
            raise ValueError("登录已失效，请重新连接")
        self.session.headers["Authorization"] = "Bearer " + token["access_token"]
        try:
            res = self.session.request(
                method,
                self.base + path,
                timeout=(10, 75),
                allow_redirects=False,
                **kwargs,
            )
        except requests.RequestException as e:
            raise ValueError("网络中断，请到 Outlook 核实操作结果") from e
        if not 200 <= res.status_code < 300:
            raise ValueError(
                f"Outlook 接口返回 {res.status_code}，请检查权限和草稿状态"
            )
        return res.json() if res.content else {}

    def create(self, msg):
        def people(li):
            return [{"emailAddress": {"address": a}} for a in li]

        data = msg.data()
        if len(data) >= 3_000_000:
            raise ValueError("Graph 当前支持小于 3 MB 的单个附件")
        m = self.call(
            "POST",
            "/messages",
            json={
                "subject": msg.subject,
                "body": {"contentType": "HTML", "content": msg.body},
                "toRecipients": people(msg.to),
                "ccRecipients": people(msg.cc),
                "attachments": [
                    {
                        "@odata.type": "#microsoft.graph.fileAttachment",
                        "name": Path(msg.file).name,
                        "contentBytes": b64encode(data).decode(),
                    }
                ],
            },
        )
        return {"id": m["id"], "version": m["changeKey"]}

    def inspect(self, ref):
        path = "/messages/" + quote(ref["id"], safe="")
        m = self.call("GET", path + "?$select=changeKey,isDraft,body,hasAttachments")
        if (
            not m["isDraft"]
            or m["changeKey"] != ref["version"]
            or not m["hasAttachments"]
        ):
            raise ValueError("草稿已更改或发送，请在 Outlook 中核实")
        return m["body"]["content"]

    def send(self, ref):
        self.call("POST", "/messages/" + quote(ref["id"], safe="") + "/send", data=b"")


class Classic:
    def __init__(self, account):
        import win32com.client

        self.session = win32com.client.Dispatch("Outlook.Application").Session
        self.accounts = {
            a.SmtpAddress.lower(): a for a in self.session.Accounts if a.SmtpAddress
        }
        self.account = account.lower()
        if account and self.account not in self.accounts:
            raise ValueError("未找到指定 Outlook 账户，请重新检测")

    def create(self, msg):
        import tempfile

        a = self.accounts[self.account]
        folder = a.DeliveryStore.GetDefaultFolder(16)
        item = folder.Items.Add("IPM.Note")
        import pythoncom

        # Explicit property-put-ref is required by some Outlook type libraries.
        prop_id = item._oleobj_.GetIDsOfNames(0, "SendUsingAccount")
        item._oleobj_.Invoke(prop_id, 0, pythoncom.DISPATCH_PROPERTYPUTREF, 0, a)
        if (
            not item.SendUsingAccount
            or item.SendUsingAccount.SmtpAddress.lower() != self.account
        ):
            raise ValueError("无法确认发件账户")
        item.Subject = msg.subject
        item.HTMLBody = msg.body
        for kind, addrs in [(1, msg.to), (2, msg.cc)]:
            for addr in addrs:
                r = item.Recipients.Add(addr)
                r.Type = kind
        if not item.Recipients.ResolveAll():
            raise ValueError("Outlook 无法解析收件人")
        with tempfile.TemporaryDirectory() as folder_path:
            path = Path(folder_path) / Path(msg.file).name
            path.write_bytes(msg.data())
            item.Attachments.Add(str(path), 1)
            item.Save()
        return {
            "id": item.EntryID,
            "store": folder.StoreID,
            "version": self.version(item),
        }

    @staticmethod
    def version(item):
        try:
            return item.PropertyAccessor.BinaryToString(
                item.PropertyAccessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x65E20102"
                )
            )
        except Exception:  # noqa: BLE001 - legacy Outlook stores may not expose the MAPI field
            # Some non-Exchange stores do not expose PR_CHANGE_KEY.
            return digest(
                json.dumps(
                    [
                        str(item.LastModificationTime),
                        item.Subject,
                        item.HTMLBody,
                        item.To,
                        item.CC,
                        item.BCC,
                        [(a.FileName, a.Size) for a in item.Attachments],
                    ]
                ).encode()
            )

    def inspect(self, ref):
        item = self.session.GetItemFromID(ref["id"], ref["store"])
        if (
            item.Sent
            or item.Submitted
            or self.version(item) != ref["version"]
            or not item.SendUsingAccount
            or item.SendUsingAccount.SmtpAddress.lower() != self.account
            or item.Attachments.Count != 1
        ):
            raise ValueError("请核实草稿的账户、内容或发送状态")
        self.item = item
        return item.HTMLBody

    def send(self, ref):
        if self.item.EntryID != ref["id"]:
            raise ValueError("草稿不一致")
        self.item.Send()


@contextmanager
def connect(mode, account, graph):
    if mode == GRAPH:
        if graph is None or not graph.account or graph.account != account:
            raise ValueError("请连接对应的 Outlook 账户")
        yield graph
    elif mode == MAC:
        from mac_outlook import MacOutlook

        yield MacOutlook(account)
    elif mode == COM:
        import pythoncom

        pythoncom.CoInitialize()
        try:
            instance = Classic(account)
            yield instance
        finally:
            if "instance" in locals():
                instance.__dict__.clear()
            pythoncom.CoUninitialize()
    else:
        raise ValueError("请选择 Outlook 接入方式")


def scan_local():
    if LOCAL == MAC:
        from mac_outlook import MacOutlook

        return MacOutlook.scan()
    with connect(COM, "", None) as client:
        return list(client.accounts)


class Store:
    """Outbox persists draft references and metadata, never OAuth tokens, passwords or mail body."""

    def __init__(self, path):
        self.path = path
        with self.db() as db:
            db.executescript("""
                CREATE TABLE IF NOT EXISTS config(k TEXT PRIMARY KEY,v TEXT);
                CREATE TABLE IF NOT EXISTS split_results(
                    month TEXT NOT NULL, org TEXT NOT NULL, path TEXT NOT NULL,
                    sha TEXT NOT NULL, PRIMARY KEY(month, org)
                );
                CREATE TABLE IF NOT EXISTS history(id INTEGER PRIMARY KEY,at TEXT,kind TEXT,detail TEXT,status TEXT);
                CREATE TABLE IF NOT EXISTS drafts(k TEXT PRIMARY KEY,mode TEXT,account TEXT,month TEXT,meta TEXT,ref TEXT,status TEXT,err TEXT);
            """)
            db.execute(
                "UPDATE drafts SET status=? WHERE status IN ('提交中','创建中')",
                (UNKNOWN,),
            )

    @contextmanager
    def db(self):
        db = sqlite3.connect(self.path, timeout=10)
        db.row_factory = sqlite3.Row
        try:
            with db:
                yield db
        finally:
            db.close()

    def get(self, k, default=None):
        with self.db() as db:
            r = db.execute("SELECT v FROM config WHERE k=?", (k,)).fetchone()
            return json.loads(r[0]) if r else default

    @property
    def sending_enabled(self):
        return self.get("sending", True)

    def put(self, k, v):
        with self.db() as db:
            db.execute("REPLACE INTO config VALUES (?,?)", (k, json.dumps(v)))

    def split_results(self, month):
        self._import_legacy_results(month)
        with self.db() as db:
            return {
                r["org"]: {"path": r["path"], "sha": r["sha"]}
                for r in db.execute(
                    "SELECT org,path,sha FROM split_results WHERE month=?", (month,)
                )
            }

    def _import_legacy_results(self, month):
        # Older releases stored only an output folder and a proof per file digest.
        directory = self.get("output:" + month)
        if not directory or self.get("results_migrated:" + month):
            return
        candidates = {}
        try:
            for path in Path(directory).iterdir():
                if (
                    path.suffix.lower() != ".xlsx"
                    or path.name.startswith("~$")
                    or path.is_symlink()
                    or not path.is_file()
                ):
                    continue
                sha = digest(path.read_bytes())
                proof = self.get("audit:" + sha)
                if proof and proof[1] == month:
                    candidates.setdefault(proof[0], []).append(
                        {"path": str(path.absolute()), "sha": sha}
                    )
        except OSError:
            return
        with self.db() as db:
            db.executemany(
                "INSERT OR IGNORE INTO split_results VALUES (?,?,?,?)",
                [
                    (month, org, files[0]["path"], files[0]["sha"])
                    for org, files in candidates.items()
                    if len(files) == 1
                ],
            )
            db.execute(
                "REPLACE INTO config VALUES (?,?)",
                ("results_migrated:" + month, "true"),
            )

    def record_split(self, month, org, path, sha):
        self._import_legacy_results(month)
        with self.db() as db:
            if path:
                db.execute(
                    "REPLACE INTO split_results VALUES (?,?,?,?)",
                    (month, org, str(Path(path).absolute()), sha),
                )
            else:
                db.execute(
                    "DELETE FROM split_results WHERE month=? AND org=?", (month, org)
                )

    def log(self, kind, detail, status):
        with self.db() as db:
            db.execute(
                "INSERT INTO history(at,kind,detail,status) VALUES (?,?,?,?)",
                (time.strftime("%Y-%m-%d %H:%M:%S"), kind, detail, status),
            )

    def records(self):
        with self.db() as db:
            return [
                tuple(r)
                for r in db.execute(
                    "SELECT at,kind,detail,status FROM history ORDER BY id DESC LIMIT 2000"
                )
            ]

    def drafts(self, mode, account, month):
        with self.db() as db:
            return [
                dict(r) | {"meta": json.loads(r["meta"]), "ref": json.loads(r["ref"])}
                for r in db.execute(
                    "SELECT * FROM drafts WHERE mode=? AND account=? AND month=? ORDER BY rowid ASC",
                    (mode, account, month),
                )
            ]

    def state(self, k, status, error="", ref=None):
        with self.db() as db:
            db.execute(
                "UPDATE drafts SET status=?,err=?,ref=COALESCE(?,ref) WHERE k=?",
                (status, error, json.dumps(ref) if ref else None, k),
            )

    def create(self, provider, mode, month, msg):
        key = msg.key(provider.account)
        if mode == GRAPH and len(msg.data()) >= 3_000_000:
            raise ValueError("Graph 附件需小于 3 MB")
        with self.db() as db:
            if not db.execute(
                "INSERT OR IGNORE INTO drafts VALUES (?,?,?,?,?,?,?,?)",
                (
                    key,
                    mode,
                    provider.account,
                    month,
                    json.dumps(msg.metadata()),
                    "{}",
                    "创建中",
                    "",
                ),
            ).rowcount:
                raise ValueError("相同邮件已有记录，请查看发送列表")
        try:
            ref = provider.create(msg)
        except Exception as e:
            self.state(key, UNKNOWN, str(e))
            raise
        self.state(key, READY, ref=ref)
        return key

    def deliver(self, provider, entry):
        if provider.account != entry["account"]:
            raise ValueError("发件账户不一致")
        k = entry["k"]
        with self.db() as db:
            if not db.execute(
                "UPDATE drafts SET status='提交中' WHERE k=? AND status IN ('待发送','检查失败')",
                (k,),
            ).rowcount:
                raise ValueError("已处理或待核实，已阻止重复提交")
        try:
            Letter(body="", **entry["meta"]).data()
            provider.inspect(entry["ref"])
        except Exception as e:
            self.state(k, "检查失败", str(e))
            raise
        try:
            provider.send(entry["ref"])
        except Exception as e:
            self.state(k, UNKNOWN, str(e))
            raise
        self.state(k, "已提交")


def validate_text(subject, body):
    from html.parser import HTMLParser

    class Plain(HTMLParser):
        hidden = False

        def handle_starttag(self, tag, attrs):
            if tag in ("img", "script", "iframe", "object"):
                raise ValueError("正文包含不支持的嵌入内容")
            if tag == "style":
                self.hidden = True

        def handle_endtag(self, tag):
            if tag == "style":
                self.hidden = False

        def handle_data(self, data):
            if not self.hidden:
                parts.append(data)

    parts = []
    parser = Plain()
    parser.feed(body)
    parser.close()
    text = "".join(parts).strip()
    if not text or not subject.strip() or re.search(r"[\r\n]", subject):
        raise ValueError("请检查标题和正文是否完整")
    if re.search(r"\{[^{}]*\}", subject + "\n" + text):
        raise ValueError("标题或正文还有未替换变量")


def preflight(db, items, month, mode, provider=None):
    outputs = db.split_results(month)
    errors = []
    orgs = set()
    hashes = set()
    for item in items:
        m = item["meta"] if provider else item.metadata()
        org = m["org"]
        try:
            if not org.strip() or org.casefold() in orgs or m["sha"] in hashes:
                raise ValueError("组织为空、重复或附件重复")
            orgs.add(org.casefold())
            hashes.add(m["sha"])
            to = addresses(";".join(m["to"]))
            cc = addresses(";".join(m["cc"]), False)
            if set(to) & set(cc) or len(to) + len(cc) != len(m["to"]) + len(m["cc"]):
                raise ValueError("收件人或抄送人重复")
            if provider:
                if (
                    item["status"] not in [READY, "检查失败"]
                    or item["account"] != provider.account
                    or item["mode"] != mode
                    or item["month"] != month
                ):
                    raise ValueError("账户、月份或草稿状态异常")
                body = provider.inspect(item["ref"])
            else:
                body = item.body
            validate_text(m["subject"], body)
            blob = Letter(body=body, **m).data()
            if mode == GRAPH and len(blob) >= 3_000_000:
                raise ValueError("Graph 附件需小于 3 MB")
            if (
                not Path(m["file"]).suffix.lower() == ".xlsx"
                or not blob
                or blob.startswith(b"PK")
            ):
                raise ValueError("需使用加密的 Excel 附件")
            if outputs.get(org) != {"path": m["file"], "sha": m["sha"]}:
                raise ValueError("组织、月份或附件与当前拆表结果不符，请重新预览")
        except Exception as exc:  # noqa: BLE001 - collect all draft failures
            errors.append(f"{org}  {exc}")
    return errors
