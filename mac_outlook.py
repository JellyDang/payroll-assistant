"""Outlook for Mac Apple Events. No Graph credentials or access to Outlook's files."""

import subprocess
import tempfile
from pathlib import Path

SCRIPT = """
on run argv
    set op to item 1 of argv
    set targetAddress to item 2 of argv
    set matchingAccounts to {}
    set foundAddresses to {}
    with timeout of 20 seconds
        tell application id "com.microsoft.Outlook"
            set allAccounts to (every exchange account) & (every imap account) & (every pop account)
            if (count of allAccounts) is 0 then
                try
                    set allAccounts to {default account}
                end try
            end if
            repeat with acct in allAccounts
                try
                    set addr to email address of acct as text
                    if addr contains "@" and (id of drafts of acct is not missing value) then
                        set end of foundAddresses to addr
                        if addr is targetAddress then set end of matchingAccounts to contents of acct
                    end if
                end try
            end repeat
            if op is "scan" then
                set AppleScript's text item delimiters to linefeed
                return foundAddresses as text
            end if
            if (count of matchingAccounts) is not 1 then error "account" number 5011
            set acct to item 1 of matchingAccounts
            set draftFolder to drafts of acct
        end tell
        if op is "create" then
            set basePath to item 3 of argv
            set msgSubject to read (POSIX file (basePath & "/subject")) as «class utf8»
            set msgBody to read (POSIX file (basePath & "/body")) as «class utf8»
            set toList to paragraphs of (read (POSIX file (basePath & "/to")) as «class utf8»)
            set ccList to {}
            if item 5 of argv is "cc" then set ccList to paragraphs of (read (POSIX file (basePath & "/cc")) as «class utf8»)
            set attachedFile to POSIX file (item 4 of argv) as alias
            tell application id "com.microsoft.Outlook"
                set msg to make new outgoing message with properties {account:acct, subject:msgSubject, content:msgBody}
                repeat with addr in toList
                    make new to recipient at msg with properties {email address:{address:(contents of addr)}}
                end repeat
                repeat with addr in ccList
                    make new cc recipient at msg with properties {email address:{address:(contents of addr)}}
                end repeat
                make new attachment at msg with properties {file:attachedFile}
                save msg
                if (count of to recipients of msg) is not (count of toList) or (count of cc recipients of msg) is not (count of ccList) then error "recipient" number 5012
            end tell
        else
            set msgId to (item 3 of argv) as integer
            tell application id "com.microsoft.Outlook" to set msg to outgoing message id msgId of draftFolder
        end if
        tell application id "com.microsoft.Outlook"
            if was sent of msg or (id of folder of msg is not id of draftFolder) or (email address of account of msg is not targetAddress) then error "changed" number 5012
            if (count of attachments of msg) is not 1 or (count of bcc recipients of msg) is not 0 then error "changed" number 5012
            set stamp to (modification date of msg as text)
            if op is "create" then return (id of msg as text) & linefeed & stamp
            if stamp is not (item 4 of argv) then error "changed" number 5012
            if op is "inspect" then return content of msg
            if op is "send" then
                send msg
                return "submitted"
            end if
        end tell
    end timeout
end run
"""


def invoke(operation, account="", *args):
    try:
        result = subprocess.run(
            ["/usr/bin/osascript", "-", operation, account, *args],
            check=False,
            input=SCRIPT,
            capture_output=True,
            text=True,
            timeout=50,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError("Outlook 响应超时，请检查系统授权和 Outlook 窗口。") from exc
    if result.returncode:
        for code, reason in {
            "-1743": "请在系统设置 → 隐私与安全性 → 自动化中允许薪酬助手控制 Outlook。",
            "-1712": "Outlook 响应超时，请完成登录或授权后重试。",
            "-10814": "未安装 Microsoft Outlook。",
            "5011": "未找到唯一匹配的 Outlook 账户，请重新检测。",
            "5012": "草稿内容、附件或账户发生变化，请在 Outlook 中核实。",
        }.items():
            if f"({code})" in result.stderr:
                raise ValueError(reason)
        raise ValueError(
            "Outlook 本地接口无法完成操作，请核实客户端版本、账户及草稿状态。"
        )
    return result.stdout.rstrip("\n")


class MacOutlook:
    def __init__(self, account):
        self.account = account

    @staticmethod
    def scan():
        found = [s.strip().lower() for s in invoke("scan").splitlines() if "@" in s]
        return [addr for addr in found if found.count(addr) == 1]

    def create(self, msg):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for k, v in {
                "subject": msg.subject,
                "body": msg.body,
                "to": "\n".join(msg.to),
                "cc": "\n".join(msg.cc),
            }.items():
                (root / k).write_text(v, encoding="utf8")
            path = root / Path(msg.file).name
            path.write_bytes(msg.data())
            key, version = invoke(
                "create", self.account, folder, str(path), "cc" if msg.cc else ""
            ).split("\n", 1)
            if not key.isdigit() or not version:
                raise ValueError("未获取有效草稿标识，请检查 Outlook")
            return {"id": key, "version": version}

    def inspect(self, ref):
        return invoke("inspect", self.account, ref["id"], ref["version"])

    def send(self, ref):
        if invoke("send", self.account, ref["id"], ref["version"]) != "submitted":
            raise ValueError("请在 Outlook 核实提交结果")
