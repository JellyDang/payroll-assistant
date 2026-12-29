"""Read stable GitHub releases and stage verified installers for manual approval."""

import hashlib
import os
import platform
import re
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests

VERSION = "1.2.1"
REPO = "JellyDang/payroll-assistant"
RELEASES = f"https://github.com/{REPO}/releases"
LATEST = f"https://api.github.com/repos/{REPO}/releases/latest"
MAX_SIZE = 512 * 1024 * 1024


@dataclass(frozen=True)
class Release:
    tag: str
    name: str
    size: int
    checksum: str
    notes: str

    @property
    def url(self):
        return f"{RELEASES}/download/{self.tag}/{self.name}"


def installer():
    machine = platform.machine().lower()
    if sys.platform == "darwin" and machine in ("arm64", "aarch64"):
        return "PayrollAssistant-macOS-arm64.dmg"
    if sys.platform == "win32" and machine in ("amd64", "x86_64"):
        return "PayrollAssistant-Setup-x64.exe"
    raise ValueError("当前平台没有对应的安装包，请查看版本记录。")


def version(value):
    if not re.fullmatch(r"[0-9]{1,6}\.[0-9]{1,6}\.[0-9]{1,6}", value):
        raise ValueError("无法识别版本号")
    return tuple(map(int, value.split(".")))


def parse_release(data, current=VERSION):
    tag = data["tag_name"]
    if data["prerelease"] or data["draft"] or not tag.startswith("v"):
        raise ValueError("未找到正式发布的版本")
    if version(tag[1:]) <= version(current):
        return None
    name = installer()
    asset = next(
        (a for a in data["assets"] if a["name"] == name and a["state"] == "uploaded"),
        None,
    )
    if not asset:
        raise ValueError(f"{tag} 暂无适用的安装包，请稍后重试。")
    digest = asset.get("digest") or ""
    if (
        not re.fullmatch(r"sha256:[0-9a-f]{64}", digest)
        or not 0 < asset["size"] <= MAX_SIZE
    ):
        raise ValueError("缺少有效的安装包校验信息，已停止更新。")
    return Release(
        tag, name, asset["size"], digest[7:], (data.get("body") or "").strip()[:600]
    )


def check():
    try:
        with requests.get(LATEST, timeout=(6, 15), allow_redirects=False) as response:
            if response.status_code == 404:
                raise ValueError("暂未找到公开的正式版本，请稍后重试。")
            if response.status_code in (403, 429):
                raise ValueError("GitHub 暂时限制访问，请稍后重试。")
            response.raise_for_status()
            return parse_release(response.json())
    except requests.RequestException as exc:
        raise ValueError("检查更新失败，请检查 GitHub 网络连接后重试。") from exc
    except (KeyError, TypeError, AttributeError) as exc:
        raise ValueError("版本信息不完整，请稍后重试。") from exc


def _stream(url):
    for _ in range(4):
        parsed = urlparse(url)
        if parsed.scheme != "https" or parsed.netloc not in (
            "github.com",
            "release-assets.githubusercontent.com",
            "objects.githubusercontent.com",
        ):
            raise ValueError("非 GitHub 下载地址，已停止更新。")
        response = requests.get(
            url, timeout=(10, 30), stream=True, allow_redirects=False
        )
        if response.status_code == 200:
            return response
        response.close()
        if not response.is_redirect:
            raise ValueError(
                f"安装包下载失败（HTTP {response.status_code}），请稍后重试。"
            )
        url = urljoin(url, response.headers["Location"])
    raise ValueError("下载重定向次数过多")


def download(release, folder, worker):
    folder = Path(folder)
    temp = None
    try:
        folder.mkdir(parents=True, exist_ok=True, mode=0o700)
        dest = folder / f"{release.tag}-{release.name}"
        digest = hashlib.sha256()
        count = 0
        with (
            _stream(release.url) as response,
            tempfile.NamedTemporaryFile(dir=folder, delete=False, suffix=".part") as f,
        ):
            temp = Path(f.name)
            for chunk in response.iter_content(256 * 1024):
                if worker.isInterruptionRequested():
                    return None
                count += len(chunk)
                if count > release.size:
                    raise ValueError("安装包大小异常，已停止更新。")
                f.write(chunk)
                digest.update(chunk)
                worker.update(
                    min(98, 100 * count // release.size),
                    f"{count / 1048576:.1f} / {release.size / 1048576:.1f} MB",
                )
        if worker.isInterruptionRequested():
            return None
        if count != release.size or digest.hexdigest() != release.checksum:
            raise ValueError("安装包不完整或 SHA-256 校验失败，已取消安装。")
        os.replace(temp, dest)
        return dest
    except (OSError, requests.RequestException) as exc:
        raise ValueError("更新下载失败，请检查网络和磁盘空间后重试。") from exc
    finally:
        if temp:
            temp.unlink(missing_ok=True)
