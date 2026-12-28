import hashlib

import pytest

import updates


def test_versions_and_platform(monkeypatch):
    monkeypatch.setattr(updates.sys, "platform", "win32")
    monkeypatch.setattr(updates.platform, "machine", lambda: "AMD64")
    asset = {
        "name": "PayrollAssistant-Setup-x64.exe",
        "state": "uploaded",
        "digest": "sha256:" + "a" * 64,
        "size": 20,
    }
    info = {
        "assets": [asset],
        "tag_name": "v1.10.0",
        "prerelease": False,
        "draft": False,
    }
    release = updates.parse_release(info, "1.9.0")
    assert release.url == updates.RELEASES + "/download/v1.10.0/" + asset["name"]
    assert updates.parse_release(info, "1.10.0") is None
    assert updates.parse_release(info, "2.0.0") is None
    for bad in (
        {"draft": True},
        {"prerelease": True},
        {"tag_name": "v1.11.0/../"},
        {"assets": []},
        {"assets": [asset | {"digest": None}]},
    ):
        with pytest.raises(ValueError):
            updates.parse_release(info | bad)
    monkeypatch.setattr(updates.sys, "platform", "darwin")
    monkeypatch.setattr(updates.platform, "machine", lambda: "arm64")
    assert updates.installer() == "PayrollAssistant-macOS-arm64.dmg"


def test_download(monkeypatch, tmp_path):
    class Response:
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def iter_content(self, n):
            yield b"123"

    class Worker:
        cancel = False

        def isInterruptionRequested(self):
            return self.cancel

        def update(self, *args):
            pass

    w = Worker()
    with pytest.raises(ValueError):
        updates._stream("https://github.com.example.invalid/test")
    monkeypatch.setattr(updates, "_stream", lambda url: Response())

    def release(digest):
        return updates.Release("v1.3.0", "test.exe", 3, digest, "")

    good = release(hashlib.sha256(b"123").hexdigest())
    with pytest.raises(ValueError):
        updates.download(release("0" * 64), tmp_path, w)
    w.cancel = True
    assert updates.download(good, tmp_path, w) is None
    assert not list(tmp_path.iterdir())
    w.cancel = False
    assert updates.download(good, tmp_path, w).read_bytes() == b"123"
