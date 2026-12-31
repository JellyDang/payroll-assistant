"""Build native macOS .app and DMG or a self-contained NSIS Windows installer."""

import os
import plistlib
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

os.environ["QT_QPA_PLATFORM"] = "offscreen"
from app import setup
from updates import VERSION
from widgets import logo_pixmap

root = Path(__file__).resolve().parent
os.chdir(root)


def run(*args):
    subprocess.run(list(map(str, args)), check=True)


build = Path("build")
dist = Path("dist")
build.mkdir(exist_ok=True)
dist.mkdir(exist_ok=True)
app = setup()
images = build / "logo.iconset"
images.mkdir(exist_ok=True)
for n in (16, 32, 128, 256, 512):
    for scale in (1, 2):
        pix = logo_pixmap(n * scale)
        pix.save(str(images / f"icon_{n}x{n}{'@2x' if scale == 2 else ''}.png"))
png = (images / "icon_256x256.png").read_bytes()
ico = build / "logo.ico"
ico.write_bytes(
    struct.pack("<HHHBBBBHHII", 0, 1, 1, 0, 0, 0, 0, 1, 32, len(png), 22) + png
)
if sys.argv[1] == "win":
    folder = build / "win"
    if not (folder / "PySide6").exists():
        run(
            "uv",
            "pip",
            "install",
            "--target",
            folder,
            "--python-platform",
            "x86_64-pc-windows-msvc",
            "--python-version",
            "3.12",
            "--only-binary",
            ":all:",
            "-r",
            "requirements.txt",
        )
    if not (build / "py.zip").exists():
        run(
            "curl",
            "-fsSL",
            "https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip",
            "-o",
            build / "py.zip",
        )
    with zipfile.ZipFile(build / "py.zip") as z:
        z.extractall(folder)
    for file in (
        "app.py",
        "widgets.py",
        "split.py",
        "rule_ui.py",
        "payroll.py",
        "payroll_ui.py",
        "payroll_grid.py",
        "workbooks.py",
        "template_xml.py",
        "updates.py",
        "mail.py",
        "mac_outlook.py",
        "mail_ui.py",
        ico,
    ):
        shutil.copy2(file, folder)
    (folder / "python312._pth").write_text(
        "python312.zip\n.\nwin32\nwin32/lib\npythonwin\npywin32_system32\nimport site\n"
    )
    for dll in (folder / "pywin32_system32").glob("*.dll"):
        shutil.copy2(dll, folder)
    for dll in (folder / "PySide6").glob("*140*.dll"):
        shutil.copy2(dll, folder)
    with (build / "remove-files.nsh").open("w", encoding="utf-8-sig") as f:
        for path in sorted(folder.rglob("*"), reverse=True):
            cmd = "RMDir" if path.is_dir() else "Delete"
            f.write(
                f'{cmd} "$INSTDIR\\{path.relative_to(folder).as_posix().replace("/", chr(92))}"\n'
            )
    exe = os.environ.get("MAKENSIS", "makensis")
    run(exe, "-V2", f"-DAPPVERSION={VERSION}", "-INPUTCHARSET", "UTF8", "installer.nsi")
elif sys.argv[1] == "mac":
    run("iconutil", "-c", "icns", images)
    run(
        "pyinstaller",
        "--windowed",
        "--noconfirm",
        "--name",
        "薪酬助手",
        "--icon",
        "build/logo.icns",
        "--osx-bundle-identifier",
        "local.payroll.assistant",
        "--collect-data",
        "qtawesome",
        "--collect-data",
        "certifi",
        "--exclude-module",
        "PySide6.QtQuick",
        "--exclude-module",
        "PySide6.QtQml",
        "--exclude-module",
        "pytest",
        "--hidden-import",
        "PySide6.QtSvg",
        "app.py",
    )
    bundle = dist / "薪酬助手.app"
    plist = bundle / "Contents/Info.plist"
    data = plistlib.loads(plist.read_bytes())
    data["CFBundleShortVersionString"] = VERSION
    data["CFBundleVersion"] = VERSION
    data["NSAppleEventsUsageDescription"] = (
        "检测本机 Outlook 邮箱账户，按您的操作创建草稿并确认发送。"
    )
    plist.write_bytes(plistlib.dumps(data))
    run("codesign", "--force", "--sign", "-", bundle)
    stage = build / "dmg"
    if stage.exists():
        shutil.rmtree(stage)
    stage.mkdir()
    run("ditto", dist / "薪酬助手.app", stage / "薪酬助手.app")
    (stage / "Applications").symlink_to("/Applications")
    run(
        "hdiutil",
        "create",
        "-ov",
        "-volname",
        "薪酬助手",
        "-srcfolder",
        stage,
        "-format",
        "UDZO",
        dist / "PayrollAssistant-macOS-arm64.dmg",
    )
else:
    raise SystemExit("pack.py mac | win")
