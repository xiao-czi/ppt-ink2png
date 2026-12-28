# -*- coding: utf-8 -*-
"""一键打包成单文件 exe（需要 Windows + PyInstaller）

用法：
    python build.py             # 打包
    python build.py --clean     # 先清掉旧产物
依赖：
    pip install -r requirements.txt pyinstaller
"""
import shutil
import subprocess
import sys
from pathlib import Path

# GitHub Actions 的 Windows 控制台默认 cp1252，打印中文会报 UnicodeEncodeError
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

ROOT = Path(__file__).resolve().parent
APP_NAME = "PPT笔迹转PNG"


def main():
    if "--clean" in sys.argv:
        for name in ("dist", "build", "_pyi_build"):
            p = ROOT / name
            if p.exists():
                shutil.rmtree(p, ignore_errors=True)

    icon = ROOT / "assets" / "icon.ico"
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile", "--windowed",
        "--name", APP_NAME,
        "--icon", str(icon),
        "--add-data", "%s;assets" % icon,
        "--collect-all", "customtkinter",
        "--hidden-import", "win32com",
        "--hidden-import", "win32com.client",
        "--hidden-import", "pythoncom",
        "--hidden-import", "win32timezone",
        "--collect-submodules", "win32com",
        "--distpath", str(ROOT / "dist"),
        "--workpath", str(ROOT / "_pyi_build"),
        "--specpath", str(ROOT / "_pyi_build"),
        str(ROOT / "ppt_ink2png_gui.py"),
    ]
    print(">", " ".join(cmd))
    subprocess.check_call(cmd)
    exe = ROOT / "dist" / (APP_NAME + ".exe")
    if exe.exists():
        print("\n构建完成：%s (%.1f MB)" % (exe, exe.stat().st_size / 1024 / 1024))
    else:
        print("\n构建失败：没有找到 %s" % exe)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())