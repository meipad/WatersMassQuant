"""Build standalone lightweight Windows executable (WatersMassQuant.exe) using PyInstaller + WebView2."""
from __future__ import annotations

import os
import subprocess
import sys


def main() -> None:
    proj_dir = os.path.dirname(os.path.abspath(__file__))
    entry = os.path.join(proj_dir, "main.py")
    ico_path = os.path.join(proj_dir, "assets", "app.ico")
    web_html = os.path.join(proj_dir, "gui", "web", "index.html")

    cmd = [
        sys.executable,
        "-m", "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--windowed",
        "--name", "WatersMassQuant",
        "--icon", ico_path,
        "--add-data", f"{ico_path};assets",
        "--add-data", f"{web_html};gui/web",
        "--collect-all", "webview",
        "--collect-all", "pythonnet",
        "--collect-all", "clr_loader",
        "--exclude-module", "matplotlib",
        "--exclude-module", "PIL",
        "--exclude-module", "tkinter",
        "--exclude-module", "scipy",
        "--exclude-module", "pandas",
        "--exclude-module", "PyQt5",
        "--exclude-module", "PyQt6",
        "--exclude-module", "PySide6",
        "--exclude-module", "IPython",
        "--exclude-module", "jupyter",
        "--exclude-module", "pytest",
        "--exclude-module", "torch",
        entry,
    ]
    print("Running:", " ".join(cmd))
    subprocess.check_call(cmd, cwd=proj_dir)
    exe_path = os.path.join(proj_dir, "dist", "WatersMassQuant.exe")
    size_mb = os.path.getsize(exe_path) / (1024 * 1024)
    print(f"\nBUILD SUCCESS: {exe_path} ({size_mb:.1f} MB)")


if __name__ == "__main__":
    main()
