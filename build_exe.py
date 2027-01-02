"""
Standalone Executable Builder (PyInstaller) for Windows (.exe) and macOS (.app).

Packages the Qt 6 (PySide6) executive workbench while excluding unused heavy Qt modules
(WebEngine, QML/Quick, 3D, Multimedia, Pdf) for a compact, fast-launching binary.

Usage:
    python build_exe.py            # Builds single-file dist/SalesConsolidator.exe
    python build_exe.py --onedir   # Builds folder bundle dist/SalesConsolidator/
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent

EXCLUDED_MODULES = (
    "pytest",
    "scipy",
    "torch",
    "IPython",
    "tkinter",
    "customtkinter",
    "tkcalendar",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebChannel",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQml",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.QtMultimedia",
    "PySide6.QtNetwork",
    "PySide6.QtSql",
    "PySide6.QtBluetooth",
    "PySide6.QtPositioning",
    "PySide6.QtSensors",
)


def build_executable(onefile: bool = True) -> int:
    sep = ";" if os.name == "nt" else ":"
    config_arg = f"{PROJECT_ROOT / 'config'}{sep}config"

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--windowed",
        "--name",
        "SalesConsolidator",
        "--add-data",
        config_arg,
        "--hidden-import",
        "python_calamine",
        "--hidden-import",
        "xlrd",
        "--hidden-import",
        "PySide6.QtSvg",
    ]
    for mod in EXCLUDED_MODULES:
        cmd.extend(["--exclude-module", mod])

    cmd.append("--onefile" if onefile else "--onedir")
    cmd.append(str(PROJECT_ROOT / "main.py"))

    print("Running PyInstaller:", " ".join(cmd))
    completed = subprocess.run(cmd, cwd=str(PROJECT_ROOT), check=False)
    if completed.returncode == 0:
        ext = ".exe" if os.name == "nt" and onefile else ""
        target = PROJECT_ROOT / "dist" / f"SalesConsolidator{ext}"
        print(f"\n[SUCCESS] Standalone executable built at: {target}")
    return completed.returncode


def main() -> int:
    parser = argparse.ArgumentParser(description="Package SalesConsolidator desktop app via PyInstaller.")
    parser.add_argument("--onedir", action="store_true", help="Build a directory bundle instead of a single .exe.")
    args = parser.parse_args()
    return build_executable(onefile=not args.onedir)


if __name__ == "__main__":
    raise SystemExit(main())
