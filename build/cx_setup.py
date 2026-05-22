"""Build Windows MSI via cx_Freeze (uses embedded icon + same entry as PyInstaller)."""

from __future__ import annotations

import sys
from pathlib import Path

from cx_Freeze import Executable, setup

ROOT = Path(__file__).resolve().parents[1]

build_exe_options = {
    "packages": [
        "tkinter",
        "pptx",
        "PIL",
        "win32com",
        "pythoncom",
        "pywintypes",
        "lxml",
        "lxml.etree",
    ],
    "includes": [
        "pptx2tiff",
        "pptx2tiff._icon_embedded",
        "pptx2tiff.app_icon",
        "pptx2tiff.gui",
        "pptx2tiff.converter",
        "pptx2tiff.rasterize_win32",
        "pptx2tiff.render",
        "pptx2tiff.thumbnails",
        "pptx2tiff.pptx_loader",
    ],
    "excludes": [],
    "include_msvcr": True,
}

bdist_msi_options = {
    "upgrade_code": "{8B5F2A1C-3D4E-4F9A-B2C1-9E8D7F6A5B4C}",
    "add_to_path": False,
    "all_users": True,
}

if __name__ == "__main__":
    setup(
        name="pptx2tiff",
        version="0.1.0",
        description="Convert PowerPoint slides to TIFF images",
        options={"build_exe": build_exe_options, "bdist_msi": bdist_msi_options},
        executables=[
            Executable(
                script=ROOT / "main.py",
                base="Win32GUI",
                target_name="pptx2tiff.exe",
                icon=ROOT / "icon5_2.ico",
                shortcut_name="PPTX to TIFF",
                shortcut_dir="ProgramMenuFolder",
            )
        ],
    )
