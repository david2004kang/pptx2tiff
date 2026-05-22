"""Export PPTX slides to PNG via Microsoft PowerPoint COM (Windows)."""

from __future__ import annotations

import contextlib
import sys
from pathlib import Path

_PROG_ID_CURVER = (
    r"SOFTWARE\Classes\PowerPoint.Application\CurVer",
    r"SOFTWARE\WOW6432Node\Classes\PowerPoint.Application\CurVer",
)
_APP_PATHS = (
    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
    r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE",
)


class PowerPointExportError(RuntimeError):
    pass


def _registry_key_exists(hive, subkey: str) -> bool:
    import winreg

    try:
        with winreg.OpenKey(hive, subkey) as key:
            winreg.QueryValueEx(key, "")
        return True
    except OSError:
        return False


def is_powerpoint_installed() -> bool:
    """Return True if Microsoft PowerPoint appears to be installed (Windows only)."""
    if sys.platform != "win32":
        return False

    import winreg

    for subkey in _APP_PATHS:
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, subkey) as key:
                exe_path, _ = winreg.QueryValueEx(key, "")
            if exe_path and Path(exe_path).is_file():
                return True
        except OSError:
            continue

    for subkey in _PROG_ID_CURVER:
        if _registry_key_exists(winreg.HKEY_LOCAL_MACHINE, subkey):
            return True
    if _registry_key_exists(
        winreg.HKEY_CURRENT_USER, r"SOFTWARE\Classes\PowerPoint.Application\CurVer"
    ):
        return True

    return False


@contextlib.contextmanager
def powerpoint_session():
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise PowerPointExportError(
            "需要 pywin32。請執行：uv add pywin32"
        ) from exc

    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        with contextlib.suppress(Exception):
            app.Visible = False
        with contextlib.suppress(Exception):
            app.DisplayAlerts = 0
        yield app
    finally:
        if app is not None:
            with contextlib.suppress(Exception):
                app.Quit()
        pythoncom.CoUninitialize()


def export_slide_png(
    pptx_path: Path,
    slide_number: int,
    output_png: Path,
    *,
    export_width_px: int,
    export_height_px: int,
) -> None:
    """Export one slide (1-based) to PNG using an existing PowerPoint session."""
    output_png.parent.mkdir(parents=True, exist_ok=True)
    with powerpoint_session() as app:
        presentation = app.Presentations.Open(str(pptx_path.resolve()), WithWindow=False, ReadOnly=True)
        try:
            slide = presentation.Slides(slide_number)
            slide.Export(
                str(output_png.resolve()),
                "PNG",
                export_width_px,
                export_height_px,
            )
        finally:
            presentation.Close()


class SlideExporter:
    """Reuse one PowerPoint instance for batch export."""

    def __init__(self, pptx_path: Path) -> None:
        self.pptx_path = pptx_path.resolve()
        self._ctx = powerpoint_session()
        self._app = self._ctx.__enter__()
        self._presentation = self._app.Presentations.Open(
            str(self.pptx_path), WithWindow=False, ReadOnly=True
        )
        self.slide_count = int(self._presentation.Slides.Count)

    def export(self, slide_number: int, output_png: Path, width_px: int, height_px: int) -> None:
        output_png.parent.mkdir(parents=True, exist_ok=True)
        slide = self._presentation.Slides(slide_number)
        slide.Export(str(output_png.resolve()), "PNG", width_px, height_px)

    def close(self) -> None:
        with contextlib.suppress(Exception):
            self._presentation.Close()
        self._ctx.__exit__(None, None, None)

    def __enter__(self) -> SlideExporter:
        return self

    def __exit__(self, *args) -> None:
        self.close()
