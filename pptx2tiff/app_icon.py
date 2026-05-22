"""Application icon: embedded ICO for window + frozen exe runtime."""

from __future__ import annotations

import base64
import sys
import tempfile
from pathlib import Path

from pptx2tiff._icon_embedded import ICON_ICO_B64

_ICON_CACHE: Path | None = None


def icon_bytes() -> bytes:
    return base64.b64decode("".join(ICON_ICO_B64))


def icon_file_path() -> Path:
    """Return a path to the .ico file (writes cache once)."""
    global _ICON_CACHE
    if _ICON_CACHE and _ICON_CACHE.is_file():
        return _ICON_CACHE

    data = icon_bytes()
    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)  # type: ignore[attr-defined]
        path = base / "pptx2tiff_app.ico"
    else:
        root_ico = Path(__file__).resolve().parents[1] / "icon5_2.ico"
        if root_ico.is_file() and root_ico.read_bytes() == data:
            _ICON_CACHE = root_ico
            return root_ico
        path = Path(tempfile.gettempdir()) / "pptx2tiff_app.ico"

    if not path.is_file() or path.read_bytes() != data:
        path.write_bytes(data)
    _ICON_CACHE = path
    return path


def apply_window_icon(window) -> None:
    """Set Tk window / taskbar icon on Windows."""
    if sys.platform != "win32":
        return
    try:
        window.iconbitmap(default=str(icon_file_path()))
    except Exception:
        pass
