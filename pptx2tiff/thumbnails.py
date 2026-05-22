"""Thumbnail cache and background generation via PowerPoint COM."""

from __future__ import annotations

import hashlib
import sys
import threading
from collections.abc import Callable
from pathlib import Path

THUMB_EXPORT_W = 220
THUMB_EXPORT_H = 165


def cache_dir_for(pptx_path: Path) -> Path:
    key = hashlib.sha1(str(pptx_path.resolve()).encode("utf-8")).hexdigest()[:16]
    base = Path.home() / ".cache" / "pptx2tiff" / key
    base.mkdir(parents=True, exist_ok=True)
    return base


def thumbnail_path(cache: Path, page: int) -> Path:
    return cache / f"slide_{page:04d}.png"


def generate_thumbnails(
    pptx_path: Path,
    pages: list[int],
    *,
    on_ready: Callable[[int, Path], None] | None = None,
    on_error: Callable[[str], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> None:
    if sys.platform != "win32":
        if on_error:
            on_error("縮圖預覽僅支援 Windows（需 PowerPoint）。")
        return

    from pptx2tiff.rasterize_win32 import PowerPointExportError, SlideExporter

    cache = cache_dir_for(pptx_path)
    cancel = cancel_event or threading.Event()

    try:
        with SlideExporter(pptx_path) as exporter:
            for page in pages:
                if cancel.is_set():
                    return
                out = thumbnail_path(cache, page)
                if out.exists() and out.stat().st_size > 0:
                    if on_ready:
                        on_ready(page, out)
                    continue
                try:
                    exporter.export(page, out, THUMB_EXPORT_W, THUMB_EXPORT_H)
                    if on_ready:
                        on_ready(page, out)
                except Exception as exc:
                    if on_error:
                        on_error(f"第 {page} 頁縮圖失敗：{exc}")
    except PowerPointExportError as exc:
        if on_error:
            on_error(str(exc))
    except Exception as exc:
        if on_error:
            on_error(f"無法產生縮圖：{exc}")


def start_thumbnail_loader(
    pptx_path: Path,
    pages: list[int],
    on_ready: Callable[[int, Path], None],
    on_error: Callable[[str], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> threading.Thread:
    thread = threading.Thread(
        target=generate_thumbnails,
        kwargs={
            "pptx_path": pptx_path,
            "pages": pages,
            "on_ready": on_ready,
            "on_error": on_error,
            "cancel_event": cancel_event,
        },
        daemon=True,
    )
    thread.start()
    return thread
