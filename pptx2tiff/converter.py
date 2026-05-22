"""PPTX to TIFF conversion orchestration."""

from __future__ import annotations

import sys
import tempfile
import threading
from collections.abc import Callable
from pathlib import Path

from pptx2tiff.models import ConvertProgress, ConvertSettings, TaskItem
from pptx2tiff.paper_sizes import paper_pixels
from pptx2tiff.pptx_loader import presentation_aspect
from pptx2tiff.render import render_slide_to_tiff

ProgressCallback = Callable[[ConvertProgress], None]


class ConversionCancelled(Exception):
    pass


class ConversionPaused(Exception):
    pass


def _format_filename(template: str, pptx_stem: str, page: int) -> str:
    name = template.format(pptx_name=pptx_stem, page=page)
    if not name.lower().endswith((".tif", ".tiff")):
        name += ".tif"
    return name


def _wait_if_paused(pause_event: threading.Event, cancel_event: threading.Event) -> None:
    while pause_event.is_set():
        if cancel_event.is_set():
            raise ConversionCancelled()
        pause_event.wait(0.15)


def _check_cancel(cancel_event: threading.Event) -> None:
    if cancel_event.is_set():
        raise ConversionCancelled()


def convert_pptx(
    settings: ConvertSettings,
    *,
    on_progress: ProgressCallback | None = None,
    cancel_event: threading.Event | None = None,
    pause_event: threading.Event | None = None,
) -> list[TaskItem]:
    if sys.platform != "win32":
        raise RuntimeError("目前僅支援 Windows（需安裝 Microsoft PowerPoint）。")

    from pptx2tiff.rasterize_win32 import PowerPointExportError, SlideExporter

    cancel = cancel_event or threading.Event()
    pause = pause_event or threading.Event()
    pptx_stem = settings.pptx_path.stem
    aspect = presentation_aspect(settings.pptx_path)
    canvas_w, canvas_h = paper_pixels(settings.paper_code, settings.dpi, settings.orientation, aspect)
    export_w = max(canvas_w, int(canvas_w * 1.25))
    export_h = max(canvas_h, int(canvas_h * 1.25))

    tasks = [
        TaskItem(
            page=page,
            page_label=f"p{page:02d}",
            filename=_format_filename(settings.filename_template, pptx_stem, page),
        )
        for page in settings.pages
    ]

    def emit(idx: int, *, status: str | None = None, progress: int | None = None, message: str = "", page: int | None = None):
        task = tasks[idx]
        if status is not None:
            task.status = status
        if progress is not None:
            task.progress = f"{progress}%"
        if message:
            task.error = message
        done = sum(1 for t in tasks if t.status in ("完成", "略過"))
        if on_progress:
            on_progress(
                ConvertProgress(
                    task_index=idx,
                    task=task,
                    overall_done=done,
                    overall_total=len(tasks),
                    current_page=page or task.page,
                    message=message,
                )
            )

    settings.output_dir.mkdir(parents=True, exist_ok=True)

    try:
        with tempfile.TemporaryDirectory(prefix="pptx2tiff_") as tmp:
            tmp_path = Path(tmp)
            with SlideExporter(settings.pptx_path) as exporter:
                for idx, task in enumerate(tasks):
                    _check_cancel(cancel)
                    _wait_if_paused(pause, cancel)

                    out_path = settings.output_dir / task.filename
                    task.output_path = out_path
                    if out_path.exists() and not settings.overwrite:
                        task.status = "略過"
                        task.progress = "100%"
                        emit(idx, status="略過", progress=100, message="檔案已存在")
                        continue

                    emit(idx, status="轉檔中", progress=5, page=task.page)
                    png_path = tmp_path / f"slide_{task.page:04d}.png"

                    try:
                        exporter.export(task.page, png_path, export_w, export_h)
                    except Exception as exc:
                        task.status = "失敗"
                        task.progress = "0%"
                        emit(idx, status="失敗", message=str(exc))
                        continue

                    emit(idx, progress=55, page=task.page)
                    _check_cancel(cancel)
                    _wait_if_paused(pause, cancel)

                    try:
                        render_slide_to_tiff(png_path, out_path, settings, aspect)
                        task.status = "完成"
                        task.progress = "100%"
                        emit(idx, status="完成", progress=100, page=task.page)
                    except Exception as exc:
                        task.status = "失敗"
                        emit(idx, status="失敗", message=str(exc))

    except PowerPointExportError:
        raise
    except Exception as exc:
        if "PowerPoint" in str(exc) or "Dispatch" in str(exc):
            raise RuntimeError(
                "無法啟動 PowerPoint。請確認已安裝 Microsoft PowerPoint。"
            ) from exc
        raise

    return tasks
