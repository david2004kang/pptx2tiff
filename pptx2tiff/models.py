"""Data models for conversion."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class ConvertSettings:
    pptx_path: Path
    output_dir: Path
    pages: list[int]
    dpi: int = 300
    paper_code: str = "A3"
    orientation: str = "portrait"  # portrait | landscape | auto
    convert_mode: str = "fit"  # original | stretch | fit | fit_height | fit_width
    flatten: bool = True
    color_mode: str = "RGB"  # RGB | CMYK | Grayscale | 1-bit
    compression: str = "LZW"  # None | LZW | ZIP | JPEG
    filename_template: str = "{pptx_name}_p{page:03d}.tif"
    overwrite: bool = False
    workers: int = 1


@dataclass
class SlideInfo:
    number: int
    title: str


@dataclass
class TaskItem:
    page: int
    page_label: str
    filename: str
    status: str = "等待中"
    progress: str = "0%"
    output_path: Path | None = None
    error: str = ""


@dataclass
class ConvertProgress:
    task_index: int
    task: TaskItem
    overall_done: int
    overall_total: int
    current_page: int | None = None
    message: str = ""
