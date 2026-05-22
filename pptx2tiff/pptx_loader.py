"""Load slide metadata from PPTX files."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation

from pptx2tiff.models import SlideInfo


def _slide_title(slide) -> str:
    if slide.shapes.title and slide.shapes.title.text:
        return slide.shapes.title.text.strip()
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            return shape.text_frame.text.strip()[:80]
    return ""


def load_slides(path: Path) -> list[SlideInfo]:
    prs = Presentation(str(path))
    slides: list[SlideInfo] = []
    for idx, slide in enumerate(prs.slides, start=1):
        title = _slide_title(slide) or f"投影片 {idx}"
        slides.append(SlideInfo(number=idx, title=title))
    return slides


def presentation_aspect(path: Path) -> float:
    prs = Presentation(str(path))
    w = prs.slide_width
    h = prs.slide_height
    if not h:
        return 4 / 3
    return float(w) / float(h)
