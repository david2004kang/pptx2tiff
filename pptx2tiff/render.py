"""Render exported slide images to TIFF with sizing and color options."""

from __future__ import annotations

from pathlib import Path

from PIL import Image

from pptx2tiff.models import ConvertSettings
from pptx2tiff.paper_sizes import paper_pixels


def _flatten_rgba(img: Image.Image, background: tuple[int, int, int] = (255, 255, 255)) -> Image.Image:
    if img.mode != "RGBA":
        return img.convert("RGB")
    base = Image.new("RGB", img.size, background)
    base.paste(img, mask=img.split()[3])
    return base


def _fit_on_canvas(img: Image.Image, canvas_w: int, canvas_h: int, mode: str) -> Image.Image:
    canvas = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
    iw, ih = img.size

    if mode == "original":
        x = (canvas_w - iw) // 2
        y = (canvas_h - ih) // 2
        canvas.paste(img, (x, y))
        return canvas

    if mode == "stretch":
        resized = img.resize((canvas_w, canvas_h), Image.Resampling.LANCZOS)
        return resized

    if mode == "fit":
        scale = min(canvas_w / iw, canvas_h / ih)
    elif mode == "fit_height":
        scale = canvas_h / ih
    elif mode == "fit_width":
        scale = canvas_w / iw
    else:
        scale = min(canvas_w / iw, canvas_h / ih)

    nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
    resized = img.resize((nw, nh), Image.Resampling.LANCZOS)
    x = (canvas_w - nw) // 2
    y = (canvas_h - nh) // 2
    canvas.paste(resized, (x, y))
    return canvas


def _apply_color_mode(img: Image.Image, color_mode: str) -> Image.Image:
    if color_mode == "Grayscale":
        return img.convert("L")
    if color_mode == "1-bit":
        gray = img.convert("L")
        return gray.point(lambda p: 255 if p > 127 else 0, mode="1")
    if color_mode == "CMYK":
        return img.convert("CMYK")
    return img.convert("RGB")


def _tiff_save_kwargs(settings: ConvertSettings) -> dict:
    compression = settings.compression.upper()
    if compression == "NONE":
        comp = "raw"
    elif compression == "LZW":
        comp = "tiff_lzw"
    elif compression == "ZIP":
        comp = "tiff_adobe_deflate"
    elif compression == "JPEG":
        comp = "jpeg"
    else:
        comp = "tiff_lzw"
    return {"compression": comp, "dpi": (settings.dpi, settings.dpi)}


def render_slide_to_tiff(
    source_png: Path,
    output_tiff: Path,
    settings: ConvertSettings,
    slide_aspect: float,
) -> None:
    output_tiff.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(source_png) as im:
        img = im.convert("RGBA") if im.mode in ("RGBA", "LA", "P") else im.convert("RGB")
        if settings.flatten:
            img = _flatten_rgba(img) if img.mode == "RGBA" else img
        else:
            img = img.convert("RGB")

        canvas_w, canvas_h = paper_pixels(
            settings.paper_code,
            settings.dpi,
            settings.orientation,
            slide_aspect,
        )
        placed = _fit_on_canvas(img, canvas_w, canvas_h, settings.convert_mode)
        final = _apply_color_mode(placed, settings.color_mode)

        save_kw = _tiff_save_kwargs(settings)
        if settings.compression.upper() == "JPEG":
            save_kw["quality"] = 92
        final.save(output_tiff, format="TIFF", **save_kw)
