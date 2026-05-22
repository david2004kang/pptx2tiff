"""ISO paper sizes in millimetres."""

from __future__ import annotations

# (width_mm, height_mm) portrait
A_SIZES_MM: dict[str, tuple[float, float]] = {
    "A0": (841.0, 1189.0),
    "A1": (594.0, 841.0),
    "A2": (420.0, 594.0),
    "A3": (297.0, 420.0),
    "A4": (210.0, 297.0),
    "A5": (148.0, 210.0),
    "A6": (105.0, 148.0),
}

B_SIZES_MM: dict[str, tuple[float, float]] = {
    "B0": (1000.0, 1414.0),
    "B1": (707.0, 1000.0),
    "B2": (500.0, 707.0),
    "B3": (353.0, 500.0),
    "B4": (250.0, 353.0),
    "B5": (176.0, 250.0),
    "B6": (125.0, 176.0),
}


def paper_size_mm(code: str) -> tuple[float, float]:
    if code in A_SIZES_MM:
        return A_SIZES_MM[code]
    if code in B_SIZES_MM:
        return B_SIZES_MM[code]
    return A_SIZES_MM["A4"]


def paper_pixels(
    code: str,
    dpi: int,
    orientation: str,
    slide_aspect: float | None = None,
) -> tuple[int, int]:
    w_mm, h_mm = paper_size_mm(code)
    if orientation == "landscape":
        w_mm, h_mm = h_mm, w_mm
    elif orientation == "auto" and slide_aspect and slide_aspect > 1:
        w_mm, h_mm = h_mm, w_mm

    w_px = max(1, int(w_mm * dpi / 25.4))
    h_px = max(1, int(h_mm * dpi / 25.4))
    return w_px, h_px


def format_dims_label(code: str) -> str:
    w, h = paper_size_mm(code)
    return f"{int(w)} × {int(h)} mm"
