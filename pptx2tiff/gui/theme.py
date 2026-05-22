"""Tkinter ttk native theme (light / dark) from Claude Design mockup."""

from __future__ import annotations

import sys
import tkinter as tk
import tkinter.font as tkfont
import tkinter.ttk as ttk
from dataclasses import dataclass, replace


@dataclass(frozen=True)
class Theme:
    name: str
    bg: str
    surface: str
    panel: str
    border: str
    text: str
    text_muted: str
    accent: str
    accent_light: str
    success: str
    warning: str
    danger: str
    thumb_bg: str
    thumb_line: str
    menubar_bg: str
    status_bg: str
    font_family: str = "Microsoft JhengHei UI" if sys.platform == "win32" else "PingFang TC"
    body_size: int = 9
    title_size: int = 9


LIGHT = Theme(
    name="light",
    bg="#F0F0F0",
    surface="#FFFFFF",
    panel="#FAFAFA",
    border="#C8C8C8",
    text="#1A1A1A",
    text_muted="#5A5A5A",
    accent="#0078D7",
    accent_light="#E5F1FB",
    success="#107C10",
    warning="#CA5010",
    danger="#C42B1C",
    thumb_bg="#F8F8F8",
    thumb_line="#D0D0D0",
    menubar_bg="#F3F3F3",
    status_bg="#F0F0F0",
)

DARK = Theme(
    name="dark",
    bg="#2D2D2D",
    surface="#383838",
    panel="#333333",
    border="#555555",
    text="#F3F3F3",
    text_muted="#B0B0B0",
    accent="#4CC2FF",
    accent_light="#1A3A52",
    success="#6CCB5F",
    warning="#FCE100",
    danger="#FF6B6B",
    thumb_bg="#404040",
    thumb_line="#606060",
    menubar_bg="#2D2D2D",
    status_bg="#252525",
)

THEME = LIGHT


def configure_root(root: tk.Tk, theme: Theme = LIGHT) -> None:
    root.configure(bg=theme.bg)
    root.title("PPTX → TIFF 轉檔工具")
    root.minsize(960, 640)
    root.geometry("1100x720")


def configure_ttk(style: ttk.Style, theme: Theme) -> None:
    style.theme_use("clam")
    font = (theme.font_family, theme.body_size)
    style.configure(".", background=theme.bg, foreground=theme.text, font=font)
    style.configure("TFrame", background=theme.bg)
    style.configure("Surface.TFrame", background=theme.surface)
    style.configure("Panel.TFrame", background=theme.panel)
    style.configure("TLabel", background=theme.bg, foreground=theme.text, font=font)
    style.configure("Surface.TLabel", background=theme.surface, foreground=theme.text, font=font)
    style.configure("Muted.TLabel", background=theme.bg, foreground=theme.text_muted, font=font)
    style.configure("SurfaceMuted.TLabel", background=theme.surface, foreground=theme.text_muted, font=font)
    style.configure("Accent.TLabel", background=theme.accent, foreground="#FFFFFF", font=font)
    style.configure("TButton", padding=(8, 4))
    style.configure("Accent.TButton", background=theme.accent, foreground="#FFFFFF")
    style.map("Accent.TButton", background=[("active", theme.accent)])
    style.configure(
        "TEntry",
        fieldbackground=theme.surface,
        foreground=theme.text,
        bordercolor=theme.border,
        lightcolor=theme.border,
        darkcolor=theme.border,
    )
    style.configure("TCombobox", fieldbackground=theme.surface, foreground=theme.text)
    style.configure("TNotebook", background=theme.panel, borderwidth=0)
    style.configure("TNotebook.Tab", background=theme.bg, padding=(10, 4))
    style.map("TNotebook.Tab", background=[("selected", theme.surface)])
    style.configure(
        "Treeview",
        background=theme.surface,
        fieldbackground=theme.surface,
        foreground=theme.text,
        rowheight=22,
    )
    style.configure("Treeview.Heading", background=theme.bg, foreground=theme.text, font=font)
    style.configure(
        "Horizontal.TProgressbar",
        troughcolor=theme.border,
        background=theme.accent,
    )
    style.configure("TPanedwindow", background=theme.border)


def apply_theme(root: tk.Misc, theme: Theme) -> None:
    root.configure(bg=theme.bg)


def ui_font(theme: Theme, size: int | None = None, bold: bool = False) -> tuple[str, int, str]:
    spec = (theme.font_family, size or theme.body_size)
    return (*spec, "bold") if bold else spec


def mono_font(theme: Theme) -> tkfont.Font:
    family = "Consolas" if sys.platform == "win32" else "Menlo"
    return tkfont.Font(family=family, size=theme.body_size)


def toggle_theme(current: Theme) -> Theme:
    return DARK if current.name == "light" else LIGHT


def accent_button(parent: tk.Misc, theme: Theme, **kwargs) -> tk.Button:
    """Primary action button (tk.Button for reliable accent styling on Windows)."""
    btn = tk.Button(
        parent,
        bg=theme.accent,
        fg="#FFFFFF",
        activebackground=theme.accent,
        activeforeground="#FFFFFF",
        disabledforeground="#CCCCCC",
        relief=tk.FLAT,
        cursor="hand2",
        padx=14,
        pady=6,
        font=(theme.font_family, theme.body_size, "bold"),
        **kwargs,
    )
    return btn
