"""Large slide preview dialog."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import ttk

from PIL import Image, ImageTk

from pptx2tiff.gui.theme import Theme, ui_font


class PreviewDialog(tk.Toplevel):
    def __init__(
        self,
        master: tk.Misc,
        theme: Theme,
        *,
        title: str,
        image_path: Path | None = None,
        message: str = "",
    ) -> None:
        super().__init__(master)
        self.theme = theme
        self.title(f"預覽 — {title}")
        self.geometry("820x620")
        self.minsize(400, 300)
        self.transient(master)
        self.grab_set()

        header = tk.Frame(self, bg=theme.surface, padx=12, pady=8)
        header.pack(fill=tk.X)
        tk.Label(header, text=title, bg=theme.surface, fg=theme.text, font=ui_font(theme, 11, True)).pack(
            anchor=tk.W
        )

        body = ttk.Frame(self, padding=8)
        body.pack(fill=tk.BOTH, expand=True)

        self._photo: ImageTk.PhotoImage | None = None
        self.canvas = tk.Canvas(body, bg=theme.thumb_bg, highlightthickness=1, highlightbackground=theme.border)
        vsb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.canvas.yview)
        hsb = ttk.Scrollbar(body, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        if image_path and image_path.exists():
            self._show_image(image_path)
        else:
            self.canvas.create_text(
                20,
                20,
                text=message or "尚無預覽圖，請等待縮圖載入完成。",
                anchor=tk.NW,
                fill=theme.text_muted,
                font=ui_font(theme),
            )

        ttk.Button(self, text="關閉", command=self.destroy).pack(pady=8)

    def _show_image(self, path: Path) -> None:
        with Image.open(path) as im:
            img = im.convert("RGB")
            max_w, max_h = 760, 520
            img.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
            self._photo = ImageTk.PhotoImage(img)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, image=self._photo, anchor=tk.NW)
        self.canvas.configure(scrollregion=(0, 0, self._photo.width(), self._photo.height()))
