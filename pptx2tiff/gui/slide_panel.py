"""Slide preview grid with multi-select (preview only, not task queue)."""

from __future__ import annotations

import re
import tkinter as tk
from pathlib import Path
from tkinter import ttk
from typing import Callable

from PIL import Image, ImageTk

from pptx2tiff.gui.theme import Theme, ui_font

COLUMNS = 3
THUMB_W = 148
THUMB_H = 100
CELL_PAD = 8


def parse_range(text: str, total: int) -> set[int]:
    selected: set[int] = set()
    for part in re.split(r"[,，\s]+", text.strip()):
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            try:
                start, end = int(a), int(b)
            except ValueError:
                continue
            for n in range(min(start, end), max(start, end) + 1):
                if 1 <= n <= total:
                    selected.add(n)
        else:
            try:
                n = int(part)
            except ValueError:
                continue
            if 1 <= n <= total:
                selected.add(n)
    return selected


class SlidePanel(ttk.Frame):
    def __init__(
        self,
        master: tk.Misc,
        theme: Theme,
        on_selection_changed: Callable[[], None] | None = None,
        **kwargs,
    ) -> None:
        super().__init__(master, style="Surface.TFrame", **kwargs)
        self.theme = theme
        self.on_selection_changed = on_selection_changed
        self.slides: list[tuple[int, str]] = []
        self.selected: set[int] = set()
        self._last_click = 0
        self._cells: dict[int, dict] = {}
        self._photos: dict[int, ImageTk.PhotoImage] = {}
        self.preview_page: int | None = None

        self.file_path = tk.StringVar(value="尚未選擇 PPTX 檔案")
        self.range_text = tk.StringVar(value="")
        self.count_label = tk.StringVar(value="共 0 頁")
        self.selected_label = tk.StringVar(value="已選 0 頁")

        self._build()

    def _build(self) -> None:
        t = self.theme
        header = tk.Frame(self, bg=t.surface, padx=8, pady=6)
        header.pack(fill=tk.X)

        tk.Label(header, text="投影片預覽", bg=t.surface, fg=t.text, font=ui_font(t, bold=True)).pack(side=tk.LEFT)
        tk.Label(header, textvariable=self.count_label, bg=t.surface, fg=t.text_muted, font=ui_font(t)).pack(
            side=tk.LEFT, padx=(12, 0)
        )
        self.badge = tk.Label(
            header,
            textvariable=self.selected_label,
            bg=t.accent,
            fg="#FFFFFF",
            font=ui_font(t),
            padx=8,
            pady=2,
        )
        self.badge.pack(side=tk.LEFT, padx=(8, 0))
        tk.Label(
            header,
            text="點選預覽選取 / 雙擊放大 / 加入轉檔排程",
            bg=t.surface,
            fg=t.text_muted,
            font=ui_font(t),
        ).pack(side=tk.RIGHT)

        path_bar = tk.Frame(self, bg=t.bg, padx=8, pady=4)
        path_bar.pack(fill=tk.X)
        tk.Label(path_bar, textvariable=self.file_path, bg=t.bg, fg=t.text, font=ui_font(t), anchor=tk.W).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(path_bar, text="📁 選擇 PPTX…", command=self._pick_file).pack(side=tk.RIGHT, padx=(4, 0))

        tools = tk.Frame(self, bg=t.surface, padx=8, pady=4)
        tools.pack(fill=tk.X)
        for text, cmd in [
            ("全選", self.select_all),
            ("清除", self.clear_selection),
            ("反選", self.invert_selection),
        ]:
            ttk.Button(tools, text=text, command=cmd).pack(side=tk.LEFT, padx=(0, 4))
        tk.Label(tools, text="範圍：", bg=t.surface, fg=t.text, font=ui_font(t)).pack(side=tk.LEFT, padx=(12, 4))
        ttk.Entry(tools, textvariable=self.range_text, width=18).pack(side=tk.LEFT)
        ttk.Button(tools, text="套用", command=self.apply_range).pack(side=tk.LEFT, padx=4)
        ttk.Button(tools, text="加入轉檔", command=self._add_to_queue).pack(side=tk.LEFT, padx=4)

        container = ttk.Frame(self, style="Surface.TFrame")
        container.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        self.canvas = tk.Canvas(container, bg=t.surface, highlightthickness=0)
        vsb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.grid_frame = tk.Frame(self.canvas, bg=t.surface)
        self.canvas_window = self.canvas.create_window((0, 0), window=self.grid_frame, anchor=tk.NW)
        self.grid_frame.bind("<Configure>", self._on_frame_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

    def _add_to_queue(self) -> None:
        self.event_generate("<<AddToQueue>>", when="tail")

    def _on_frame_configure(self, _event: tk.Event) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfig(self.canvas_window, width=event.width)

    def set_theme(self, theme: Theme) -> None:
        self.theme = theme
        t = theme
        self.badge.configure(bg=t.accent)
        self.canvas.configure(bg=t.surface)
        self.grid_frame.configure(bg=t.surface)
        for num, cell in self._cells.items():
            self._paint_cell(num, cell)

    def load_slides(self, slides: list[tuple[int, str]], path: str = "", size_mb: float | None = None) -> None:
        self.slides = slides
        self._photos.clear()
        self.count_label.set(f"共 {len(slides)} 頁")
        if path:
            suffix = f" ({size_mb:.1f} MB)" if size_mb else ""
            self.file_path.set(f"📂 {path}{suffix}")
        for child in self.grid_frame.winfo_children():
            child.destroy()
        self._cells.clear()
        for i, (num, title) in enumerate(slides):
            self._build_cell(i, num, title)
        self._update_labels()

    def set_thumbnail(self, page: int, image_path: Path) -> None:
        cell = self._cells.get(page)
        if not cell or not image_path.exists():
            return
        try:
            with Image.open(image_path) as im:
                im = im.convert("RGB")
                im.thumbnail((THUMB_W, THUMB_H), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(im)
            self._photos[page] = photo
            canvas: tk.Canvas = cell["thumb"]
            canvas.delete("all")
            canvas.create_image(THUMB_W // 2, THUMB_H // 2, image=photo)
            cell["has_image"] = True
        except OSError:
            pass

    def _build_cell(self, index: int, num: int, title: str) -> None:
        t = self.theme
        row, col = divmod(index, COLUMNS)
        outer = tk.Frame(self.grid_frame, bg=t.surface, padx=CELL_PAD, pady=CELL_PAD)
        outer.grid(row=row, column=col, sticky=tk.NW)

        card = tk.Frame(outer, bg=t.surface, highlightthickness=2, highlightbackground=t.border)
        card.pack()

        top = tk.Frame(card, bg=t.surface)
        top.pack(fill=tk.X, padx=4, pady=(4, 0))
        var = tk.BooleanVar(value=num in self.selected)
        cb = tk.Checkbutton(
            top,
            variable=var,
            bg=t.surface,
            activebackground=t.surface,
            command=lambda n=num, v=var: self._toggle_check(n, v),
        )
        cb.pack(side=tk.LEFT)

        thumb = tk.Canvas(card, width=THUMB_W, height=THUMB_H, bg=t.thumb_bg, highlightthickness=1, highlightbackground=t.border)
        thumb.pack(padx=6, pady=4)
        self._draw_placeholder(thumb)

        footer = tk.Frame(card, bg=t.surface)
        footer.pack(fill=tk.X, padx=6, pady=(0, 6))
        tk.Label(footer, text=f"{num:02d}", bg=t.surface, fg=t.text_muted, font=ui_font(t)).pack(side=tk.LEFT)
        tk.Label(footer, text=title, bg=t.surface, fg=t.text, font=ui_font(t), anchor=tk.W).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0)
        )

        def click(_e: tk.Event, slide_num: int = num) -> None:
            self._click_slide(slide_num, shift=bool(_e.state & 0x0001), ctrl=bool(_e.state & 0x0004))

        def dblclick(_e: tk.Event, slide_num: int = num) -> None:
            self.preview_page = slide_num
            self.event_generate("<<PreviewSlide>>", when="tail")

        for w in (card, thumb, footer):
            w.bind("<Button-1>", click)
            w.bind("<Double-Button-1>", dblclick)

        self._cells[num] = {"outer": outer, "card": card, "var": var, "thumb": thumb, "has_image": False}

    def _draw_placeholder(self, canvas: tk.Canvas) -> None:
        t = self.theme
        canvas.delete("all")
        w, h = THUMB_W, THUMB_H
        canvas.create_text(w // 2, h // 2, text="載入中…", fill=t.text_muted, font=ui_font(t))
        canvas.create_rectangle(12, 12, w - 12, 28, fill=t.thumb_line, outline="")
        canvas.create_rectangle(12, 36, w - 40, 44, fill=t.thumb_line, outline="")

    def _paint_cell(self, num: int, cell: dict) -> None:
        t = self.theme
        selected = num in self.selected
        cell["var"].set(selected)
        cell["card"].configure(
            highlightbackground=t.accent if selected else t.border,
            highlightthickness=3 if selected else 1,
        )
        cell["thumb"].configure(highlightbackground=t.accent if selected else t.border)

    def _notify_selection(self) -> None:
        self._update_labels()
        if self.on_selection_changed:
            self.on_selection_changed()

    def _toggle_check(self, num: int, var: tk.BooleanVar) -> None:
        if var.get():
            self.selected.add(num)
        else:
            self.selected.discard(num)
        self._last_click = num
        self._refresh_cells()
        self._notify_selection()

    def _click_slide(self, num: int, *, shift: bool, ctrl: bool) -> None:
        if shift and self._last_click:
            a, b = sorted((self._last_click, num))
            rng = {n for n, _ in self.slides if a <= n <= b}
            if ctrl:
                self.selected ^= rng
            else:
                self.selected = rng
        elif ctrl:
            if num in self.selected:
                self.selected.discard(num)
            else:
                self.selected.add(num)
        else:
            if num in self.selected and len(self.selected) == 1:
                self.selected.clear()
            else:
                self.selected = {num}
        self._last_click = num
        self._refresh_cells()
        self._notify_selection()

    def _refresh_cells(self) -> None:
        for num, cell in self._cells.items():
            self._paint_cell(num, cell)

    def _update_labels(self) -> None:
        self.selected_label.set(f"已選 {len(self.selected)} 頁")

    def select_all(self) -> None:
        self.selected = {n for n, _ in self.slides}
        self._refresh_cells()
        self._notify_selection()

    def clear_selection(self) -> None:
        self.selected.clear()
        self._refresh_cells()
        self._notify_selection()

    def invert_selection(self) -> None:
        all_nums = {n for n, _ in self.slides}
        self.selected = all_nums - self.selected
        self._refresh_cells()
        self._notify_selection()

    def apply_range(self) -> None:
        nums = {n for n, _ in self.slides}
        self.selected = parse_range(self.range_text.get(), max(nums) if nums else 0) & nums
        self._refresh_cells()
        self._notify_selection()

    def get_selected_pages(self) -> list[int]:
        return sorted(self.selected)

    def slide_title(self, page: int) -> str:
        for num, title in self.slides:
            if num == page:
                return title
        return f"投影片 {page}"

    def _pick_file(self) -> None:
        self.event_generate("<<ChoosePptx>>", when="tail")
