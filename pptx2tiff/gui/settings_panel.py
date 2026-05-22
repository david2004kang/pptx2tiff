"""Output settings (size / advanced / output tabs)."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

from pathlib import Path

from pptx2tiff.gui.theme import Theme, ui_font
from pptx2tiff.models import ConvertSettings
from pptx2tiff.paper_sizes import format_dims_label

A_SIZES = ["A0", "A1", "A2", "A3", "A4", "A5", "A6"]
B_SIZES = ["B0", "B1", "B2", "B3", "B4", "B5", "B6"]
MODES = [
    ("original", "維持原大小"),
    ("stretch", "改變大小比例（拉伸）"),
    ("fit", "維持大小比例（縮放至內）"),
    ("fit_height", "符合頁面高度"),
    ("fit_width", "符合頁面寬度"),
]
MODE_HINTS = {
    "fit": "等比例縮放，整張投影片完整放入紙張內，邊緣會留白邊。",
}


class SettingsPanel(ttk.Frame):
    def __init__(self, master: tk.Misc, theme: Theme, on_convert: callable, **kwargs) -> None:
        super().__init__(master, style="Panel.TFrame", **kwargs)
        self.theme = theme
        self.on_convert = on_convert

        self.series = tk.StringVar(value="A")
        self.paper_size = tk.StringVar(value="A3")
        self.orientation = tk.StringVar(value="portrait")
        self.convert_mode = tk.StringVar(value="fit")
        self.flatten = tk.BooleanVar(value=True)
        self.dpi = tk.StringVar(value="300")
        self.color_mode = tk.StringVar(value="RGB")
        self.compression = tk.StringVar(value="LZW")
        self.output_dir = tk.StringVar(value="")
        self.filename_tpl = tk.StringVar(value="{pptx_name}_p{page:03d}.tif")
        self.convert_btn_text = tk.StringVar(value="▶ 開始轉檔（0 頁）")
        self.workers = tk.StringVar(value="1")

        self._build()

    def _build(self) -> None:
        t = self.theme
        header = tk.Frame(self, bg=t.panel, padx=8, pady=4)
        header.pack(fill=tk.X)
        tk.Label(header, text="輸出設定", bg=t.panel, fg=t.text, font=ui_font(t, bold=True)).pack(side=tk.LEFT)
        tk.Label(
            header,
            text="設定套用於轉檔清單中的頁面",
            bg=t.panel,
            fg=t.text_muted,
            font=ui_font(t),
        ).pack(side=tk.RIGHT)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        self.tab_size = ttk.Frame(self.notebook, style="Surface.TFrame")
        self.tab_adv = ttk.Frame(self.notebook, style="Surface.TFrame")
        self.tab_out = ttk.Frame(self.notebook, style="Surface.TFrame")
        self.notebook.add(self.tab_size, text="尺寸 / 模式")
        self.notebook.add(self.tab_adv, text="進階")
        self.notebook.add(self.tab_out, text="輸出")

        self._build_size_tab()
        self._build_adv_tab()
        self._build_out_tab()

        actions = tk.Frame(self, bg=t.panel, padx=8, pady=6)
        actions.pack(fill=tk.X)
        ttk.Button(actions, text="清空任務清單", command=lambda: self.event_generate("<<ClearTasks>>")).pack(
            side=tk.LEFT
        )
        ttk.Button(actions, text="🔍 預覽單頁", command=lambda: self.event_generate("<<PreviewPage>>")).pack(
            side=tk.LEFT, padx=6
        )
        # Primary "開始轉檔" button is on the task panel (right side) for visibility.

    def _build_size_tab(self) -> None:
        t = self.theme
        frame = self.tab_size
        pad = {"padx": 8, "pady": 4, "sticky": tk.W}

        size_group = ttk.LabelFrame(frame, text="紙張尺寸", padding=8)
        size_group.pack(fill=tk.X, **{"padx": 8, "pady": 8})

        tk.Label(size_group, text="類別", font=ui_font(t)).grid(row=0, column=0, sticky=tk.W, pady=2)
        series_cb = ttk.Combobox(
            size_group,
            textvariable=self.series,
            values=["A 系列 (A0–A6)", "B 系列 (B0–B6)", "自訂"],
            state="readonly",
            width=18,
        )
        series_cb.grid(row=0, column=1, sticky=tk.W, padx=8)
        series_cb.bind("<<ComboboxSelected>>", self._on_series_change)

        tk.Label(size_group, text="尺寸", font=ui_font(t)).grid(row=1, column=0, sticky=tk.W, pady=2)
        self.size_cb = ttk.Combobox(size_group, textvariable=self.paper_size, values=A_SIZES, state="readonly", width=8)
        self.size_cb.grid(row=1, column=1, sticky=tk.W, padx=8)
        self.dim_label = tk.Label(size_group, text=format_dims_label("A3"), font=ui_font(t), fg=t.text_muted)
        self.dim_label.grid(row=1, column=2, sticky=tk.W)
        self.size_cb.bind("<<ComboboxSelected>>", self._update_dims)

        tk.Label(size_group, text="方向", font=ui_font(t)).grid(row=2, column=0, sticky=tk.W, pady=(8, 2))
        orient_frame = tk.Frame(size_group)
        orient_frame.grid(row=2, column=1, columnspan=2, sticky=tk.W, padx=8)
        for val, label in [("portrait", "直向"), ("landscape", "橫向"), ("auto", "自動")]:
            ttk.Radiobutton(orient_frame, text=label, variable=self.orientation, value=val).pack(side=tk.LEFT, padx=(0, 8))

        mode_group = ttk.LabelFrame(frame, text="轉檔模式（如何把投影片放進紙張）", padding=8)
        mode_group.pack(fill=tk.X, padx=8, pady=4)
        for val, label in MODES:
            ttk.Radiobutton(mode_group, text=label, variable=self.convert_mode, value=val, command=self._update_hint).pack(
                anchor=tk.W, pady=1
            )
        self.hint_label = tk.Label(mode_group, text=MODE_HINTS["fit"], fg=t.text_muted, font=ui_font(t), wraplength=360, justify=tk.LEFT)
        self.hint_label.pack(anchor=tk.W, pady=(6, 0))

        flat_row = ttk.Frame(frame, style="Surface.TFrame")
        flat_row.pack(fill=tk.X, padx=8, pady=8)
        ttk.Checkbutton(
            flat_row,
            text="平面化 — 將透明度與多圖層合併為單一影像（建議勾選）",
            variable=self.flatten,
        ).pack(anchor=tk.W)

    def _build_adv_tab(self) -> None:
        frame = self.tab_adv
        t = self.theme
        grid = tk.Frame(frame, padx=12, pady=12)
        grid.pack(fill=tk.BOTH, expand=True)

        rows = [
            ("DPI", self.dpi, ["72", "150", "300", "600", "自訂"]),
            ("色彩模式", self.color_mode, ["RGB", "CMYK", "Grayscale", "1-bit"]),
            ("TIFF 壓縮", self.compression, ["None", "LZW", "ZIP", "JPEG"]),
        ]
        for r, (label, var, values) in enumerate(rows):
            tk.Label(grid, text=label, font=ui_font(t)).grid(row=r, column=0, sticky=tk.W, pady=6)
            ttk.Combobox(grid, textvariable=var, values=values, state="readonly", width=16).grid(
                row=r, column=1, sticky=tk.W, padx=8
            )

        tk.Label(grid, text="並行緒", font=ui_font(t)).grid(row=3, column=0, sticky=tk.W, pady=6)
        ttk.Combobox(grid, textvariable=self.workers, values=["1", "2", "4", "8"], state="readonly", width=8).grid(
            row=3, column=1, sticky=tk.W, padx=8
        )

    def _build_out_tab(self) -> None:
        frame = self.tab_out
        t = self.theme
        grid = tk.Frame(frame, padx=12, pady=12)
        grid.pack(fill=tk.BOTH, expand=True)

        tk.Label(grid, text="輸出資料夾", font=ui_font(t)).grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(grid, textvariable=self.output_dir, width=36).grid(row=0, column=1, sticky=tk.W, padx=8)
        ttk.Button(grid, text="瀏覽…", command=lambda: self.event_generate("<<ChooseOutput>>")).grid(row=0, column=2)

        tk.Label(grid, text="檔名範本", font=ui_font(t)).grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(grid, textvariable=self.filename_tpl, width=36).grid(row=1, column=1, columnspan=2, sticky=tk.W, padx=8, pady=4)

        self.overwrite = tk.BooleanVar(value=False)
        self.open_after = tk.BooleanVar(value=True)
        ttk.Checkbutton(grid, text="覆寫既有檔案", variable=self.overwrite).grid(row=2, column=1, sticky=tk.W, pady=4)
        ttk.Checkbutton(grid, text="轉檔完成後開啟資料夾", variable=self.open_after).grid(row=3, column=1, sticky=tk.W)

    def _on_series_change(self, _event: tk.Event | None = None) -> None:
        val = self.series.get()
        if "B" in val:
            self.size_cb.configure(values=B_SIZES)
            self.paper_size.set("B3")
        elif "自訂" in val:
            self.size_cb.configure(values=["自訂"])
            self.paper_size.set("自訂")
        else:
            self.size_cb.configure(values=A_SIZES)
            self.paper_size.set("A3")
        self._update_dims()

    def _update_dims(self, _event: tk.Event | None = None) -> None:
        code = self.paper_size.get()
        if code in A_SIZES or code in B_SIZES:
            self.dim_label.configure(text=format_dims_label(code))
        else:
            self.dim_label.configure(text="")

    def build_settings(self, pptx_path: Path, pages: list[int]) -> ConvertSettings:
        dpi_raw = self.dpi.get()
        dpi = 300 if dpi_raw == "自訂" else int(dpi_raw)
        series = self.series.get()
        paper = self.paper_size.get()
        if "自訂" in series or paper == "自訂":
            paper = "A4"
        workers = max(1, int(self.workers.get() or "1"))
        out = self.output_dir.get().strip() or str(Path.cwd() / "output")
        return ConvertSettings(
            pptx_path=pptx_path,
            output_dir=Path(out),
            pages=pages,
            dpi=dpi,
            paper_code=paper,
            orientation=self.orientation.get(),
            convert_mode=self.convert_mode.get(),
            flatten=self.flatten.get(),
            color_mode=self.color_mode.get(),
            compression=self.compression.get(),
            filename_template=self.filename_tpl.get(),
            overwrite=self.overwrite.get(),
            workers=workers,
        )

    def _update_hint(self) -> None:
        self.hint_label.configure(text=MODE_HINTS.get(self.convert_mode.get(), ""))

    def update_convert_label(self, count: int) -> None:
        self.convert_btn_text.set(f"▶ 開始轉檔（{count} 頁）")

    def set_theme(self, theme: Theme) -> None:
        self.theme = theme
