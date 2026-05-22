"""Conversion task list panel."""

from __future__ import annotations

import tkinter as tk
from collections.abc import Callable
from tkinter import ttk

from pptx2tiff.gui.theme import Theme, accent_button, ui_font


class TaskPanel(ttk.Frame):
    def __init__(
        self,
        master: tk.Misc,
        theme: Theme,
        *,
        on_convert: Callable[[], None] | None = None,
        convert_btn_text: tk.StringVar | None = None,
        **kwargs,
    ) -> None:
        super().__init__(master, style="Surface.TFrame", **kwargs)
        self.theme = theme
        self.on_convert = on_convert
        self.summary = tk.StringVar(value="0 個任務")
        self.done_label = tk.StringVar(value="完成 0")
        self.status_pill = tk.StringVar(value="就緒")
        self.overall_text = tk.StringVar(value="0 / 0 (0%)")
        self._tasks: list[dict] = []
        self.convert_btn_text = convert_btn_text or tk.StringVar(value="▶ 開始轉檔（0 頁）")
        self.convert_btn: tk.Button | None = None
        self._build()

    def _build(self) -> None:
        t = self.theme
        header = tk.Frame(self, bg=t.surface, padx=8, pady=6)
        header.pack(fill=tk.X)
        tk.Label(header, text="轉檔任務清單", bg=t.surface, fg=t.text, font=ui_font(t, bold=True)).pack(side=tk.LEFT)
        tk.Label(header, textvariable=self.summary, bg=t.surface, fg=t.text_muted, font=ui_font(t)).pack(
            side=tk.LEFT, padx=(10, 0)
        )
        tk.Label(header, textvariable=self.done_label, bg=t.surface, fg=t.success, font=ui_font(t)).pack(
            side=tk.LEFT, padx=(8, 0)
        )
        self.pill = tk.Label(header, textvariable=self.status_pill, bg=t.accent_light, fg=t.accent, font=ui_font(t), padx=6)
        self.pill.pack(side=tk.RIGHT)

        cols = ("idx", "page", "filename", "status", "progress")
        tree_frame = ttk.Frame(self, style="Surface.TFrame")
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=10)
        headings = {"idx": "#", "page": "頁碼", "filename": "輸出檔名", "status": "狀態", "progress": "進度"}
        widths = {"idx": 36, "page": 48, "filename": 200, "status": 72, "progress": 64}
        for col in cols:
            self.tree.heading(col, text=headings[col])
            self.tree.column(col, width=widths[col], anchor=tk.W)
        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        footer = tk.Frame(self, bg=t.surface, padx=8, pady=6)
        footer.pack(fill=tk.X)
        tk.Label(footer, text="整體進度", bg=t.surface, fg=t.text, font=ui_font(t)).pack(side=tk.LEFT)
        tk.Label(footer, textvariable=self.overall_text, bg=t.surface, fg=t.text_muted, font=ui_font(t)).pack(
            side=tk.LEFT, padx=(8, 0)
        )
        self.overall_bar = ttk.Progressbar(footer, mode="determinate", length=120)
        self.overall_bar.pack(side=tk.LEFT, padx=8)

        btns = tk.Frame(self, bg=t.surface, padx=8, pady=6)
        btns.pack(fill=tk.X)

        self.convert_btn = accent_button(
            btns,
            t,
            textvariable=self.convert_btn_text,
            command=self.on_convert or (lambda: self.event_generate("<<StartConvert>>")),
        )
        self.convert_btn.pack(side=tk.LEFT, padx=(0, 10))

        for text, event in [
            ("⏸ 暫停", "<<PauseTasks>>"),
            ("■ 取消", "<<CancelTasks>>"),
            ("清空", "<<ClearTasks>>"),
            ("📁 開啟輸出資料夾", "<<OpenOutput>>"),
        ]:
            ttk.Button(btns, text=text, command=lambda e=event: self.event_generate(e)).pack(side=tk.LEFT, padx=(0, 4))

    def set_convert_enabled(self, enabled: bool) -> None:
        if self.convert_btn:
            self.convert_btn.configure(state=tk.NORMAL if enabled else tk.DISABLED)

    def set_tasks(self, tasks: list[dict]) -> None:
        self._tasks = [dict(t) for t in tasks]
        self._redraw_tree()

    def update_task(self, index: int, **fields) -> None:
        if 0 <= index < len(self._tasks):
            self._tasks[index].update(fields)
            self._redraw_tree()

    def _redraw_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        done = 0
        for i, task in enumerate(self._tasks, start=1):
            status = task.get("status", "等待中")
            if status in ("完成", "略過", "失敗"):
                done += 1
            self.tree.insert(
                "",
                tk.END,
                iid=str(i - 1),
                values=(
                    i,
                    task.get("page_label", ""),
                    task.get("filename", ""),
                    status,
                    task.get("progress", "0%"),
                ),
            )
        total = len(self._tasks)
        self.summary.set(f"{total} 個任務")
        self.done_label.set(f"完成 {done}")
        pct = int(done / total * 100) if total else 0
        self.overall_text.set(f"{done} / {total} ({pct}%)")
        self.overall_bar.configure(maximum=max(total, 1), value=done)

    def set_status(self, text: str, busy: bool = False) -> None:
        self.status_pill.set(text)
        t = self.theme
        if busy:
            self.pill.configure(bg=t.accent_light, fg=t.accent)
        else:
            self.pill.configure(bg=t.panel, fg=t.text_muted)

    def set_theme(self, theme: Theme) -> None:
        self.theme = theme
        if self.convert_btn:
            self.convert_btn.configure(bg=theme.accent, activebackground=theme.accent)
