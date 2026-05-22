"""Main Tkinter application matching Claude Design mockup."""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from pptx2tiff.converter import ConversionCancelled, convert_pptx
from pptx2tiff.gui.preview_dialog import PreviewDialog
from pptx2tiff.gui.settings_panel import SettingsPanel
from pptx2tiff.gui.slide_panel import SlidePanel
from pptx2tiff.gui.task_panel import TaskPanel
from pptx2tiff.gui.theme import LIGHT, Theme, configure_root, configure_ttk, toggle_theme, ui_font
from pptx2tiff.models import ConvertProgress, TaskItem
from pptx2tiff.pptx_loader import load_slides
from pptx2tiff.app_icon import apply_window_icon
from pptx2tiff.rasterize_win32 import is_powerpoint_installed
from pptx2tiff.thumbnails import cache_dir_for, thumbnail_path


class Pptx2TiffApp:
    def __init__(self, root: tk.Tk, theme: Theme = LIGHT) -> None:
        self.root = root
        self.theme = theme
        self.pptx_path: Path | None = None
        self.queued_pages: list[int] = []
        self._task_status: dict[int, dict[str, str]] = {}

        self._busy = False
        self._paused = False
        self._cancel_event = threading.Event()
        self._pause_event = threading.Event()
        self._thumb_cancel = threading.Event()
        self._worker: threading.Thread | None = None

        configure_root(root, theme)
        self.style = ttk.Style(root)
        configure_ttk(self.style, theme)

        self.status_main = tk.StringVar(value="就緒")
        self.status_pptx = tk.StringVar(value="PPTX：尚未載入")
        self.status_output = tk.StringVar(value="輸出：—")
        self.status_meta = tk.StringVar(value="Python · Tkinter ttk · v0.1.0")

        self._build_layout()
        self._build_menu()
        self._bind_events()
        self._load_startup_file()

    def _build_menu(self) -> None:
        menubar = tk.Menu(self.root)
        self.root.configure(menu=menubar)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="開啟 PPTX…", command=self.choose_pptx)
        file_menu.add_separator()
        file_menu.add_command(label="離開", command=self.root.quit)
        menubar.add_cascade(label="檔案", menu=file_menu)

        edit_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="編輯", menu=edit_menu)
        edit_menu.add_command(label="全選", command=lambda: self.slide_panel.select_all())
        edit_menu.add_command(label="清除選取", command=lambda: self.slide_panel.clear_selection())

        view_menu = tk.Menu(menubar, tearoff=0)
        view_menu.add_checkbutton(label="深色主題", command=self._toggle_dark_theme)
        menubar.add_cascade(label="檢視", menu=view_menu)

        menubar.add_cascade(label="工具", menu=tk.Menu(menubar, tearoff=0))

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="關於", command=self._show_about)
        menubar.add_cascade(label="說明", menu=help_menu)

    def _build_layout(self) -> None:
        t = self.theme
        main = ttk.Panedwindow(self.root, orient=tk.VERTICAL)
        main.pack(fill=tk.BOTH, expand=True)

        top = ttk.Frame(main, style="Surface.TFrame")
        bottom = ttk.Panedwindow(main, orient=tk.HORIZONTAL)
        main.add(top, weight=3)
        main.add(bottom, weight=2)

        self.slide_panel = SlidePanel(top, t, on_selection_changed=self._on_preview_selection_changed)
        self.slide_panel.pack(fill=tk.BOTH, expand=True)

        settings_wrap = ttk.Frame(bottom, style="Panel.TFrame")
        tasks_wrap = ttk.Frame(bottom, style="Surface.TFrame")
        bottom.add(settings_wrap, weight=3)
        bottom.add(tasks_wrap, weight=2)

        self.settings = SettingsPanel(settings_wrap, t, on_convert=self._on_convert)
        self.settings.pack(fill=tk.BOTH, expand=True)

        self.tasks = TaskPanel(
            tasks_wrap,
            t,
            on_convert=self._on_convert,
            convert_btn_text=self.settings.convert_btn_text,
        )
        self.tasks.pack(fill=tk.BOTH, expand=True)

        status = tk.Frame(self.root, bg=t.status_bg, height=24)
        status.pack(fill=tk.X, side=tk.BOTTOM)
        for var, width in [
            (self.status_main, 220),
            (self.status_pptx, 200),
            (self.status_output, 200),
            (self.status_meta, None),
        ]:
            kw = {"textvariable": var, "bg": t.status_bg, "fg": t.text_muted, "font": ui_font(t)}
            if width:
                kw["width"] = width
            tk.Label(status, anchor=tk.W, **kw).pack(side=tk.LEFT, padx=(8, 0))

    def _bind_events(self) -> None:
        self.slide_panel.bind("<<ChoosePptx>>", lambda _e: self.choose_pptx())
        self.slide_panel.bind("<<AddToQueue>>", lambda _e: self._add_to_queue())
        self.slide_panel.bind("<<PreviewSlide>>", lambda _e: self._preview_slide())
        self.settings.bind("<<ChooseOutput>>", lambda _e: self.choose_output())
        self.settings.bind("<<ClearTasks>>", lambda _e: self._clear_tasks())
        self.settings.bind("<<PreviewPage>>", lambda _e: self._preview_slide())
        self.tasks.bind("<<OpenOutput>>", lambda _e: self._open_output())
        self.tasks.bind("<<ClearTasks>>", lambda _e: self._clear_tasks())
        self.tasks.bind("<<CancelTasks>>", lambda _e: self._cancel_convert())
        self.tasks.bind("<<PauseTasks>>", lambda _e: self._toggle_pause())

    def _load_startup_file(self) -> None:
        cwd = Path.cwd()
        pptx_files = sorted(cwd.glob("*.pptx"))
        if pptx_files:
            self._open_pptx(pptx_files[0])
        else:
            self.status_main.set("請選擇 PPTX 檔案")

    def _open_pptx(self, path: Path) -> None:
        try:
            slides = load_slides(path)
        except Exception as exc:
            messagebox.showerror("無法開啟", f"讀取 PPTX 失敗：\n{exc}")
            return

        self._thumb_cancel.set()
        self._thumb_cancel = threading.Event()

        self.pptx_path = path
        self.queued_pages.clear()
        self._task_status.clear()

        size_mb = path.stat().st_size / (1024 * 1024)
        slide_tuples = [(s.number, s.title) for s in slides]
        self.slide_panel.selected = set()
        self.slide_panel.load_slides(slide_tuples, path=str(path), size_mb=size_mb)
        self.root.title(f"PPTX → TIFF 轉檔工具 — {path.name}")
        self.status_pptx.set(f"PPTX：{len(slides)} 頁 · {size_mb:.1f} MB")
        self.status_main.set("正在載入預覽縮圖…")
        out = Path.cwd() / "output"
        self.settings.output_dir.set(str(out))

        self._refresh_task_list()
        self._start_thumbnail_loader([s.number for s in slides])

    def _start_thumbnail_loader(self, pages: list[int]) -> None:
        if not self.pptx_path:
            return

        def on_ready(page: int, img_path: Path) -> None:
            self.root.after(0, lambda: self.slide_panel.set_thumbnail(page, img_path))

        def on_error(msg: str) -> None:
            self.root.after(0, lambda: self.status_main.set(msg[:80]))

        def on_done_check() -> None:
            self.root.after(0, lambda: self.status_main.set("就緒"))

        cancel = self._thumb_cancel

        def work() -> None:
            from pptx2tiff.thumbnails import generate_thumbnails

            generate_thumbnails(
                self.pptx_path,
                pages,
                on_ready=on_ready,
                on_error=on_error,
                cancel_event=cancel,
            )
            if not cancel.is_set():
                on_done_check()

        threading.Thread(target=work, daemon=True).start()

    def choose_pptx(self) -> None:
        if self._busy:
            return
        path = filedialog.askopenfilename(title="選擇 PPTX 檔案", filetypes=[("PowerPoint", "*.pptx"), ("All", "*.*")])
        if path:
            self._open_pptx(Path(path))

    def choose_output(self) -> None:
        path = filedialog.askdirectory(title="選擇輸出資料夾")
        if path:
            self.settings.output_dir.set(path)

    def _on_preview_selection_changed(self) -> None:
        """Preview selection only — does not modify the conversion queue."""
        pass

    def _filename_for_page(self, page: int) -> str:
        assert self.pptx_path
        base = self.pptx_path.stem
        tpl = self.settings.filename_tpl.get()
        try:
            filename = tpl.format(pptx_name=base, page=page)
        except (KeyError, ValueError):
            filename = f"{base}_p{page:03d}.tif"
        if not filename.lower().endswith((".tif", ".tiff")):
            filename += ".tif"
        return filename

    def _refresh_task_list(self) -> None:
        tasks = []
        for page in self.queued_pages:
            st = self._task_status.get(page, {})
            tasks.append(
                {
                    "page": page,
                    "page_label": f"p{page:02d}",
                    "filename": self._filename_for_page(page),
                    "status": st.get("status", "等待中"),
                    "progress": st.get("progress", "0%"),
                }
            )
        self.tasks.set_tasks(tasks)
        self.settings.update_convert_label(len(self.queued_pages))
        if not self._busy:
            self.tasks.set_status("就緒" if tasks else "尚無任務")
        s = self.settings
        self.status_output.set(f"輸出：{s.paper_size.get()} · {s.dpi.get()} dpi · {s.color_mode.get()}")

    def _add_to_queue(self) -> None:
        if self._busy:
            return
        if not self.pptx_path:
            messagebox.showwarning("未選擇檔案", "請先選擇 PPTX 檔案。")
            return
        selected = self.slide_panel.get_selected_pages()
        if not selected:
            messagebox.showwarning("未選取頁面", "請先在預覽區選取要加入的投影片。")
            return

        added = 0
        for page in selected:
            if page not in self.queued_pages:
                self.queued_pages.append(page)
                self._task_status.setdefault(page, {"status": "等待中", "progress": "0%"})
                added += 1

        if added == 0:
            messagebox.showinfo("加入轉檔", "選取的頁面已在轉檔清單中。")
        else:
            self.status_main.set(f"已加入 {added} 頁至轉檔清單")
        self._refresh_task_list()

    def _preview_slide(self) -> None:
        if not self.pptx_path:
            messagebox.showwarning("未選擇檔案", "請先選擇 PPTX 檔案。")
            return
        page = self.slide_panel.preview_page
        if page is None:
            selected = self.slide_panel.get_selected_pages()
            if len(selected) != 1:
                messagebox.showinfo("預覽", "請選取單一投影片，或雙擊縮圖預覽。")
                return
            page = selected[0]

        cache = cache_dir_for(self.pptx_path)
        img_path = thumbnail_path(cache, page)
        title = f"{page:02d} {self.slide_panel.slide_title(page)}"

        if img_path.exists():
            PreviewDialog(self.root, self.theme, title=title, image_path=img_path)
            return

        self.status_main.set(f"正在產生第 {page} 頁預覽…")

        def on_ready(p: int, path: Path) -> None:
            def show() -> None:
                self.slide_panel.set_thumbnail(p, path)
                PreviewDialog(self.root, self.theme, title=title, image_path=path)
                self.status_main.set("就緒")

            self.root.after(0, show)

        def on_error(msg: str) -> None:
            self.root.after(0, lambda: messagebox.showerror("預覽失敗", msg))

        from pptx2tiff.thumbnails import generate_thumbnails

        threading.Thread(
            target=lambda: generate_thumbnails(
                self.pptx_path, [page], on_ready=on_ready, on_error=on_error
            ),
            daemon=True,
        ).start()

    def _clear_tasks(self) -> None:
        if self._busy:
            return
        self.queued_pages.clear()
        self._task_status.clear()
        self.tasks.set_tasks([])
        self.tasks.set_status("尚無任務")
        self.settings.update_convert_label(0)
        self.status_main.set("就緒")

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.tasks.set_convert_enabled(not busy)

    def _on_progress(self, progress: ConvertProgress) -> None:
        page = progress.task.page
        if progress.task.status:
            self._task_status[page] = {
                "status": progress.task.status,
                "progress": progress.task.progress,
            }

        def update() -> None:
            idx = self.queued_pages.index(page) if page in self.queued_pages else progress.task_index
            self.tasks.update_task(
                idx,
                page_label=progress.task.page_label,
                filename=progress.task.filename,
                status=progress.task.status,
                progress=progress.task.progress,
            )
            self.tasks.set_status("● 轉檔中…", busy=True)
            self.status_main.set(
                progress.message or f"正在轉檔 第 {progress.current_page} 頁 …"
            )
            done, total = progress.overall_done, progress.overall_total
            pct = int(done / total * 100) if total else 0
            self.tasks.overall_text.set(f"{done} / {total} ({pct}%)")
            self.tasks.overall_bar.configure(maximum=max(total, 1), value=done)

        self.root.after(0, update)

    def _on_convert(self) -> None:
        if self._busy:
            return
        if not self.pptx_path:
            messagebox.showwarning("未選擇檔案", "請先選擇 PPTX 檔案。")
            return
        if not self.queued_pages:
            messagebox.showwarning("轉檔清單為空", "請在預覽區選取投影片後，按「加入轉檔」。")
            return

        try:
            settings = self.settings.build_settings(self.pptx_path, list(self.queued_pages))
        except ValueError as exc:
            messagebox.showerror("設定錯誤", str(exc))
            return

        for page in self.queued_pages:
            self._task_status[page] = {"status": "等待中", "progress": "0%"}
        self._refresh_task_list()

        self._cancel_event.clear()
        self._pause_event.clear()
        self._paused = False
        self._set_busy(True)
        self.tasks.set_status("● 轉檔中…", busy=True)
        self.status_main.set(f"正在轉檔…（{len(self.queued_pages)} 頁）")

        def work() -> None:
            try:
                results = convert_pptx(
                    settings,
                    on_progress=self._on_progress,
                    cancel_event=self._cancel_event,
                    pause_event=self._pause_event,
                )
                self.root.after(0, lambda: self._on_convert_done(results))
            except ConversionCancelled:
                self.root.after(0, lambda: self._on_convert_finished("已取消"))
            except Exception as exc:
                self.root.after(0, lambda: self._on_convert_error(exc))

        self._worker = threading.Thread(target=work, daemon=True)
        self._worker.start()

    def _on_convert_done(self, results: list[TaskItem]) -> None:
        for item in results:
            self._task_status[item.page] = {"status": item.status, "progress": item.progress}
        self._refresh_task_list()
        failed = sum(1 for t in results if t.status == "失敗")
        if failed:
            self._on_convert_finished(f"完成（{failed} 項失敗）")
            messagebox.showwarning("轉檔結果", f"{failed} 個頁面轉檔失敗，請查看任務清單。")
        else:
            self._on_convert_finished("轉檔完成")
            if self.settings.open_after.get():
                self._open_output()

    def _on_convert_error(self, exc: Exception) -> None:
        self._on_convert_finished("轉檔失敗")
        messagebox.showerror("轉檔失敗", str(exc))

    def _on_convert_finished(self, status: str) -> None:
        self._set_busy(False)
        self.tasks.set_status(status, busy=False)
        self.status_main.set(status)
        self._refresh_task_list()

    def _cancel_convert(self) -> None:
        if self._busy:
            self._cancel_event.set()
            self._pause_event.clear()
            self.status_main.set("正在取消…")

    def _toggle_pause(self) -> None:
        if not self._busy:
            return
        self._paused = not self._paused
        if self._paused:
            self._pause_event.set()
            self.tasks.set_status("⏸ 已暫停", busy=False)
            self.status_main.set("已暫停")
        else:
            self._pause_event.clear()
            self.tasks.set_status("● 轉檔中…", busy=True)
            self.status_main.set("繼續轉檔…")

    def _open_output(self) -> None:
        path = self.settings.output_dir.get().strip() or str(Path.cwd() / "output")
        target = Path(path)
        target.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(target)  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.run(["open", str(target)], check=False)
        else:
            subprocess.run(["xdg-open", str(target)], check=False)

    def _toggle_dark_theme(self) -> None:
        self.theme = toggle_theme(self.theme)
        configure_ttk(self.style, self.theme)
        self.root.configure(bg=self.theme.bg)
        self.slide_panel.set_theme(self.theme)
        self.settings.set_theme(self.theme)
        self.tasks.set_theme(self.theme)

    def _show_about(self) -> None:
        messagebox.showinfo(
            "關於",
            "PPTX → TIFF 轉檔工具\n"
            "Windows：Microsoft PowerPoint COM 匯出\n"
            "Tkinter ttk · 設計稿：Claude Design",
        )


def _warn_missing_powerpoint(root: tk.Tk) -> None:
    if is_powerpoint_installed():
        return
    if sys.platform != "win32":
        message = (
            "此程式需在 Windows 上搭配 Microsoft PowerPoint 才能轉檔與預覽投影片。\n\n"
            "轉檔功能可能無法正常運作。"
        )
    else:
        message = (
            "未偵測到 Microsoft PowerPoint。\n\n"
            "投影片預覽與轉檔功能可能無法正常運作。"
            "請安裝 Microsoft PowerPoint 後再使用本程式。"
        )
    messagebox.showwarning("PowerPoint 未安裝", message, parent=root)


def run_app() -> None:
    root = tk.Tk()
    apply_window_icon(root)
    Pptx2TiffApp(root)
    root.after(0, _warn_missing_powerpoint, root)
    root.mainloop()
