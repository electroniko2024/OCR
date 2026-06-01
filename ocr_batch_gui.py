from __future__ import annotations

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from converter import convert_pdf_to_docx


class OcrBatchApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("OCR 批量 PDF 转 Word")
        self.geometry("900x560")
        self.minsize(760, 480)

        self.pdfs: list[Path] = []
        self.output_dir = tk.StringVar(value=str(Path.home() / "Desktop"))
        self.status = tk.StringVar(value="就绪")
        self.progress = tk.DoubleVar(value=0)
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.running = False

        self._build_ui()
        self.after(100, self._poll_events)

    def _build_ui(self) -> None:
        toolbar = ttk.Frame(self, padding=12)
        toolbar.pack(fill="x")

        self.add_button = ttk.Button(toolbar, text="添加 PDF", command=self.add_pdfs)
        self.add_button.pack(side="left")
        self.remove_button = ttk.Button(toolbar, text="移除选中", command=self.remove_selected)
        self.remove_button.pack(side="left", padx=(8, 0))
        self.clear_button = ttk.Button(toolbar, text="清空列表", command=self.clear_pdfs)
        self.clear_button.pack(side="left", padx=(8, 0))
        self.output_button = ttk.Button(toolbar, text="选择保存位置", command=self.pick_output_dir)
        self.output_button.pack(side="left", padx=(8, 0))
        self.start_button = ttk.Button(toolbar, text="开始转换", command=self.start_conversion)
        self.start_button.pack(side="left", padx=(8, 0))

        ttk.Label(toolbar, textvariable=self.status).pack(side="right")

        body = ttk.Frame(self, padding=(12, 0, 12, 8))
        body.pack(fill="both", expand=True)

        list_frame = ttk.Frame(body)
        list_frame.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(list_frame, selectmode="extended")
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.configure(yscrollcommand=scrollbar.set)

        output_frame = ttk.Frame(self, padding=(12, 0, 12, 8))
        output_frame.pack(fill="x")
        ttk.Label(output_frame, text="保存位置：").pack(side="left")
        ttk.Entry(output_frame, textvariable=self.output_dir).pack(side="left", fill="x", expand=True)

        progress_frame = ttk.Frame(self, padding=(12, 0, 12, 8))
        progress_frame.pack(fill="x")
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress, maximum=100)
        self.progress_bar.pack(fill="x")

        log_frame = ttk.Frame(self, padding=(12, 0, 12, 12))
        log_frame.pack(fill="both")
        self.log = tk.Text(log_frame, height=10, wrap="word")
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log.yview)
        log_scroll.pack(side="right", fill="y")
        self.log.configure(yscrollcommand=log_scroll.set)

    def add_pdfs(self) -> None:
        files = filedialog.askopenfilenames(title="选择 PDF 文件", filetypes=[("PDF 文件", "*.pdf")])
        if not files:
            return

        existing = {path.resolve() for path in self.pdfs}
        added = 0
        for file_name in files:
            path = Path(file_name)
            resolved = path.resolve()
            if resolved in existing:
                continue
            self.pdfs.append(path)
            existing.add(resolved)
            self.listbox.insert(tk.END, str(path))
            added += 1
        self._log(f"已添加 {added} 个 PDF。")

    def remove_selected(self) -> None:
        selected = list(self.listbox.curselection())
        if not selected:
            return
        for index in reversed(selected):
            self.listbox.delete(index)
            del self.pdfs[index]
        self._log(f"已移除 {len(selected)} 个 PDF。")

    def clear_pdfs(self) -> None:
        self.pdfs.clear()
        self.listbox.delete(0, tk.END)
        self.progress.set(0)
        self._log("已清空 PDF 列表。")

    def pick_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="选择 Word 保存位置")
        if folder:
            self.output_dir.set(folder)

    def start_conversion(self) -> None:
        if self.running:
            return
        if not self.pdfs:
            messagebox.showwarning("提示", "请先添加至少一个 PDF 文件。")
            return

        output_dir = Path(self.output_dir.get()).expanduser()
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("错误", f"无法创建保存位置：{exc}")
            return

        self.running = True
        self.progress.set(0)
        self._set_controls_enabled(False)
        self.status.set("转换中")
        self._log(f"保存位置：{output_dir}")

        pdfs = list(self.pdfs)
        thread = threading.Thread(target=self._worker, args=(pdfs, output_dir), daemon=True)
        thread.start()

    def _worker(self, pdfs: list[Path], output_dir: Path) -> None:
        total = len(pdfs)
        success = 0
        failed = 0
        for index, pdf in enumerate(pdfs, 1):
            self.events.put(("log", f"[{index}/{total}] 开始转换：{pdf}"))
            try:
                output = convert_pdf_to_docx(pdf, output_dir)
            except Exception as exc:  # noqa: BLE001
                failed += 1
                self.events.put(("log", f"[{index}/{total}] 失败：{pdf.name}；原因：{exc}"))
            else:
                success += 1
                self.events.put(("log", f"[{index}/{total}] 完成：{output}"))
            self.events.put(("progress", index / total * 100))
        self.events.put(("done", (success, failed)))

    def _poll_events(self) -> None:
        while True:
            try:
                kind, payload = self.events.get_nowait()
            except queue.Empty:
                break

            if kind == "log":
                self._log(str(payload))
            elif kind == "progress":
                self.progress.set(float(payload))
            elif kind == "done":
                success, failed = payload  # type: ignore[misc]
                self.running = False
                self.status.set(f"完成：成功 {success}，失败 {failed}")
                self._set_controls_enabled(True)
                self._log(f"全部处理结束：成功 {success} 个，失败 {failed} 个。")
                if failed:
                    messagebox.showwarning("完成", f"转换完成：成功 {success} 个，失败 {failed} 个。")
                else:
                    messagebox.showinfo("完成", f"全部转换完成：成功 {success} 个。")

        self.after(100, self._poll_events)

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        for button in (self.add_button, self.remove_button, self.clear_button, self.output_button, self.start_button):
            button.configure(state=state)

    def _log(self, message: str) -> None:
        self.log.insert(tk.END, message + "\n")
        self.log.see(tk.END)


if __name__ == "__main__":
    OcrBatchApp().mainloop()
