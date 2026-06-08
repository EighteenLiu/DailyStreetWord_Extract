from __future__ import annotations

import argparse
import contextlib
import io
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from main import run


class SummaryApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("日报内容提取汇总表生成程序")
        self.geometry("920x640")
        self.minsize(780, 540)

        self.input_dir = tk.StringVar(value=str(Path("input").resolve()))
        self.template_path = tk.StringVar(value=str(Path("template/点位提取汇总_模板.xlsx").resolve()))
        self.output_path = tk.StringVar(value=str(Path("output/点位提取汇总表.xlsx").resolve()))
        self.log_dir = tk.StringVar(value=str(Path("logs").resolve()))
        self.cache_dir = tk.StringVar(value=str(Path("cache/docx").resolve()))
        self.default_street = tk.StringVar(value="")
        self.sheet_name = tk.StringVar(value="Sheet1")
        self.recursive = tk.BooleanVar(value=True)
        self.doc_mode = tk.StringVar(value="auto")

        self._messages: queue.Queue[tuple[str, str]] = queue.Queue()
        self._worker: threading.Thread | None = None

        self._configure_style()
        self._build_ui()
        self.after(120, self._drain_messages)

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "xpnative" in style.theme_names():
            style.theme_use("xpnative")

        style.configure("App.TFrame", background="#f6f7f9")
        style.configure("Panel.TFrame", background="#ffffff")
        style.configure("Panel.TLabel", background="#ffffff", foreground="#20242a", font=("Microsoft YaHei UI", 10))
        style.configure("Hint.TLabel", background="#ffffff", foreground="#667085", font=("Microsoft YaHei UI", 9))
        style.configure("Title.TLabel", background="#f6f7f9", foreground="#111827", font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("Primary.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Panel.TCheckbutton", background="#ffffff", foreground="#20242a", font=("Microsoft YaHei UI", 10))

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=18, style="App.TFrame")
        root.pack(fill=tk.BOTH, expand=True)

        header = ttk.Frame(root, style="App.TFrame")
        header.pack(fill=tk.X, pady=(0, 14))
        ttk.Label(header, text="日报内容提取汇总表生成程序", style="Title.TLabel").pack(side=tk.LEFT)

        panel = ttk.Frame(root, style="Panel.TFrame", padding=16)
        panel.pack(fill=tk.X)
        panel.columnconfigure(1, weight=1)

        self._path_row(panel, 0, "日报文件夹", self.input_dir, self._choose_input_dir)
        self._path_row(panel, 1, "模板文件", self.template_path, self._choose_template)
        self._path_row(panel, 2, "输出文件", self.output_path, self._choose_output)
        self._path_row(panel, 3, "日志目录", self.log_dir, self._choose_log_dir)
        self._path_row(panel, 4, "缓存目录", self.cache_dir, self._choose_cache_dir)

        options = ttk.Frame(panel, style="Panel.TFrame")
        options.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        options.columnconfigure(1, weight=1)
        options.columnconfigure(3, weight=1)

        ttk.Label(options, text="默认街道", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(options, textvariable=self.default_street).grid(row=0, column=1, sticky="ew", padx=(0, 14))
        ttk.Label(options, text="工作表", style="Panel.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 8))
        ttk.Entry(options, textvariable=self.sheet_name, width=12).grid(row=0, column=3, sticky="ew", padx=(0, 14))
        ttk.Checkbutton(
            options,
            text="递归读取子文件夹",
            variable=self.recursive,
            style="Panel.TCheckbutton",
        ).grid(row=0, column=4, sticky="w")

        advanced = ttk.Frame(panel, style="Panel.TFrame")
        advanced.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        ttk.Label(advanced, text="DOC 模式", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Combobox(
            advanced,
            textvariable=self.doc_mode,
            values=("auto", "pdf", "word"),
            state="readonly",
            width=12,
        ).grid(row=0, column=1, sticky="w")
        ttk.Label(
            advanced,
            text="word 最准确但慢；pdf 优先读同名 PDF；auto 优先读缓存，否则 Word 转换。",
            style="Hint.TLabel",
        ).grid(row=1, column=1, sticky="w", pady=(4, 0))

        actions = ttk.Frame(root, style="App.TFrame")
        actions.pack(fill=tk.X, pady=14)
        self.start_button = ttk.Button(actions, text="开始生成", style="Primary.TButton", command=self._start)
        self.start_button.pack(side=tk.LEFT)
        ttk.Button(actions, text="打开输出目录", command=self._open_output_dir).pack(side=tk.LEFT, padx=(10, 0))
        ttk.Button(actions, text="打开日志目录", command=self._open_log_dir).pack(side=tk.LEFT, padx=(10, 0))

        log_panel = ttk.Frame(root, style="Panel.TFrame", padding=12)
        log_panel.pack(fill=tk.BOTH, expand=True)
        ttk.Label(log_panel, text="运行状态", style="Panel.TLabel").pack(anchor="w")

        self.log_text = tk.Text(
            log_panel,
            height=12,
            wrap=tk.WORD,
            relief=tk.FLAT,
            bg="#111827",
            fg="#e5e7eb",
            insertbackground="#e5e7eb",
            font=("Consolas", 10),
        )
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        self._log("选择日报文件夹、模板文件和输出位置后点击开始生成。")

    def _path_row(self, parent: ttk.Frame, row: int, label: str, variable: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(row=row, column=0, sticky="w", pady=6, padx=(0, 10))
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", pady=6)
        ttk.Button(parent, text="选择", command=command).grid(row=row, column=2, sticky="ew", pady=6, padx=(10, 0))

    def _choose_input_dir(self) -> None:
        path = filedialog.askdirectory(title="选择日报文件夹", initialdir=self.input_dir.get() or ".")
        if path:
            self.input_dir.set(path)

    def _choose_template(self) -> None:
        path = filedialog.askopenfilename(
            title="选择模板文件",
            initialdir=str(Path(self.template_path.get()).parent if self.template_path.get() else Path.cwd()),
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if path:
            self.template_path.set(path)

    def _choose_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="选择输出文件",
            initialdir=str(Path(self.output_path.get()).parent if self.output_path.get() else Path.cwd()),
            initialfile=Path(self.output_path.get()).name or "点位提取汇总表.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
        )
        if path:
            self.output_path.set(path)

    def _choose_log_dir(self) -> None:
        path = filedialog.askdirectory(title="选择日志目录", initialdir=self.log_dir.get() or ".")
        if path:
            self.log_dir.set(path)

    def _choose_cache_dir(self) -> None:
        path = filedialog.askdirectory(title="选择缓存目录", initialdir=self.cache_dir.get() or ".")
        if path:
            self.cache_dir.set(path)

    def _start(self) -> None:
        if self._worker and self._worker.is_alive():
            return
        error = self._validate()
        if error:
            messagebox.showwarning("需要补充信息", error)
            return

        self.start_button.configure(state=tk.DISABLED)
        self._log("开始读取日报并生成汇总表...")
        self._worker = threading.Thread(target=self._run_worker, daemon=True)
        self._worker.start()

    def _validate(self) -> str:
        if not Path(self.input_dir.get()).is_dir():
            return "请选择有效的日报文件夹。"
        if not Path(self.template_path.get()).is_file():
            return "请选择有效的 Excel 模板文件。"
        if not self.output_path.get().strip():
            return "请选择输出文件路径。"
        if Path(self.output_path.get()).suffix.lower() != ".xlsx":
            return "输出文件必须是 .xlsx。"
        if not self.sheet_name.get().strip():
            return "工作表名称不能为空。"
        if not self.cache_dir.get().strip():
            return "缓存目录不能为空。"
        return ""

    def _run_worker(self) -> None:
        args = argparse.Namespace(
            input=self.input_dir.get(),
            template=self.template_path.get(),
            output=self.output_path.get(),
            sheet_name=self.sheet_name.get().strip(),
            default_street=self.default_street.get().strip(),
            recursive=self.recursive.get(),
            log_dir=self.log_dir.get(),
            doc_mode=self.doc_mode.get(),
            cache_dir=self.cache_dir.get(),
        )
        buffer = io.StringIO()
        try:
            with contextlib.redirect_stdout(buffer), contextlib.redirect_stderr(buffer):
                code = run(args)
            self._messages.put(("done", buffer.getvalue() + f"\n完成，退出码：{code}"))
        except Exception as exc:
            self._messages.put(("error", buffer.getvalue() + f"\n处理失败：{exc}"))

    def _drain_messages(self) -> None:
        try:
            while True:
                kind, message = self._messages.get_nowait()
                self._log(message.strip())
                if kind in {"done", "error"}:
                    self.start_button.configure(state=tk.NORMAL)
                    if kind == "done":
                        messagebox.showinfo("处理完成", "汇总表已生成。")
                    else:
                        messagebox.showerror("处理失败", "处理失败，请查看运行状态和日志。")
        except queue.Empty:
            pass
        self.after(120, self._drain_messages)

    def _log(self, message: str) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _open_output_dir(self) -> None:
        self._open_dir(Path(self.output_path.get()).parent)

    def _open_log_dir(self) -> None:
        self._open_dir(Path(self.log_dir.get()))

    def _open_dir(self, path: Path) -> None:
        path.mkdir(parents=True, exist_ok=True)
        import os

        os.startfile(path)


if __name__ == "__main__":
    SummaryApp().mainloop()
