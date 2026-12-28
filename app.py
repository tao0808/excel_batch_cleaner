# -*- coding: utf-8 -*-
"""Excel 批量清洗工具的桌面窗口。

运行：python app.py
"""

from __future__ import annotations

import queue
import threading
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from cleaner import FileResult, process_folder


class CleanerApp:
    """一个窗口：选择文件夹，清洗其中的 Excel，并在日志里显示统计。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.queue: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None

        self.root.title("Excel 批量清洗工具")
        self.root.minsize(680, 460)
        self._center(760, 520)
        self._build()
        # 定时从队列取出后台线程传来的日志和错误，再在主线程里更新界面
        self.root.after(100, self._poll)

    def _center(self, width: int, height: int) -> None:
        self.root.update_idletasks()
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        x = max((screen_w - width) // 2, 0)
        y = max((screen_h - height) // 2, 0)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def _font(self, size: int = 10, bold: bool = False) -> tuple[str, int] | tuple[str, int, str]:
        families = set(tkfont.families(self.root))
        if "Microsoft YaHei UI" in families:
            name = "Microsoft YaHei UI"
        elif "Microsoft YaHei" in families:
            name = "Microsoft YaHei"
        else:
            name = "TkDefaultFont"
        if bold:
            return (name, size, "bold")
        return (name, size)

    def _build(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(2, weight=1)
        padding = {"padx": 16, "pady": 8}

        header = ttk.Frame(self.root)
        header.grid(row=0, column=0, sticky="ew", **padding)
        ttk.Label(header, text="Excel 批量清洗工具", font=self._font(16, bold=True)).pack(anchor="w")
        ttk.Label(
            header,
            text="选择一个文件夹，清洗其中所有 .xlsx 和 .xls：删除空行、去除重复行，数字空值填 0，文本空值填“无”。",
            font=self._font(10),
            wraplength=700,
        ).pack(anchor="w", pady=(6, 0))

        actions = ttk.Frame(self.root)
        actions.grid(row=1, column=0, sticky="ew", padx=16)
        self.start_button = ttk.Button(actions, text="选择文件夹并开始", command=self.start)
        self.start_button.pack(side="left")
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(actions, textvariable=self.status_var, font=self._font(10)).pack(side="left", padx=12)

        log_frame = ttk.Frame(self.root)
        log_frame.grid(row=2, column=0, sticky="nsew", padx=16, pady=12)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log = tk.Text(log_frame, wrap="word", font=self._font(10), state="disabled", relief="solid", bd=1)
        scroll = ttk.Scrollbar(log_frame, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")

        self._append(
            "清洗规则：删除整行都为空的记录，再删除完全重复的行，最后填充剩余空值。\n"
            "统计口径：原始行数不含表头；缺失单元格是去掉空行后、填充前仍为空的格子；"
            "重复行数是被删掉的多余重复行。\n"
            "结果会写到所选文件夹下的 output 目录，并生成 report.xlsx。"
        )

    def _append(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def start(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        folder = filedialog.askdirectory(title="选择包含 Excel 的文件夹")
        if not folder:
            return

        self._clear()
        self._append(f"已选择文件夹：{folder}")
        self._append("同名输出文件会被覆盖。请先关闭 Excel 中已打开的结果文件。")
        self.status_var.set("正在处理…")
        self.start_button.configure(state="disabled")

        self.worker = threading.Thread(target=self._run, args=(folder,), daemon=True)
        self.worker.start()

    def _run(self, folder: str) -> None:
        """在后台线程中清洗，避免窗口卡住。界面更新全部通过队列交回主线程。"""

        try:
            results = process_folder(
                folder,
                on_log=lambda text: self.queue.put(("log", text)),
                on_error=lambda title, message: self.queue.put(("error", title, message)),
            )
        except PermissionError as exc:
            self.queue.put(("fatal", "权限错误", f"没有权限完成操作：\n{exc}"))
            return
        except OSError as exc:
            self.queue.put(("fatal", "无法访问", f"无法读取文件夹或写入结果：\n{exc}"))
            return
        except Exception as exc:
            self.queue.put(("fatal", "处理失败", f"发生未预期的错误：\n{exc}"))
            return
        self.queue.put(("done", folder, results))

    def _poll(self) -> None:
        while True:
            try:
                item = self.queue.get_nowait()
            except queue.Empty:
                break
            kind = item[0]
            if kind == "log":
                self._append(item[1])
            elif kind == "error":
                _, title, message = item
                messagebox.showerror(title, message, parent=self.root)
            elif kind == "fatal":
                _, title, message = item
                self.status_var.set("未完成")
                self.start_button.configure(state="normal")
                messagebox.showerror(title, message, parent=self.root)
            elif kind == "done":
                _, folder, results = item
                self._finish(folder, results)
        self.root.after(100, self._poll)

    def _finish(self, folder: str, results: list[FileResult]) -> None:
        self.start_button.configure(state="normal")
        if not results:
            self.status_var.set("没有找到表格")
            messagebox.showinfo(
                "没有找到表格",
                "这个文件夹里没有 .xlsx 或 .xls 文件。\n请选择表格所在的文件夹本身，而不是它的上一级。",
                parent=self.root,
            )
            return

        success = sum(result.success for result in results)
        failed = len(results) - success
        self.status_var.set(f"完成：成功 {success}，失败 {failed}")
        report = Path(folder) / "output" / "report.xlsx"
        messagebox.showinfo(
            "处理完成",
            f"成功 {success} 个，失败 {failed} 个。\n\n"
            f"清洗后的表格和汇总报告在：\n{report.parent}\n\n"
            f"统计报告：\n{report}",
            parent=self.root,
        )


def main() -> None:
    root = tk.Tk()
    # 使用系统主题，让按钮和文字在 Windows 上看起来更接近普通桌面程序
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    CleanerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
