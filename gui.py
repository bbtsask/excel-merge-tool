#!/usr/bin/env python3
"""表格批量合并工具 - 图形界面版。

选文件夹、点按钮即可合并，不需要装 Python（打包成 exe 后）。
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from merge_tables import merge, write_xlsx


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("表格批量合并工具")
        self.geometry("560x460")
        self.minsize(520, 420)

        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar(value=str(Path.home() / "合并结果.xlsx"))
        self.dedupe_var = tk.BooleanVar(value=True)
        self.source_var = tk.BooleanVar(value=True)

        pad = {"padx": 14, "pady": 6}
        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=8, pady=8)

        ttk.Label(frame, text="1. 选择放待合并文件的文件夹（.xlsx / .csv 可混排）").pack(
            anchor="w", **pad)
        row = ttk.Frame(frame)
        row.pack(fill="x", padx=14)
        ttk.Entry(row, textvariable=self.folder_var).pack(
            side="left", fill="x", expand=True)
        ttk.Button(row, text="浏览…", command=self.pick_folder).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="2. 合并结果保存到").pack(anchor="w", **pad)
        row = ttk.Frame(frame)
        row.pack(fill="x", padx=14)
        ttk.Entry(row, textvariable=self.output_var).pack(
            side="left", fill="x", expand=True)
        ttk.Button(row, text="浏览…", command=self.pick_output).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="3. 选项").pack(anchor="w", **pad)
        opts = ttk.Frame(frame)
        opts.pack(anchor="w", padx=14)
        ttk.Checkbutton(opts, text="按整行去重", variable=self.dedupe_var).pack(side="left")
        ttk.Checkbutton(opts, text="标注每行来源文件", variable=self.source_var).pack(
            side="left", padx=(18, 0))

        self.merge_btn = ttk.Button(frame, text="开始合并", command=self.start_merge)
        self.merge_btn.pack(pady=16, ipadx=30, ipady=6)

        self.log = tk.Text(frame, height=9, state="disabled", wrap="word")
        self.log.pack(fill="both", expand=True, padx=14, pady=(0, 8))

    def pick_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择待合并文件夹")
        if folder:
            self.folder_var.set(folder)
            # 默认把结果放在所选文件夹的上一级，避免结果被下次合并误读
            self.output_var.set(str(Path(folder).parent / "合并结果.xlsx"))

    def pick_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="保存合并结果", defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")], initialfile="合并结果.xlsx")
        if path:
            self.output_var.set(path)

    def write_log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def start_merge(self) -> None:
        folder = Path(self.folder_var.get().strip())
        output = Path(self.output_var.get().strip())
        if not folder.is_dir():
            messagebox.showwarning("还没选文件夹", "请先选择放待合并文件的文件夹。")
            return
        if output.suffix.lower() != ".xlsx":
            output = output.with_suffix(".xlsx")
            self.output_var.set(str(output))
        self.merge_btn.configure(state="disabled", text="合并中…")
        threading.Thread(
            target=self.run_merge, args=(folder, output), daemon=True).start()

    def run_merge(self, folder: Path, output: Path) -> None:
        try:
            columns, table, report = merge(
                folder, self.dedupe_var.get(), self.source_var.get())
            output.parent.mkdir(parents=True, exist_ok=True)
            write_xlsx(columns, table, output)
        except BaseException as exc:  # SystemExit / 文件被占用等都提示给用户
            self.after(0, self.merge_failed, str(exc))
            return
        lines = ["合并完成："]
        for item in report:
            extra = f"，跳过空行 {item['skipped_empty']}" if item["skipped_empty"] else ""
            lines.append(f"  {item['file']}：{item['rows']} 行{extra}")
        lines.append(f"共 {len(table)} 行 × {len(columns)} 列")
        lines.append(f"已保存到：{output}")
        self.after(0, self.merge_done, "\n".join(lines), output)

    def merge_done(self, text: str, output: Path) -> None:
        self.write_log(text)
        self.merge_btn.configure(state="normal", text="开始合并")
        if messagebox.askyesno("合并完成", "合并好了，要打开结果所在的文件夹吗？"):
            self.open_folder(output.parent)

    def merge_failed(self, message: str) -> None:
        self.write_log(f"合并失败：{message}")
        self.merge_btn.configure(state="normal", text="开始合并")
        messagebox.showerror("合并失败", message or "未知错误")

    @staticmethod
    def open_folder(folder: Path) -> None:
        if sys.platform.startswith("win"):
            os.startfile(folder)  # noqa: S606 - Windows 打开资源管理器
        elif sys.platform == "darwin":
            subprocess.run(["open", str(folder)], check=False)
        else:
            subprocess.run(["xdg-open", str(folder)], check=False)


if __name__ == "__main__":
    App().mainloop()
