# -*- coding: utf-8 -*-
import os
import re
import sys
import queue
import threading
import subprocess
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import pandas as pd
except ImportError:
    pd = None


APP_TITLE = "学生作业提交检查系统"


def clean_filename(filename):
    return re.sub(r'^\d{1,3}(?:\.\d{1,3}){3}_', '', filename)


def get_all_files(folder, folder_type, log):
    all_files = []
    if not os.path.isdir(folder):
        log(f"⚠️ 文件夹不存在：{folder}")
        return all_files

    for filename in os.listdir(folder):
        full_path = os.path.join(folder, filename)
        if not os.path.isfile(full_path):
            continue

        new_name = clean_filename(filename)
        current_name = filename
        if new_name != filename:
            new_path = os.path.join(folder, new_name)
            if not os.path.exists(new_path):
                os.rename(full_path, new_path)
                current_name = new_name
                log(f"已去除 IP 前缀：{filename} → {new_name}")
            else:
                log(f"⚠️ 重命名冲突，保留原文件：{filename}")

        all_files.append({
            "文件名": current_name,
            "文件路径": os.path.join(folder, current_name),
            "提交类型": folder_type
        })
    return all_files


def run_check(excel_path, submit_dir, output_path, log, set_progress):
    if pd is None:
        raise RuntimeError("缺少 pandas，请先运行安装依赖.bat。")

    if not os.path.isfile(excel_path):
        raise FileNotFoundError("找不到学生名单 Excel 文件。")
    if not os.path.isdir(submit_dir):
        raise FileNotFoundError("找不到提交文件夹。")

    log("正在读取 Excel 学生名单……")
    df = pd.read_excel(excel_path, header=None)
    if df.shape[1] == 0:
        raise ValueError("Excel 名单中没有姓名列。")

    name_set = set()
    for _, row in df.iterrows():
        if pd.isna(row[0]):
            continue
        name = str(row[0]).strip()
        if name and name != "【空行】":
            name_set.add(name)

    log(f"名单读取完成，有效学生人数：{len(name_set)}")
    set_progress(12)

    log("正在扫描正常提交文件……")
    normal_files = get_all_files(submit_dir, "正常提交", log)
    set_progress(32)
    log(f"正常提交文件：{len(normal_files)} 个")

    supplement_dir = os.path.join(submit_dir, "补交")
    log("正在扫描“补交”文件夹……")
    supplement_files = get_all_files(supplement_dir, "补交", log)
    set_progress(48)
    log(f"补交文件：{len(supplement_files)} 个")

    all_files = normal_files + supplement_files
    log(f"共扫描到文件：{len(all_files)} 个")

    name_match_files = {
        name: [item for item in all_files if name in item["文件名"]]
        for name in name_set
    }

    result_list = []
    not_submitted_list = []
    normal_count = supplement_count = both_count = found_count = 0

    log("正在逐一匹配学生提交情况……")
    total_rows = max(len(df), 1)

    for index, (_, row) in enumerate(df.iterrows(), start=1):
        if pd.isna(row[0]):
            result_list.append({
                "姓名": "【空行】", "状态": "空姓名", "提交类型": "",
                "文件数量": 0, "匹配文件名": ""
            })
            continue

        name = str(row[0]).strip()
        if not name or name == "【空行】":
            result_list.append({
                "姓名": "【空行】", "状态": "空姓名", "提交类型": "",
                "文件数量": 0, "匹配文件名": ""
            })
            continue

        matches = name_match_files.get(name, [])
        normal_list = [x for x in matches if x["提交类型"] == "正常提交"]
        supplement_list = [x for x in matches if x["提交类型"] == "补交"]

        if normal_list and supplement_list:
            status, submit_type = "正常提交+补交", "正常提交、补交"
            both_count += 1
            found_count += 1
        elif normal_list:
            status, submit_type = "正常提交", "正常提交"
            normal_count += 1
            found_count += 1
        elif supplement_list:
            status, submit_type = "补交", "补交"
            supplement_count += 1
            found_count += 1
        else:
            status, submit_type = "未找到文件", "未提交"
            not_submitted_list.append(name)

        filenames = "；".join(
            f'{item["提交类型"]}：{item["文件名"]}' for item in matches
        )
        result_list.append({
            "姓名": name,
            "状态": status,
            "提交类型": submit_type,
            "文件数量": len(matches),
            "匹配文件名": filenames
        })
        log(f"{name}：{status}（{len(matches)} 个文件）")
        set_progress(48 + int(index / total_rows * 30))

    unmatched_files = [
        item for item in all_files
        if not any(name in item["文件名"] for name in name_set)
    ]
    repeat_submit = {
        name: matches for name, matches in name_match_files.items()
        if len(matches) > 1
    }

    log("正在生成 Excel 检查结果……")
    result_df = pd.DataFrame(result_list)
    summary_df = pd.DataFrame([
        ["名单总人数", len(name_set)],
        ["已提交人数", found_count],
        ["正常提交人数", normal_count],
        ["补交人数", supplement_count],
        ["正常提交+补交人数", both_count],
        ["未提交人数", len(not_submitted_list)],
        ["正常提交文件数", len(normal_files)],
        ["补交文件数", len(supplement_files)],
        ["重复提交人数", len(repeat_submit)],
        ["名单外文件数", len(unmatched_files)]
    ], columns=["统计项目", "数量"])
    missing_df = pd.DataFrame(not_submitted_list, columns=["未提交姓名"])

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result_df.to_excel(writer, sheet_name="学生提交明细", index=False)
        summary_df.to_excel(writer, sheet_name="提交情况汇总", index=False)
        missing_df.to_excel(writer, sheet_name="未提交名单", index=False)

    set_progress(100)
    stats = {
        "total": len(name_set),
        "submitted": found_count,
        "normal": normal_count,
        "supplement": supplement_count,
        "both": both_count,
        "missing": len(not_submitted_list),
        "repeat": len(repeat_submit),
        "unmatched": len(unmatched_files),
        "normal_files": len(normal_files),
        "supplement_files": len(supplement_files),
        "output": output_path
    }

    log("=" * 45)
    log("检查完成！")
    log(f"名单人数：{len(name_set)}")
    log(f"已提交：{found_count} 人")
    log(f"未提交：{len(not_submitted_list)} 人")
    log(f"重复提交：{len(repeat_submit)} 人")
    log(f"名单外文件：{len(unmatched_files)} 个")
    log(f"结果已保存：{output_path}")
    return stats


class SubmissionApp:
    BG = "#F3F6FB"
    NAVY = "#17365D"
    BLUE = "#2878D0"
    TEXT = "#1F2937"
    MUTED = "#718096"
    GREEN = "#159A67"
    ORANGE = "#D98B19"
    RED = "#D94B4B"
    WHITE = "#FFFFFF"

    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1080x760")
        self.root.minsize(900, 650)
        self.root.configure(bg=self.BG)

        self.excel_var = tk.StringVar()
        self.folder_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="等待选择文件")
        self.progress_var = tk.IntVar(value=0)
        self.events = queue.Queue()
        self.last_output = None
        self.running = False

        self._setup_style()
        self._build_ui()
        self.root.after(100, self._poll_events)

    def _setup_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Blue.Horizontal.TProgressbar",
            troughcolor="#E5EAF2", background=self.BLUE,
            bordercolor="#E5EAF2", lightcolor=self.BLUE,
            darkcolor=self.BLUE, thickness=10
        )
        style.configure(
            "Treeview", background="white", fieldbackground="white",
            foreground=self.TEXT, rowheight=28, font=("Microsoft YaHei UI", 9)
        )
        style.configure(
            "Treeview.Heading", background="#EAF0F8",
            foreground=self.NAVY, font=("Microsoft YaHei UI", 9, "bold")
        )

    def _build_ui(self):
        header = tk.Frame(self.root, bg=self.NAVY, height=92)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header, text="▣", font=("Segoe UI Symbol", 28),
            fg="#9CCBFF", bg=self.NAVY
        ).pack(side="left", padx=(26, 12), pady=18)

        title_box = tk.Frame(header, bg=self.NAVY)
        title_box.pack(side="left", pady=17)
        tk.Label(
            title_box, text="学生作业提交检查系统",
            font=("Microsoft YaHei UI", 19, "bold"),
            fg="white", bg=self.NAVY
        ).pack(anchor="w")
        tk.Label(
            title_box, text="STUDENT SUBMISSION MANAGER  ·  文件检查与统计工具",
            font=("Segoe UI", 9), fg="#B9CBE0", bg=self.NAVY
        ).pack(anchor="w", pady=(3, 0))

        tk.Label(
            header, text="● 系统就绪", font=("Microsoft YaHei UI", 9),
            fg="#B7F0D4", bg="#234B70", padx=12, pady=7
        ).pack(side="right", padx=26)

        body = tk.Frame(self.root, bg=self.BG)
        body.pack(fill="both", expand=True, padx=24, pady=18)

        self._section_title(body, "文件与目录设置", "先选择学生名单和提交文件夹")
        select_card = tk.Frame(body, bg=self.WHITE, highlightbackground="#E2E8F0", highlightthickness=1)
        select_card.pack(fill="x", pady=(9, 16))

        self._path_row(select_card, "学生名单 Excel", self.excel_var, self._choose_excel, "选择 Excel")
        self._path_row(select_card, "提交总文件夹", self.folder_var, self._choose_folder, "选择文件夹")
        self._path_row(select_card, "结果保存位置", self.output_var, self._choose_output, "设置位置", last=True)

        action_row = tk.Frame(body, bg=self.BG)
        action_row.pack(fill="x", pady=(0, 15))
        self.start_btn = tk.Button(
            action_row, text="▶  开始检查", command=self._start,
            bg=self.BLUE, fg="white", activebackground="#1D65B2",
            activeforeground="white", relief="flat", bd=0,
            font=("Microsoft YaHei UI", 11, "bold"), padx=25, pady=11,
            cursor="hand2"
        )
        self.start_btn.pack(side="left")
        self.open_btn = tk.Button(
            action_row, text="↗  打开结果 Excel", command=self._open_result,
            bg="#E7F0FC", fg=self.BLUE, activebackground="#D8E8FA",
            relief="flat", bd=0, font=("Microsoft YaHei UI", 10),
            padx=18, pady=11, cursor="hand2", state="disabled"
        )
        self.open_btn.pack(side="left", padx=10)
        self.status_label = tk.Label(
            action_row, textvariable=self.status_var,
            bg=self.BG, fg=self.MUTED, font=("Microsoft YaHei UI", 9)
        )
        self.status_label.pack(side="right")

        self._section_title(body, "提交情况概览", "检查完成后自动更新")
        cards = tk.Frame(body, bg=self.BG)
        cards.pack(fill="x", pady=(9, 15))
        self.metric_values = {}
        metric_specs = [
            ("名单总人数", "total", self.BLUE, "#EAF2FD"),
            ("已提交人数", "submitted", self.GREEN, "#E9F7F0"),
            ("未提交人数", "missing", self.RED, "#FDEEEE"),
            ("重复提交人数", "repeat", self.ORANGE, "#FFF5E6")
        ]
        for index, (label, key, color, tint) in enumerate(metric_specs):
            card = tk.Frame(cards, bg=self.WHITE, highlightbackground="#E2E8F0", highlightthickness=1)
            card.grid(row=0, column=index, sticky="nsew", padx=(0 if index == 0 else 7, 0 if index == 3 else 7))
            cards.grid_columnconfigure(index, weight=1)
            tk.Label(card, text=label, bg=self.WHITE, fg=self.MUTED,
                     font=("Microsoft YaHei UI", 9)).pack(anchor="w", padx=15, pady=(13, 3))
            value = tk.Label(card, text="—", bg=self.WHITE, fg=color,
                             font=("Segoe UI", 25, "bold"))
            value.pack(anchor="w", padx=15)
            tk.Frame(card, bg=tint, height=4).pack(fill="x", side="bottom", pady=(10, 0))
            self.metric_values[key] = value

        lower = tk.Frame(body, bg=self.BG)
        lower.pack(fill="both", expand=True)
        left = tk.Frame(lower, bg=self.WHITE, highlightbackground="#E2E8F0", highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))
        right = tk.Frame(lower, bg=self.WHITE, highlightbackground="#E2E8F0", highlightthickness=1, width=300)
        right.pack(side="left", fill="both", expand=True, padx=(8, 0))
        right.pack_propagate(False)

        tk.Label(left, text="运行日志", bg=self.WHITE, fg=self.NAVY,
                 font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w", padx=15, pady=(13, 5))
        log_frame = tk.Frame(left, bg=self.WHITE)
        log_frame.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self.log_text = tk.Text(
            log_frame, height=12, wrap="word", bg="#F8FAFD",
            fg="#3B4858", relief="flat", bd=0,
            font=("Consolas", 9), padx=10, pady=9,
            state="disabled"
        )
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        tk.Label(right, text="检查进度", bg=self.WHITE, fg=self.NAVY,
                 font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w", padx=15, pady=(13, 8))
        self.progress_label = tk.Label(right, text="0%", bg=self.WHITE, fg=self.BLUE,
                                       font=("Segoe UI", 20, "bold"))
        self.progress_label.pack(anchor="w", padx=15)
        self.progress = ttk.Progressbar(
            right, maximum=100, variable=self.progress_var,
            style="Blue.Horizontal.TProgressbar"
        )
        self.progress.pack(fill="x", padx=15, pady=(5, 15))

        tk.Label(right, text="结果摘要", bg=self.WHITE, fg=self.NAVY,
                 font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", padx=15, pady=(0, 7))
        self.summary_labels = {}
        for label, key in [
            ("正常提交人数", "normal"),
            ("补交人数", "supplement"),
            ("名单外文件", "unmatched"),
            ("正常提交文件", "normal_files"),
            ("补交文件", "supplement_files")
        ]:
            row = tk.Frame(right, bg=self.WHITE)
            row.pack(fill="x", padx=15, pady=4)
            tk.Label(row, text=label, bg=self.WHITE, fg=self.MUTED,
                     font=("Microsoft YaHei UI", 9)).pack(side="left")
            value = tk.Label(row, text="—", bg=self.WHITE, fg=self.TEXT,
                             font=("Microsoft YaHei UI", 9, "bold"))
            value.pack(side="right")
            self.summary_labels[key] = value

        footer = tk.Frame(self.root, bg=self.BG)
        footer.pack(fill="x", padx=25, pady=(0, 12))
        tk.Label(
            footer, text="提示：提交总文件夹中放正常提交文件，“补交”文件夹用于存放补交文件。",
            bg=self.BG, fg=self.MUTED, font=("Microsoft YaHei UI", 8)
        ).pack(side="left")
        tk.Label(
            footer, text="本地运行 · Excel 自动生成",
            bg=self.BG, fg=self.MUTED, font=("Microsoft YaHei UI", 8)
        ).pack(side="right")

    def _section_title(self, parent, title, subtitle):
        row = tk.Frame(parent, bg=self.BG)
        row.pack(fill="x")
        tk.Label(row, text=title, bg=self.BG, fg=self.NAVY,
                 font=("Microsoft YaHei UI", 12, "bold")).pack(side="left")
        tk.Label(row, text=subtitle, bg=self.BG, fg=self.MUTED,
                 font=("Microsoft YaHei UI", 8)).pack(side="left", padx=10)

    def _path_row(self, parent, label, variable, command, button_text, last=False):
        row = tk.Frame(parent, bg=self.WHITE)
        row.pack(fill="x", padx=15, pady=(12, 12 if last else 5))
        tk.Label(row, text=label, width=15, anchor="w", bg=self.WHITE,
                 fg=self.TEXT, font=("Microsoft YaHei UI", 9, "bold")).pack(side="left")
        entry = tk.Entry(
            row, textvariable=variable, relief="flat", bd=0,
            bg="#F5F7FA", fg=self.TEXT, font=("Microsoft YaHei UI", 9)
        )
        entry.pack(side="left", fill="x", expand=True, ipady=8, padx=(5, 10))
        tk.Button(
            row, text=button_text, command=command, bg="#EAF2FD",
            fg=self.BLUE, activebackground="#DCEBFC", relief="flat", bd=0,
            font=("Microsoft YaHei UI", 9), padx=14, pady=7,
            cursor="hand2"
        ).pack(side="right")

    def _choose_excel(self):
        path = filedialog.askopenfilename(
            title="选择学生名单 Excel",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_var.set(path)
            if not self.output_var.get():
                self.output_var.set(os.path.join(os.path.dirname(path), "实训提交结果.xlsx"))

    def _choose_folder(self):
        path = filedialog.askdirectory(title="选择实训提交总文件夹")
        if path:
            self.folder_var.set(path)
            if not self.output_var.get():
                self.output_var.set(os.path.join(path, "实训提交结果.xlsx"))

    def _choose_output(self):
        path = filedialog.asksaveasfilename(
            title="设置结果 Excel 保存位置",
            defaultextension=".xlsx",
            initialfile="实训提交结果.xlsx",
            filetypes=[("Excel 文件", "*.xlsx")]
        )
        if path:
            self.output_var.set(path)

    def _append_log(self, message):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _start(self):
        if self.running:
            return
        excel = self.excel_var.get().strip()
        folder = self.folder_var.get().strip()
        output = self.output_var.get().strip()

        if not excel or not os.path.isfile(excel):
            messagebox.showwarning("缺少学生名单", "请先选择有效的学生名单 Excel 文件。")
            return
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("缺少提交文件夹", "请先选择有效的实训提交总文件夹。")
            return
        if not output:
            output = os.path.join(folder, "实训提交结果.xlsx")
            self.output_var.set(output)
        if os.path.abspath(output) == os.path.abspath(excel):
            messagebox.showwarning("保存位置错误", "结果文件不能覆盖学生名单 Excel。")
            return

        self.running = True
        self.start_btn.configure(state="disabled", text="检查进行中…", bg="#8AAED6")
        self.open_btn.configure(state="disabled")
        self.progress_var.set(0)
        self.progress_label.configure(text="0%")
        self.status_var.set("正在检查，请稍候……")
        self._append_log("=" * 48)
        self._append_log("开始新的检查任务")
        self._append_log(f"名单：{excel}")
        self._append_log(f"提交目录：{folder}")

        thread = threading.Thread(
            target=self._worker, args=(excel, folder, output), daemon=True
        )
        thread.start()

    def _worker(self, excel, folder, output):
        try:
            stats = run_check(
                excel, folder, output,
                lambda msg: self.events.put(("log", msg)),
                lambda value: self.events.put(("progress", value))
            )
            self.events.put(("done", stats))
        except Exception as exc:
            self.events.put(("error", str(exc), traceback.format_exc()))

    def _poll_events(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "log":
                    self._append_log(event[1])
                elif kind == "progress":
                    self.progress_var.set(event[1])
                    self.progress_label.configure(text=f"{event[1]}%")
                elif kind == "done":
                    self._finish(event[1])
                elif kind == "error":
                    self._fail(event[1], event[2])
        except queue.Empty:
            pass
        self.root.after(100, self._poll_events)

    def _finish(self, stats):
        self.running = False
        self.last_output = stats["output"]
        self.start_btn.configure(state="normal", text="▶  开始检查", bg=self.BLUE)
        self.open_btn.configure(state="normal")
        self.status_var.set("检查完成")
        for key in ("total", "submitted", "missing", "repeat"):
            self.metric_values[key].configure(text=str(stats[key]))
        for key, label in self.summary_labels.items():
            label.configure(text=str(stats[key]))
        messagebox.showinfo(
            "检查完成",
            "学生提交情况检查完成！\n\n"
            f"名单人数：{stats['total']}\n"
            f"已提交：{stats['submitted']}\n"
            f"未提交：{stats['missing']}\n"
            f"重复提交：{stats['repeat']}\n\n"
            f"结果文件：\n{stats['output']}"
        )

    def _fail(self, message, detail):
        self.running = False
        self.start_btn.configure(state="normal", text="▶  开始检查", bg=self.BLUE)
        self.status_var.set("检查失败")
        self._append_log("❌ 检查失败：" + message)
        self._append_log(detail)
        messagebox.showerror("程序运行出错", f"{message}\n\n详细信息已写入运行日志。")

    def _open_result(self):
        path = self.last_output or self.output_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("文件不存在", "暂时没有可打开的检查结果文件。")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))


def main():
    root = tk.Tk()
    SubmissionApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
