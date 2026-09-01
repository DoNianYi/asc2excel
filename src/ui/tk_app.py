# -*- coding: utf-8 -*-
"""asc2excel - tkinter 版本界面(复用 core 核心逻辑)"""
import os
import sys
import queue
import threading
import logging
import time
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from src.core import pipeline
from src.core.asc_parser import parse_asc_file
from src.core.config import LOGS_DIR, UI_CONFIG, CONVERT_CONFIG
from src.core.hardware import hardware_profile
from src.core.pipeline import ConvertOptions


class UiLogHandler(logging.Handler):
    def __init__(self, queue):
        super().__init__()
        self.queue = queue

    def emit(self, record):
        try:
            self.queue.put(("log", self.format(record)))
        except Exception:
            pass


ID_SPLIT_PLACEHOLDER = "请输入要分表的ID值，按逗号分隔"



# 预览列宽(较窄, 保证至少 8 个字节列清晰可见)
_PREVIEW_WIDTHS = {"时间(s)": 95, "通道": 48, "ID": 70,
                  "方向": 48, "类型": 42, "长度": 46}

class Asc2ExcelTkApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("asc2excel - CAN/FD Message to Excel Tool")
        self.root.geometry("1180x760")
        self.root.minsize(980, 640)

        self.files = []          # [(path, size)]
        self.file_status = {}    # path -> status
        self.running = False
        self.cancel_event = threading.Event()
        self.queue = queue.Queue()
        self.hw = hardware_profile()
        self.optimal_workers = int(self.hw["optimal_workers"])
        self.workers_value = self.optimal_workers
        self._build_style()
        self._build_ui()
        self._setup_dnd()
        self._setup_logging()
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)
        self.root.after(100, self._poll_queue)

    # ---------- 样式 ----------
    def _build_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        self.root.configure(bg="#F5F6F7")
        style.configure(".", background="#F5F6F7", foreground="#3A3F47", font=("Microsoft YaHei UI", 10))
        style.configure("TFrame", background="#F5F6F7")
        style.configure("TLabel", background="#F5F6F7", foreground="#3A3F47")
        style.configure("TLabelframe", background="#FAFBFC")
        style.configure("TLabelframe.Label", background="#FAFBFC", foreground="#3A3F47", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("TButton", background="#F2F3F5", foreground="#3A3F47", padding=6, borderwidth=1)
        style.map("TButton", background=[("active", "#E8EEF5")])
        style.configure("Accent.TButton", background="#7A95B3", foreground="#FFFFFF", font=("Microsoft YaHei UI", 10, "bold"), padding=8)
        style.map("Accent.TButton", background=[("active", "#849DB9")])
        style.configure("Danger.TButton", background="#C59B9B", foreground="#FFFFFF", font=("Microsoft YaHei UI", 10, "bold"), padding=6)
        style.map("Danger.TButton", background=[("active", "#CBA5A5")])
        style.configure("Treeview", background="#FFFFFF", fieldbackground="#FFFFFF", foreground="#3A3F47", rowheight=26)
        style.configure("Treeview.Heading", background="#E3E8EE", foreground="#3A3F47", font=("Microsoft YaHei UI", 10, "bold"))
        style.map("Treeview", background=[("selected", "#DCE5F0")])
        style.configure("Horizontal.TProgressbar", background="#7A95B3", troughcolor="#E9ECEF", borderwidth=0)

    # ---------- UI ----------
    def _build_ui(self):
        # 顶部按钮栏
        toolbar = ttk.Frame(self.root, padding=(10, 8))
        toolbar.pack(side=tk.TOP, fill=tk.X)
        ttk.Button(toolbar, text="添加文件", command=self._add_files).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="添加文件夹", command=self._add_folder).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="移除选中", command=self._remove_selected).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="清空列表", command=self._clear_files).pack(side=tk.LEFT, padx=4)
        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Button(toolbar, text="打开输出目录", command=self._open_output_dir).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="使用说明", command=self._show_help).pack(side=tk.LEFT, padx=4)

        main = ttk.Frame(self.root, padding=(8, 4))
        main.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 2))

        # 左右分栏: 撑满窗口, 随窗口缩放(可拖拽分隔条)
        paned = ttk.PanedWindow(main, orient=tk.HORIZONTAL)
        paned.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        # 左: 文件列表
        left = ttk.Frame(paned)
        ttk.Label(left, text="文件列表（可添加 .asc 文件/文件夹）", font=("Microsoft YaHei UI", 11, "bold")).pack(anchor=tk.W, pady=(0, 4))
        cols = ("name", "size", "status")
        self.tree = ttk.Treeview(left, columns=cols, show="headings", selectmode="extended")
        self.tree.heading("name", text="文件名")
        self.tree.heading("size", text="大小")
        self.tree.heading("status", text="状态")
        self.tree.column("name", width=340, anchor=tk.W)
        self.tree.column("size", width=90, anchor=tk.E)
        self.tree.column("status", width=90, anchor=tk.CENTER)
        vsb = ttk.Scrollbar(left, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._schedule_preview())
        paned.add(left, weight=4)

        # 右: 设置(可垂直滚动, 宽度随窗口缩放)
        right = ttk.Frame(paned)
        self.right_canvas = tk.Canvas(right, bg="#F5F6F7", highlightthickness=0)
        self.right_vsb = ttk.Scrollbar(right, orient=tk.VERTICAL, command=self.right_canvas.yview)
        self.right_canvas.configure(yscrollcommand=self.right_vsb.set)
        self.right_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.right_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.right_inner = ttk.Frame(self.right_canvas)
        self.right_inner.pack(fill=tk.X)
        self.right_canvas.create_window((0, 0), window=self.right_inner, anchor="nw", tags=("inner",))
        self.right_inner.bind("<Configure>", lambda e: self.right_canvas.configure(scrollregion=self.right_canvas.bbox("all")))
        self.right_canvas.bind("<Configure>", lambda e: self.right_canvas.itemconfigure("inner", width=e.width))
        self.right_canvas.bind("<Enter>", lambda e: self.right_canvas.bind_all("<MouseWheel>", self._on_mousewheel))
        self.right_canvas.bind("<Leave>", lambda e: self.right_canvas.unbind_all("<MouseWheel>"))
        paned.add(right, weight=1)

        # 输出设置
        out_frame = ttk.LabelFrame(self.right_inner, text="输出设置", padding=8)
        out_frame.pack(fill=tk.X, pady=(0, 6))
        self.chk_specify_output = tk.BooleanVar(value=False)
        tk.Checkbutton(out_frame, text="指定输出目录", variable=self.chk_specify_output, command=self._toggle_output_dir,
                       bg="#FAFBFC", activebackground="#FAFBFC", activeforeground="#3A3F47",
                       selectcolor="#FFFFFF").pack(anchor=tk.W)
        row = ttk.Frame(out_frame)
        row.pack(fill=tk.X, pady=(4, 0))
        self.out_dir_var = tk.StringVar(value="")
        self.out_entry = ttk.Entry(row, textvariable=self.out_dir_var, state=tk.DISABLED)
        self.out_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_browse = ttk.Button(row, text="浏览", command=self._browse_output_dir, state=tk.DISABLED)
        self.btn_browse.pack(side=tk.LEFT, padx=(4, 0))
        self.btn_open = ttk.Button(row, text="打开", command=self._open_output_dir, state=tk.DISABLED)
        self.btn_open.pack(side=tk.LEFT, padx=(4, 0))

        # 格式选项
        opt_frame = ttk.LabelFrame(self.right_inner, text="格式选项", padding=8)
        opt_frame.pack(fill=tk.X, pady=(0, 6))
        self.chk_summary = tk.BooleanVar(value=bool(CONVERT_CONFIG.get("use_summary_sheet", True)))
        self.chk_freeze = tk.BooleanVar(value=bool(CONVERT_CONFIG.get("freeze_header", True)))
        self.chk_filter = tk.BooleanVar(value=bool(CONVERT_CONFIG.get("auto_filter", True)))
        tk.Checkbutton(opt_frame, text="生成统计表（各 ID 帧数 / 周期）", variable=self.chk_summary,
                       bg="#FAFBFC", activebackground="#FAFBFC", activeforeground="#3A3F47",
                       selectcolor="#FFFFFF").pack(anchor=tk.W)
        tk.Checkbutton(opt_frame, text="冻结表头", variable=self.chk_freeze,
                       bg="#FAFBFC", activebackground="#FAFBFC", activeforeground="#3A3F47",
                       selectcolor="#FFFFFF").pack(anchor=tk.W)
        tk.Checkbutton(opt_frame, text="开启自动筛选", variable=self.chk_filter,
                       bg="#FAFBFC", activebackground="#FAFBFC", activeforeground="#3A3F47",
                       selectcolor="#FFFFFF").pack(anchor=tk.W)
        # ID分表（可选）
        ttk.Label(opt_frame, text="ID分表（可选）", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor=tk.W, pady=(8, 0))
        self.id_split_var = tk.StringVar(value=ID_SPLIT_PLACEHOLDER)
        self.id_split_entry = tk.Entry(
            opt_frame, textvariable=self.id_split_var,
            bg="#FFFFFF", fg="#9AA0A8", insertbackground="#3A3F47",
            relief="solid", bd=1,
        )
        self.id_split_entry.pack(fill=tk.X, pady=(2, 0))
        self._set_entry_placeholder(self.id_split_entry, ID_SPLIT_PLACEHOLDER)
        ttk.Label(opt_frame, text="仅支持输入16进制值，最多16个，按英文逗号分隔；\n不输入则不进行ID分表",
                  foreground="#8A919C").pack(anchor=tk.W, pady=(2, 0))

        wr = ttk.Frame(opt_frame)
        wr.pack(fill=tk.X, pady=(4, 0))
        ttk.Label(wr, text=f"并发线程数（建议 {self.optimal_workers}，可调 1-32）").pack(side=tk.LEFT)
        self.workers_var = tk.IntVar(value=self.workers_value)
        self.spin_workers = ttk.Spinbox(wr, from_=1, to=32, textvariable=self.workers_var, width=5)
        self.spin_workers.pack(side=tk.RIGHT)

        # 操作区(底部)
        act_frame = ttk.Frame(self.right_inner)
        act_frame.pack(fill=tk.X, pady=(6, 0))
        self.btn_convert = ttk.Button(act_frame, text="一键转换", style="Accent.TButton", command=self._start_convert)
        self.btn_convert.pack(fill=tk.X, pady=(0, 4))
        self.btn_stop = ttk.Button(act_frame, text="停止", style="Danger.TButton", command=self._stop_convert, state=tk.DISABLED)
        self.btn_stop.pack(fill=tk.X, pady=(0, 4))
        self.file_progress = ttk.Progressbar(act_frame, maximum=100, style="Horizontal.TProgressbar")
        self.file_progress.pack(fill=tk.X, pady=(2, 0))
        self.batch_progress = ttk.Progressbar(act_frame, maximum=100, style="Horizontal.TProgressbar")
        self.batch_progress.pack(fill=tk.X, pady=(2, 0))
        self.lbl_file_progress = ttk.Label(act_frame, text="单文件进度: -")
        self.lbl_file_progress.pack()
        self.lbl_batch_progress = ttk.Label(act_frame, text="就绪")
        self.lbl_batch_progress.pack()

        # 底部: 预览 + 日志
        bottom = ttk.Notebook(self.root)
        bottom.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=(4, 0))
        prev_frame = ttk.Frame(bottom)
        bottom.add(prev_frame, text="数据预览")
        self.preview_tree = ttk.Treeview(prev_frame, show="headings", height=8)
        self.preview_tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(6, 0))
        self.preview_xsb = ttk.Scrollbar(prev_frame, orient=tk.HORIZONTAL, command=self.preview_tree.xview)
        self.preview_tree.configure(xscrollcommand=self.preview_xsb.set)
        self.preview_xsb.pack(side=tk.BOTTOM, fill=tk.X, padx=6, pady=(0, 2))
        self.lbl_preview = ttk.Label(prev_frame, text="选择文件后自动预览前 100 条帧")
        self.lbl_preview.pack(side=tk.BOTTOM, anchor=tk.W, padx=6, pady=(0, 4))

        log_frame = ttk.Frame(bottom)
        bottom.add(log_frame, text="运行日志")
        self.log_text = ScrolledText(log_frame, height=6, font=("Consolas", 9), bg="#FFFFFF", fg="#3A3F47")
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.log_text.configure(state=tk.DISABLED)

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W).pack(side=tk.BOTTOM, fill=tk.X)

    def _on_mousewheel(self, event):
        self.right_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    # ---------- 拖拽 ----------
    def _setup_dnd(self):
        try:
            from tkinterdnd2 import DND_FILES
            for widget in (self.root, self.tree):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
        except Exception as e:
            logging.warning(f"拖拽功能不可用: {e}")

    def _on_drop(self, event):
        try:
            paths = self.root.tk.splitlist(event.data)
        except Exception:
            paths = [event.data]
        paths = [p for p in paths if p]
        if paths:
            self.add_file_paths(paths)

    # ---------- 日志 ----------
    def _setup_logging(self):
        os.makedirs(LOGS_DIR, exist_ok=True)
        now = datetime.now()
        suffix = "AM" if now.hour < 12 else "PM"
        log_path = os.path.join(LOGS_DIR, f"asc2excel_{now.strftime('%Y_%m_%d')}_{suffix}.log")
        root_logger = logging.getLogger()
        root_logger.setLevel(logging.DEBUG)
        fh = logging.FileHandler(log_path, mode="a", encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(logging.Formatter("%(asctime)s,%(msecs)03d - [%(levelname)s] - %(message)s", datefmt="%Y-%m-%d %H:%M:%S"))
        root_logger.addHandler(fh)
        uh = UiLogHandler(self.queue)
        uh.setLevel(logging.INFO)
        uh.setFormatter(logging.Formatter("%(asctime)s,%(msecs)03d - [%(levelname)s] - %(message)s", datefmt="%Y-%m-%d %H:%M:%S"))
        root_logger.addHandler(uh)
        logging.info("程序启动")

    def _append_log(self, line):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, line + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    # ---------- 文件管理 ----------
    def _add_files(self):
        paths = filedialog.askopenfilenames(title="选择 CAN 日志文件", filetypes=[("CAN 日志", "*.asc"), ("所有文件", "*.*")])
        if paths:
            self.add_file_paths(paths)

    def _add_folder(self):
        d = filedialog.askdirectory(title="选择包含 .asc 的文件夹")
        if d:
            self.add_file_paths([d])

    def add_file_paths(self, paths):
        added = 0
        for p in paths:
            p = os.path.normpath(p)
            if os.path.isdir(p):
                for root, _dirs, files in os.walk(p):
                    for name in sorted(files):
                        if name.lower().endswith(".asc"):
                            if self._add_one_file(os.path.join(root, name)):
                                added += 1
            elif os.path.isfile(p):
                if self._add_one_file(p):
                    added += 1
        self._refresh_tree()
        self._refresh_summary()

    def _add_one_file(self, p):
        p = os.path.normpath(p)
        if p in self.file_status:
            return False
        if os.path.splitext(p)[1].lower() != ".asc":
            logging.warning(f"跳过非 .asc 文件: {os.path.basename(p)}")
            return False
        size = os.path.getsize(p)
        self.files.append((p, size))
        self.file_status[p] = "待转换"
        logging.info(f"文件 {os.path.basename(p)} 已添加")
        return True

    def _remove_selected(self):
        if self.running:
            messagebox.showinfo("提示", "转换进行中，请先停止。")
            return
        sel = self.tree.selection()
        # 按树节点 iid 删除
        iids = list(self.tree.get_children())
        for iid in sel:
            idx = iids.index(iid)
            if 0 <= idx < len(self.files):
                p = self.files[idx][0]
                del self.files[idx]
                self.file_status.pop(p, None)
                logging.info(f"文件 {os.path.basename(p)} 已从列表移除")
        self._refresh_tree()
        self._refresh_summary()
        if not self.files:
            self._reset_preview()

    def _clear_files(self):
        if self.running:
            messagebox.showinfo("提示", "转换进行中，请先停止。")
            return
        self.files.clear()
        self.file_status.clear()
        logging.info("已清空文件列表")
        self._refresh_tree()
        self._refresh_summary()
        if not self.files:
            self._reset_preview()

    def _refresh_tree(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for i, (p, size) in enumerate(self.files):
            self.tree.insert("", tk.END, iid=str(i), values=(os.path.basename(p), self._fmt_size(size), self.file_status.get(p, "")))

    def _refresh_summary(self):
        total = len(self.files)
        total_size = sum(s for _, s in self.files)
        self.status_var.set(f"共 {total} 个文件 | 总大小 {self._fmt_size(total_size)}")

    @staticmethod
    def _fmt_size(n):
        for unit in ("B", "KB", "MB", "GB"):
            if n < 1024:
                return f"{n:.1f} {unit}" if unit != "B" else f"{n} B"
            n /= 1024
        return f"{n:.1f} TB"

    # ---------- 输出目录 ----------
    def _toggle_output_dir(self):
        enabled = self.chk_specify_output.get()
        self.out_entry.configure(state=tk.NORMAL if enabled else tk.DISABLED)
        self.btn_browse.configure(state=tk.NORMAL if enabled else tk.DISABLED)
        self.btn_open.configure(state=tk.NORMAL if enabled else tk.DISABLED)

    def _browse_output_dir(self):
        d = filedialog.askdirectory(title="选择输出目录", initialdir=self.out_dir_var.get() or (os.path.dirname(self.files[0][0]) if self.files else ""))
        if d:
            self.out_dir_var.set(os.path.normpath(d))

    def _open_output_dir(self):
        d = self.out_dir_var.get().strip()
        if not d:
            if self.files:
                d = os.path.dirname(self.files[0][0])
            else:
                messagebox.showinfo("提示", "请先添加文件或指定输出目录。")
                return
        os.makedirs(d, exist_ok=True)
        os.startfile(d)

    def _set_entry_placeholder(self, entry, placeholder):
        """为 tk.Entry 提供占位提示文本"""
        def on_focus_in(_e):
            if entry.get() == placeholder:
                entry.delete(0, "end")
                entry.configure(fg="#3A3F47")
        def on_focus_out(_e):
            if not entry.get():
                entry.insert(0, placeholder)
                entry.configure(fg="#9AA0A8")
        entry.bind("<FocusIn>", on_focus_in)
        entry.bind("<FocusOut>", on_focus_out)

    # ---------- 转换 ----------
    def _current_options(self):
        raw = self.id_split_var.get().strip()
        if raw == ID_SPLIT_PLACEHOLDER:
            raw = ""
        split_ids = []
        if raw:
            split_ids = pipeline.parse_id_split(raw)
        return ConvertOptions(
            use_summary=self.chk_summary.get(),
            freeze_header=self.chk_freeze.get(),
            auto_filter=self.chk_filter.get(),
            max_workers=self.workers_var.get(),
            split_ids=split_ids,
        )

    def _start_convert(self):
        if self.running:
            return
        if not self.files:
            messagebox.showinfo("提示", "请先添加 .asc 文件。")
            return
        if self.chk_specify_output.get():
            out_dir = self.out_dir_var.get().strip()
            if not out_dir:
                messagebox.showwarning("提示", "请先指定输出目录。")
                return
            try:
                os.makedirs(out_dir, exist_ok=True)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建输出目录: {e}")
                return
        else:
            out_dir = None
        try:
            options = self._current_options()
        except ValueError as e:
            messagebox.showwarning("ID 分表", str(e))
            return
        self.running = True
        self.btn_convert.configure(state=tk.DISABLED)
        self.btn_stop.configure(state=tk.NORMAL)
        self.file_progress["value"] = 0
        self.batch_progress["value"] = 0
        self.lbl_file_progress.configure(text="单文件进度: -")
        self.lbl_batch_progress.configure(text="准备中...")
        self.cancel_event = threading.Event()
        paths = [p for p, _ in self.files]
        threading.Thread(target=self._run_convert, args=(paths, out_dir, options, self.cancel_event), daemon=True).start()

    def _run_convert(self, paths, out_dir, options, cancel_event):
        def batch_progress(done, total):
            self.queue.put(("batch_progress", done, total))
        def file_progress(done, total):
            self.queue.put(("file_progress", done, total))
        def file_done(fr):
            self.queue.put(("file_done", fr))
        result = pipeline.convert_batch(paths, out_dir, options,
                                        progress_cb=batch_progress,
                                        file_done_cb=file_done,
                                        cancel_event=cancel_event,
                                        file_progress_cb=file_progress)
        self.queue.put(("batch_finished", result))

    def _stop_convert(self):
        self.cancel_event.set()
        self.btn_stop.configure(state=tk.DISABLED)
        self.lbl_batch_progress.configure(text="正在停止...")

    # ---------- 队列消息 ----------
    def _poll_queue(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                self._handle_message(msg)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _handle_message(self, msg):
        kind = msg[0]
        if kind == "log":
            self._append_log(msg[1])
        elif kind == "batch_progress":
            done, total = msg[1], msg[2]
            pct = int(done / max(total, 1) * 100)
            self.batch_progress["value"] = pct
            self.lbl_batch_progress.configure(text=f"已完成 {done}/{total} 个文件")
        elif kind == "file_progress":
            done, total = msg[1], msg[2]
            pct = int(done / max(total, 1) * 100)
            self.file_progress["value"] = pct
            self.lbl_file_progress.configure(text=f"单文件进度: {pct}%")
        elif kind == "file_done":
            fr = msg[1]
            path = os.path.normpath(fr.src_path)
            self.file_status[path] = "完成" if fr.ok else "失败"
            self._refresh_tree()
        elif kind == "preview_ready":
            self._on_preview_ready(msg[1], msg[2])
        elif kind == "preview_failed":
            self._on_preview_failed(msg[1], msg[2])
        elif kind == "batch_finished":
            result = msg[1]
            self.running = False
            self.btn_convert.configure(state=tk.NORMAL)
            self.btn_stop.configure(state=tk.DISABLED)
            self.batch_progress["value"] = 100
            self.file_progress["value"] = 100
            self.lbl_batch_progress.configure(text=f"完成: 成功 {result.success} / 失败 {result.failed}, 用时 {result.elapsed_ms} ms")
            self.lbl_file_progress.configure(text="单文件进度: 100%")
            self._refresh_tree()
            if result.success:
                if self.chk_specify_output.get() and self.out_dir_var.get().strip():
                    dest = self.out_dir_var.get().strip()
                else:
                    dest = "各 .asc 源目录"
                messagebox.showinfo("转换完成", f"成功 {result.success} 个文件, 失败 {result.failed} 个。\n总用时 {result.elapsed_ms} ms\n\n输出目录: {dest}")

    # ---------- 预览 ----------
    def _schedule_preview(self):
        if self.running:
            return
        self.root.after(300, self._preview_selected)

    def _reset_preview(self):
        """恢复到没有预览的初始界面"""
        for c in self.preview_tree["columns"]:
            self.preview_tree.heading(c, text="")
            self.preview_tree.column(c, width=0)
        self.preview_tree["columns"] = ()
        for iid in self.preview_tree.get_children():
            self.preview_tree.delete(iid)
        self.lbl_preview.configure(text="选择文件后自动预览前 100 条帧")

    def _preview_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx < 0 or idx >= len(self.files):
            return
        path = self.files[idx][0]
        self.lbl_preview.configure(text=f"正在解析预览: {os.path.basename(path)} ...")
        threading.Thread(target=self._run_preview, args=(path,), daemon=True).start()

    def _run_preview(self, path):
        try:
            frames, stats = parse_asc_file(path, max_frames=100, max_lines=2000)
            headers = ["时间(s)", "通道", "ID", "方向", "类型", "长度"]
            # 预览最多展示 16 个字节列, 避免 CAN FD(最多64字节)生成过多列导致窗口缩放卡顿
            nb = min(max(stats.max_dlc, 8), 16)
            headers += [f"byte{i}" for i in range(nb)]
            rows = []
            for f in frames:
                r = f.as_row()
                if len(r) < len(headers):
                    r.extend([""] * (len(headers) - len(r)))
                elif len(r) > len(headers):
                    r = r[:len(headers)]
                rows.append(r)
            self.queue.put(("preview_ready", headers, rows))
        except Exception as e:
            self.queue.put(("preview_failed", path, str(e)))

    def _on_preview_ready(self, headers, rows):
        for c in self.preview_tree["columns"]:
            self.preview_tree.heading(c, text="")
            self.preview_tree.column(c, width=0)
        self.preview_tree["columns"] = headers
        for c in headers:
            w = 58 if c.startswith("byte") else _PREVIEW_WIDTHS.get(c, 60)
            self.preview_tree.heading(c, text=c)
            self.preview_tree.column(c, width=w, anchor=tk.CENTER, stretch=False)
        for iid in self.preview_tree.get_children():
            self.preview_tree.delete(iid)
        for i, r in enumerate(rows):
            self.preview_tree.insert("", tk.END, iid=str(i), values=r)
        self.lbl_preview.configure(text=f"预览前 {len(rows)} 条帧")

    def _on_preview_failed(self, path, err):
        self.lbl_preview.configure(text=f"预览失败: {os.path.basename(path)}")

    # ---------- 其他 ----------
    def _show_help(self):
        messagebox.showinfo(
            "使用说明",
            "1. 点击「添加文件」或「添加文件夹」导入 .asc\n"
            "2. 默认输出到每个 .asc 所在目录；可勾选「指定输出目录」统一输出\n"
            "3. 点击「一键转换」，完成后自动生成格式化 Excel\n"
            "4. 生成的 Excel 包含: 数据表(冻结表头/筛选) + 统计表(各 ID 帧数/周期)\n"
            "5. 选择列表文件可预览前 100 条帧\n\n"
            "【ID 分表】在右侧「格式选项」输入要分表的 ID（仅支持16进制，默认不带 0x 前缀），按英文逗号分隔（最多 16 个）。\n"
            "转换时会按这些 ID 筛选并生成对应 Sheet（仅生成实际存在的 ID），并保留总表，全部放在同一个工作簿中。\n"
            "支持范围 0x1 ~ 0x1FFFFFFF；如果不输入值，则不进行 ID 分表。\n\n"
            "仅支持: ZLG 导出的 .asc 日志, 标准帧 / 扩展帧 / CAN FD。",
        )

    def _on_closing(self):
        if self.running:
            if not messagebox.askyesno("确认退出", "转换仍在进行，确定要退出吗？"):
                return
            self.cancel_event.set()
        self.root.destroy()


def run_tk_app():
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
    except Exception:
        root = tk.Tk()
    Asc2ExcelTkApp(root)
    root.mainloop()