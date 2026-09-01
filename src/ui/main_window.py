# -*- coding: utf-8 -*-
"""
主窗口(PySide6)
=================
- 文件列表(支持拖拽 .asc 文件)
- 转换设置(输出目录/格式选项/并发数)
- 一键转换 + 进度 + 逐文件状态
- 数据预览(双击文件)
- 日志面板(实时)
- 状态栏
"""
import os
import logging
import time

from PySide6.QtCore import QAbstractTableModel, Qt, QSize, QTimer
from PySide6.QtGui import QColor, QDragEnterEvent, QDropEvent, QIcon, QAction
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QFileDialog, QGroupBox, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit,
    QProgressBar, QPushButton, QSpinBox, QSplitter, QStatusBar, QTableWidget,
    QTableWidgetItem, QToolBar, QVBoxLayout, QWidget, QTableView, QTabWidget,
    QFrame,
)

from src.core import pipeline
from src.core.config import UI_CONFIG, CONVERT_CONFIG
from src.core.hardware import hardware_profile
from src.core.pipeline import ConvertOptions
from src.ui import theme
from src.ui.worker import (
    ConvertWorker, PreviewWorker, LogEmitter, QLogHandler, start_worker,
)



# 预览表颜色常量(缓存, 避免每次 data() 重建 QColor)
ID_FOREGROUND = QColor("#6B8CAE")
RX_FOREGROUND = QColor("#6B8F7A")
TX_FOREGROUND = QColor("#B57F7F")

class PreviewTableModel(QAbstractTableModel):
    """预览表格数据模型"""

    def __init__(self, headers=None, rows=None):
        super().__init__()
        self.headers = headers or []
        self.rows = rows or []

    def set_data(self, headers=None, rows=None):
        """就地更新数据, 避免反复 setModel 触发 PySide6 在 Windows 上的崩溃"""
        self.beginResetModel()
        self.headers = headers or []
        self.rows = rows or []
        self.endResetModel()

    def rowCount(self, parent=None):
        return len(self.rows)

    def columnCount(self, parent=None):
        return len(self.headers)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        val = self.rows[index.row()][index.column()]
        if role == Qt.DisplayRole:
            if isinstance(val, float):
                return f"{val:.6f}"
            return str(val)
        if role == Qt.TextAlignmentRole:
            return int(Qt.AlignCenter)
        if role == Qt.ForegroundRole:
            col = index.column()
            if col == 3:  # ID
                return ID_FOREGROUND
            if col == 4:  # 方向
                if self.rows[index.row()][col] == "Rx":
                    return RX_FOREGROUND
                return TX_FOREGROUND
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return self.headers[section]
        if role == Qt.DisplayRole and orientation == Qt.Vertical:
            return str(section + 1)
        return None


class DropTableWidget(QTableWidget):
    """支持拖入 .asc 文件的文件列表"""

    files_dropped = None  # 由外部赋值: callable(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.files_dropped = None

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event: QDragEnterEvent):
        event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if paths and self.files_dropped:
            self.files_dropped(paths)
            event.acceptProposedAction()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(theme.APP_NAME)
        self.resize(int(UI_CONFIG.get("window_width", 1280)),
                    int(UI_CONFIG.get("window_height", 840)))
        self._convert_thread = None
        self._convert_worker = None
        self._preview_thread = None
        self._preview_worker = None
        self._preview_model = None
        self._files = []            # [(path, size)]
        self._file_status = {}      # path -> status str
        self._running = False
        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(300)
        self._preview_timer.timeout.connect(self._preview_selected)

        self._hw = hardware_profile()
        self._optimal_workers = int(self._hw["optimal_workers"])
        self.workers_value = self._optimal_workers

        self._build_ui()
        self._connect_log()
        self._setup_logging()
        self._refresh_summary()

    # ---------------- UI 构建 ----------------
    def _build_ui(self):
        central = QWidget()
        central.setObjectName("centralPanel")
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(12, 12, 12, 12)
        outer.setSpacing(10)

        # 工具栏
        tb = QToolBar()
        tb.setMovable(False)
        tb.setIconSize(QSize(16, 16))
        self.addToolBar(tb)

        self.btn_add = QAction("＋ 添加文件", self)
        self.btn_add.triggered.connect(self._add_files)
        tb.addAction(self.btn_add)
        self.btn_remove = QAction("－ 移除选中", self)
        self.btn_remove.triggered.connect(self._remove_selected)
        tb.addAction(self.btn_remove)
        self.btn_clear = QAction("清空列表", self)
        self.btn_clear.triggered.connect(self._clear_files)
        tb.addAction(self.btn_clear)
        tb.addSeparator()
        self.btn_open_out = QAction("打开输出目录", self)
        self.btn_open_out.triggered.connect(self._open_output_dir)
        tb.addAction(self.btn_open_out)
        self.btn_help = QAction("使用说明", self)
        self.btn_help.triggered.connect(self._show_help)
        tb.addAction(self.btn_help)

        # 主分割: 左文件列表 / 右设置
        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        outer.addWidget(splitter, stretch=1)

        # ---- 左: 文件列表 ----
        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.setContentsMargins(0, 0, 0, 0)
        title = QLabel("文件列表（可拖入 .asc 文件/文件夹）")
        title.setObjectName("sectionTitle")
        left_layout.addWidget(title)

        self.file_table = DropTableWidget()
        self.file_table.files_dropped = self.add_file_paths
        self.file_table.setColumnCount(3)
        self.file_table.setHorizontalHeaderLabels(["文件名", "大小", "状态"])
        self.file_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.file_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.file_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.file_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.file_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.file_table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.file_table.setAlternatingRowColors(True)
        self.file_table.setShowGrid(False)
        self.file_table.verticalHeader().setVisible(False)
        self.file_table.itemSelectionChanged.connect(self._schedule_preview)
        self.file_table.itemDoubleClicked.connect(lambda _: self._preview_selected())
        left_layout.addWidget(self.file_table, stretch=1)
        splitter.addWidget(left)

        # ---- 右: 设置 ----
        right = QWidget()
        right.setMaximumWidth(360)
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)

        # 输出设置: 默认输出到源文件目录; 勾选后可指定统一输出目录
        out_group = QGroupBox("输出设置")
        og = QVBoxLayout(out_group)
        self.chk_specify_output = QCheckBox("指定输出目录")
        self.chk_specify_output.setChecked(False)
        self.chk_specify_output.toggled.connect(self._toggle_output_dir)
        og.addWidget(self.chk_specify_output)
        dir_row = QHBoxLayout()
        self.out_dir_edit = QLineEdit("")
        self.out_dir_edit.setPlaceholderText("默认输出到每个 .asc 所在目录")
        self.out_dir_edit.setEnabled(False)
        dir_row.addWidget(self.out_dir_edit, stretch=1)
        self.btn_browse = QPushButton("浏览")
        self.btn_browse.clicked.connect(self._browse_output_dir)
        self.btn_browse.setEnabled(False)
        dir_row.addWidget(self.btn_browse)
        self.btn_open = QPushButton("打开")
        self.btn_open.clicked.connect(self._open_output_dir)
        self.btn_open.setEnabled(False)
        dir_row.addWidget(self.btn_open)
        og.addLayout(dir_row)
        right_layout.addWidget(out_group)

        # 转换选项
        opt_group = QGroupBox("格式选项")
        og2 = QVBoxLayout(opt_group)
        self.chk_summary = QCheckBox("生成统计表（各 ID 帧数 / 周期）")
        self.chk_summary.setChecked(bool(CONVERT_CONFIG.get("use_summary_sheet", True)))
        og2.addWidget(self.chk_summary)
        self.chk_freeze = QCheckBox("冻结表头")
        self.chk_freeze.setChecked(bool(CONVERT_CONFIG.get("freeze_header", True)))
        og2.addWidget(self.chk_freeze)
        self.chk_filter = QCheckBox("开启自动筛选")
        self.chk_filter.setChecked(bool(CONVERT_CONFIG.get("auto_filter", True)))
        og2.addWidget(self.chk_filter)
        self.lbl_id_split = QLabel("ID分表（可选）")
        self.lbl_id_split.setStyleSheet("font-weight:600;")
        og2.addWidget(self.lbl_id_split)
        self.id_split_edit = QLineEdit("")
        self.id_split_edit.setPlaceholderText("请输入要分表的ID值，按逗号分隔")
        og2.addWidget(self.id_split_edit)
        id_hint = QLabel("仅支持输入16进制值，最多16个，按英文逗号分隔；\n不输入则不进行ID分表")
        id_hint.setStyleSheet("color:#8A919C;")
        og2.addWidget(id_hint)
        workers_row = QHBoxLayout()
        workers_label = QLabel(f"并发线程数（建议 {self._optimal_workers}，可调 1-32）")
        workers_row.addWidget(workers_label)
        workers_row.addStretch(1)
        self.btn_workers_down = QPushButton()
        self.btn_workers_down.setIcon(QIcon(os.path.join(theme.STATIC_DIR, "down.svg")))
        self.btn_workers_down.setFixedSize(30, 28)
        self.btn_workers_down.clicked.connect(self._decrease_workers)
        workers_row.addWidget(self.btn_workers_down)
        self.lbl_workers_value = QLabel(str(self.workers_value))
        self.lbl_workers_value.setAlignment(Qt.AlignCenter)
        self.lbl_workers_value.setMinimumWidth(34)
        workers_row.addWidget(self.lbl_workers_value)
        self.btn_workers_up = QPushButton()
        self.btn_workers_up.setIcon(QIcon(os.path.join(theme.STATIC_DIR, "up.svg")))
        self.btn_workers_up.setFixedSize(30, 28)
        self.btn_workers_up.clicked.connect(self._increase_workers)
        workers_row.addWidget(self.btn_workers_up)
        self._update_worker_buttons()
        og2.addLayout(workers_row)
        right_layout.addWidget(opt_group)

        right_layout.addStretch(1)

        # 转换按钮区
        action_box = QFrame()
        ab = QVBoxLayout(action_box)
        ab.setContentsMargins(0, 0, 0, 0)
        self.btn_convert = QPushButton("一键转换")
        self.btn_convert.setObjectName("primaryButton")
        self.btn_convert.setMinimumHeight(42)
        self.btn_convert.clicked.connect(self._start_convert)
        ab.addWidget(self.btn_convert)
        self.btn_stop = QPushButton("■ 停止")
        self.btn_stop.setObjectName("dangerButton")
        self.btn_stop.setMinimumHeight(36)
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self._stop_convert)
        ab.addWidget(self.btn_stop)
        self.file_progress = QProgressBar()
        self.file_progress.setRange(0, 100)
        self.file_progress.setValue(0)
        ab.addWidget(self.file_progress)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        ab.addWidget(self.progress)
        self.lbl_file_progress = QLabel("单文件进度: -")
        self.lbl_file_progress.setAlignment(Qt.AlignCenter)
        ab.addWidget(self.lbl_file_progress)
        self.lbl_progress = QLabel("就绪")
        self.lbl_progress.setAlignment(Qt.AlignCenter)
        ab.addWidget(self.lbl_progress)
        right_layout.addWidget(action_box)

        splitter.addWidget(right)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 0)

        # ---- 底部: 预览 + 日志 ----
        bottom = QTabWidget()
        # 预览
        self.preview_view = QTableView()
        self._preview_model = PreviewTableModel()
        self.preview_view.setModel(self._preview_model)
        self.preview_view.setAlternatingRowColors(True)
        self.preview_view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.preview_view.horizontalHeader().setDefaultSectionSize(58)
        # 预览区域空白处(视口/表头右侧)背景与表头一致, 避免窗口拉宽时出现突兀黑条
        self.preview_view.setStyleSheet(
            "QHeaderView { background-color: #E3E8EE; }"
        )
        self.preview_view.viewport().setAutoFillBackground(True)
        self.preview_view.viewport().setStyleSheet("background-color: #E3E8EE;")
        self.preview_view.verticalHeader().setDefaultSectionSize(28)
        self.preview_view.setMinimumHeight(150)
        self.preview_view.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.preview_view.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.lbl_preview = QLabel("单击列表文件可预览解析结果")
        self.lbl_preview.setObjectName("sectionTitle")
        pv_wrap = QWidget()
        pvl = QVBoxLayout(pv_wrap)
        pvl.setContentsMargins(6, 6, 6, 6)
        pvl.addWidget(self.lbl_preview)
        pvl.addWidget(self.preview_view, stretch=1)
        bottom.addTab(pv_wrap, "数据预览")

        # 日志
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumBlockCount(5000)
        bottom.addTab(self.log_view, "运行日志")

        bottom.setMinimumHeight(170)
        outer.addWidget(bottom, stretch=2)

        # 状态栏
        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self.status.showMessage("就绪")

    def _connect_log(self):
        self._log_emitter = LogEmitter()
        self._log_emitter.message.connect(self._append_log)

    def _setup_logging(self):
        handler = QLogHandler(self._log_emitter)
        handler.setLevel(logging.INFO)
        handler.setFormatter(logging.Formatter(
            "%(asctime)s,%(msecs)03d - [%(levelname)s] - %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"))
        root = logging.getLogger()
        root.setLevel(logging.DEBUG)
        root.addHandler(handler)

    # ---------------- 日志 ----------------
    def _append_log(self, text: str, level: str):
        color = {
            "info": "#1f2733",
            "success": "#1e8e3e",
            "warning": "#b7791f",
            "error": "#c0392b",
            "debug": "#5b6472",
        }.get(level, "#1f2733")
        self.log_view.appendHtml(f'<span style="color:{color};">{text}</span>')

    # ---------------- 文件管理 ----------------
    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择 CAN 日志文件", "",
            "CAN 日志 (*.asc);;所有文件 (*.*)",
        )
        if paths:
            self.add_file_paths(paths)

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
        self._refresh_table()
        self._refresh_summary()
        if added and self.file_table.rowCount() > 0 and self.file_table.currentRow() < 0:
            self.file_table.selectRow(0)

    def _add_one_file(self, p):
        p = os.path.normpath(p)
        if p in self._file_status:
            return False
        if os.path.splitext(p)[1].lower() != ".asc":
            logging.warning(f"跳过非 .asc 文件: {os.path.basename(p)}")
            return False
        size = os.path.getsize(p)
        self._files.append((p, size))
        self._file_status[p] = "待转换"
        logging.info(f"文件 {os.path.basename(p)} 已添加")
        return True

    def _remove_selected(self):
        if self._running:
            QMessageBox.information(self, "提示", "转换进行中，请先停止。")
            return
        rows = sorted({i.row() for i in self.file_table.selectedIndexes()}, reverse=True)
        for r in rows:
            if 0 <= r < len(self._files):
                p = self._files[r][0]
                del self._files[r]
                self._file_status.pop(p, None)
                logging.info(f"文件 {os.path.basename(p)} 已从列表移除")
        self._refresh_table()
        self._refresh_summary()
        if not self._files:
            self._reset_preview()

    def _clear_files(self):
        if self._running:
            QMessageBox.information(self, "提示", "转换进行中，请先停止。")
            return
        self._files.clear()
        self._file_status.clear()
        logging.info("已清空文件列表")
        self._refresh_table()
        self._refresh_summary()
        if not self._files:
            self._reset_preview()

    def _refresh_table(self):
        self.file_table.setRowCount(len(self._files))
        for i, (p, size) in enumerate(self._files):
            name_item = QTableWidgetItem(os.path.basename(p))
            name_item.setToolTip(p)
            size_item = QTableWidgetItem(self._fmt_size(size))
            status_item = QTableWidgetItem(self._file_status.get(p, ""))
            color = {
                "待转换": QColor("#8A919C"),
                "转换中": QColor("#B08A5A"),
                "完成": QColor("#6B8F7A"),
                "失败": QColor("#B57F7F"),
            }.get(self._file_status.get(p, ""), QColor("#3A3F47"))
            status_item.setForeground(color)
            font = status_item.font()
            font.setBold(True)
            status_item.setFont(font)
            self.file_table.setItem(i, 0, name_item)
            self.file_table.setItem(i, 1, size_item)
            self.file_table.setItem(i, 2, status_item)

    @staticmethod
    def _fmt_size(n):
        for unit in ("B", "KB", "MB", "GB"):
            if n < 1024:
                return f"{n:.1f} {unit}" if unit != "B" else f"{n} B"
            n /= 1024
        return f"{n:.1f} TB"

    def _refresh_summary(self):
        total = len(self._files)
        total_size = sum(s for _, s in self._files)
        self.status.showMessage(f"共 {total} 个文件 | 总大小 {self._fmt_size(total_size)}")

    # ---------------- 目录 ----------------
    def _toggle_output_dir(self, checked):
        self.out_dir_edit.setEnabled(checked)
        self.btn_browse.setEnabled(checked)
        self.btn_open.setEnabled(checked)

    def _browse_output_dir(self):
        initial = self.out_dir_edit.text().strip() or (
            os.path.dirname(self._files[0][0]) if self._files else "")
        d = QFileDialog.getExistingDirectory(self, "选择输出目录", initial)
        if d:
            self.out_dir_edit.setText(os.path.normpath(d))

    def _open_output_dir(self):
        d = self.out_dir_edit.text().strip()
        if not d:
            if self._files:
                d = os.path.dirname(self._files[0][0])
            else:
                QMessageBox.information(self, "提示", "请先添加文件或指定输出目录。")
                return
        os.makedirs(d, exist_ok=True)
        os.startfile(d)  # type: ignore[attr-defined]

    # ---------------- 转换 ----------------
    def _decrease_workers(self):
        if self.workers_value > 1:
            self.workers_value -= 1
            self.lbl_workers_value.setText(str(self.workers_value))
        self._update_worker_buttons()

    def _increase_workers(self):
        if self.workers_value < 32:
            self.workers_value += 1
            self.lbl_workers_value.setText(str(self.workers_value))
        self._update_worker_buttons()

    def _update_worker_buttons(self):
        self.btn_workers_down.setEnabled(self.workers_value > 1)
        self.btn_workers_up.setEnabled(self.workers_value < 32)

    def _current_options(self) -> ConvertOptions:
        raw = self.id_split_edit.text().strip()
        split_ids = []
        if raw:
            split_ids = pipeline.parse_id_split(raw)
        return ConvertOptions(
            use_summary=self.chk_summary.isChecked(),
            freeze_header=self.chk_freeze.isChecked(),
            auto_filter=self.chk_filter.isChecked(),
            max_workers=self.workers_value,
            split_ids=split_ids,
        )

    def _start_convert(self):
        if self._running:
            return
        if not self._files:
            QMessageBox.information(self, "提示", "请先添加 .asc 文件。")
            return
        if self.chk_specify_output.isChecked():
            out_dir = self.out_dir_edit.text().strip()
            if not out_dir:
                QMessageBox.warning(self, "提示", "请先指定输出目录。")
                return
            try:
                os.makedirs(out_dir, exist_ok=True)
            except Exception as e:
                QMessageBox.critical(self, "错误", f"无法创建输出目录: {e}")
                return
        else:
            out_dir = None

        try:
            options = self._current_options()
        except ValueError as e:
            QMessageBox.warning(self, "ID 分表", str(e))
            return

        self._running = True
        self.btn_convert.setEnabled(False)
        self.btn_stop.setEnabled(True)
        self.btn_add.setEnabled(False)
        self.btn_clear.setEnabled(False)
        for p in self._file_status:
            self._file_status[p] = "待转换"
        self._refresh_table()
        self.progress.setValue(0)
        self.lbl_progress.setText("准备中...")

        paths = [p for p, _ in self._files]
        self._convert_worker = ConvertWorker(paths, out_dir, options)
        self._convert_worker.file_started.connect(self._on_file_started)
        self._convert_worker.file_finished.connect(self._on_file_finished)
        self._convert_worker.progress.connect(self._on_progress)
        self._convert_worker.file_progress.connect(self._on_file_progress)
        self._convert_worker.batch_finished.connect(self._on_batch_finished)
        self._convert_thread = start_worker(self._convert_worker)

    def _stop_convert(self):
        if self._convert_worker:
            self._convert_worker.cancel()
            self.btn_stop.setEnabled(False)
            self.lbl_progress.setText("正在停止...")

    def _on_file_started(self, path):
        self._file_status[path] = "转换中"
        logging.info(f"开始转换: {os.path.basename(path)}")
        self._refresh_table()
        self.file_progress.setValue(0)
        self.lbl_file_progress.setText(f"单文件进度: {os.path.basename(path)}")

    def _on_file_finished(self, fr):
        path = os.path.normpath(fr.src_path)
        self._file_status[path] = "完成" if fr.ok else "失败"
        self._refresh_table()

    def _on_progress(self, done, total):
        pct = int(done / max(total, 1) * 100)
        self.progress.setValue(pct)
        self.lbl_progress.setText(f"已完成 {done}/{total} 个文件")

    def _on_file_progress(self, done, total):
        pct = int(done / max(total, 1) * 100)
        self.file_progress.setValue(pct)
        self.lbl_file_progress.setText(f"单文件进度: {pct}%")

    def _on_batch_finished(self, result):
        self._running = False
        self.btn_convert.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.btn_add.setEnabled(True)
        self.btn_clear.setEnabled(True)
        self.progress.setValue(100)
        self.lbl_progress.setText(
            f"完成: 成功 {result.success} / 失败 {result.failed}, 用时 {result.elapsed_ms} ms"
        )
        self.file_progress.setValue(100)
        self.lbl_file_progress.setText("单文件进度: 100%")
        self._refresh_table()
        if result.success:
            if self.chk_specify_output.isChecked() and self.out_dir_edit.text().strip():
                dest = self.out_dir_edit.text().strip()
            else:
                dest = "各 .asc 源目录"
            QMessageBox.information(
                self, "转换完成",
                f"成功 {result.success} 个文件, 失败 {result.failed} 个。\n"
                f"总用时 {result.elapsed_ms} ms\n\n输出目录: {dest}",
            )

    # ---------------- 预览 ----------------
    def _schedule_preview(self):
        if self._running:
            return
        self._preview_timer.start()

    def _reset_preview(self):
        """恢复到没有预览的初始界面"""
        self._preview_model.set_data([], [])
        self.preview_view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.preview_view.horizontalHeader().setDefaultSectionSize(58)
        self.lbl_preview.setText("单击列表文件可预览解析结果")

    def _preview_selected(self):
        if self._running:
            return
        if self._preview_thread is not None and self._preview_thread.isRunning():
            return
        row = self.file_table.currentRow()
        if row < 0 or row >= len(self._files):
            return
        path = self._files[row][0]
        max_rows = int(UI_CONFIG.get("max_preview_rows", 200))
        self.lbl_preview.setText(f"正在解析预览: {os.path.basename(path)} ...")
        self._preview_worker = PreviewWorker(path, max_rows=max_rows)
        self._preview_worker.preview_ready.connect(self._on_preview_ready)
        self._preview_worker.preview_failed.connect(self._on_preview_failed)
        self._preview_worker.preview_started.connect(
            lambda p: self.lbl_preview.setText(f"预览: {os.path.basename(p)}")
        )
        self._preview_thread = start_worker(self._preview_worker)

    def _on_preview_ready(self, headers, rows):
        self._preview_model.set_data(headers, rows)
        hdr = self.preview_view.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.Interactive)
        hdr.setDefaultSectionSize(58)
        # 固定且较窄的列宽, 至少 8 个字节列能清晰显示; 缩放不重排行/列
        for i, h in enumerate(headers):
            if h.startswith("byte"):
                w = 58
            elif h == "时间(s)":
                w = 95
            elif h == "通道":
                w = 48
            elif h == "ID":
                w = 70
            elif h == "方向":
                w = 48
            elif h == "类型":
                w = 42
            elif h == "长度":
                w = 46
            else:
                w = 60
            self.preview_view.setColumnWidth(i, w)
        self.preview_view.verticalHeader().setDefaultSectionSize(28)
        self.lbl_preview.setText(f"预览前 {len(rows)} 条帧")

    def _on_preview_failed(self, path, err):
        self.lbl_preview.setText(f"预览失败: {os.path.basename(path)}")
        self._append_log(f"预览失败 {os.path.basename(path)}: {err}", "error")
        self._preview_model.set_data([], [])

    # ---------------- 其他 ----------------
    def _show_help(self):
        QMessageBox.information(
            self, "使用说明",
            "1. 点击「添加文件」或直接把 .asc 文件/文件夹拖入左侧列表\n"
            "2. 默认输出到每个 .asc 所在目录；可勾选「指定输出目录」统一输出\n"
            "3. 点击「一键转换」，完成后自动生成格式化 Excel\n"
            "4. 生成的 Excel 包含: 数据表(冻结表头/筛选) + 统计表(各 ID 帧数/周期)\n"
            "5. 单击列表文件可预览解析结果\n\n"
            "【ID 分表】在右侧「格式选项」输入要分表的 ID（仅支持16进制，默认不带 0x 前缀），按英文逗号分隔（最多 16 个）。\n"
            "转换时会按这些 ID 筛选并生成对应 Sheet（仅生成实际存在的 ID），并保留总表，全部放在同一个工作簿中。\n"
            "支持范围 0x1 ~ 0x1FFFFFFF；如果不输入值，则不进行 ID 分表。\n\n"
            "仅支持: ZLG 导出的 .asc 日志, 标准帧 / 扩展帧 / CAN FD。",
        )

    def closeEvent(self, event):
        if self._running:
            ret = QMessageBox.question(
                self, "确认退出", "转换仍在进行，确定要退出吗？",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
            )
            if ret != QMessageBox.Yes:
                event.ignore()
                return
            if self._convert_worker:
                self._convert_worker.cancel()
            # 等待后台线程安全收尾, 避免 QThread 运行中被销毁导致崩溃/卡死
            if self._convert_thread is not None:
                self._convert_thread.quit()
                self._convert_thread.wait(8000)
        event.accept()