# -*- coding: utf-8 -*-
"""
后台任务(QThread + 信号)
==========================
- ConvertWorker: 批量转换, 通过信号把总进度/单文件进度/结果/日志发回主线程
- PreviewWorker: 解析选中文件的前 N 条帧用于预览
- LogEmitter + QLogHandler: 把 logging 输出桥接到 Qt 信号(供日志面板显示)
"""
import logging
import os
import threading

from PySide6.QtCore import QObject, QThread, Signal

from src.core import pipeline
from src.core.pipeline import ConvertOptions, FileResult, BatchResult
from src.core.asc_parser import parse_asc_file


class ConvertWorker(QObject):
    """运行在 QThread 中的批量转换任务"""
    file_started = Signal(str)                     # 文件开始转换
    file_finished = Signal(object)                 # FileResult
    progress = Signal(int, int)                    # 总进度 done, total_files
    file_progress = Signal(int, int)               # 单文件进度 done, total
    batch_finished = Signal(object)                # BatchResult
    log = Signal(str, str)                         # message, level
    finished = Signal()                            # 任务结束(退出线程)

    def __init__(self, files, out_dir, options: ConvertOptions):
        super().__init__()
        self.files = list(files)
        self.out_dir = out_dir
        self.options = options
        self._cancel_event = threading.Event()

    def cancel(self):
        self._cancel_event.set()

    def run(self):
        dest = self.out_dir if self.out_dir else "源文件目录"
        self.log.emit(f"开始转换 {len(self.files)} 个文件 -> {dest}", "info")
        self.progress.emit(0, len(self.files))

        def file_done_cb(fr: FileResult):
            self.file_finished.emit(fr)
            src_name = os.path.basename(fr.src_path)
            out_name = os.path.basename(fr.out_path)
            if fr.ok:
                self.log.emit(f"文件 {src_name} 成功转换为 {out_name}，耗时 {fr.elapsed_ms} ms", "info")
            else:
                self.log.emit(f"文件 {src_name} 转换失败: {fr.error}，耗时 {fr.elapsed_ms} ms", "error")

        result = pipeline.convert_batch(
            self.files,
            self.out_dir,
            self.options,
            progress_cb=lambda d, t: self.progress.emit(d, t),
            file_done_cb=file_done_cb,
            cancel_event=self._cancel_event,
            file_progress_cb=lambda d, t: self.file_progress.emit(d, t),
        )
        if self._cancel_event.is_set():
            self.log.emit("转换已取消", "warning")
        else:
            self.log.emit(
                f"批量转换完成: 成功 {result.success} / 失败 {result.failed}, 总用时 {result.elapsed_ms} ms",
                "info",
            )
        self.batch_finished.emit(result)
        self.finished.emit()


class PreviewWorker(QObject):
    """运行在 QThread 中的预览解析任务"""
    preview_ready = Signal(object, object)         # headers(list), rows(list)
    preview_failed = Signal(str, str)              # file, error
    preview_started = Signal(str)
    finished = Signal()                            # 任务结束(退出线程)

    def __init__(self, file_path, max_rows=200):
        super().__init__()
        self.file_path = file_path
        self.max_rows = max_rows
        self._cancel_event = threading.Event()

    def run(self):
        self.preview_started.emit(self.file_path)
        try:
            frames, stats = parse_asc_file(self.file_path, max_frames=self.max_rows, max_lines=2000)
            headers = ["时间(s)", "通道", "ID", "方向", "类型", "长度"]
            headers += [f"byte{i}" for i in range(max(stats.max_dlc, 8))]
            headers = headers[: max(len(headers), 6 + 8)]  # 保留足够列
            rows = []
            for f in frames:
                r = f.as_row()
                rows.append(r)
            # 对齐列数
            max_cols = len(headers)
            for r in rows:
                if len(r) < max_cols:
                    r.extend([""] * (max_cols - len(r)))
            self.preview_ready.emit(headers, rows)
        except Exception as e:
            self.preview_failed.emit(self.file_path, f"{type(e).__name__}: {e}")
        finally:
            self.finished.emit()


class LogEmitter(QObject):
    """把 logging 记录桥接为 Qt 信号"""
    message = Signal(str, str)                     # text, level


class QLogHandler(logging.Handler):
    """logging.Handler -> Qt 信号"""

    def __init__(self, emitter: LogEmitter):
        super().__init__()
        self.emitter = emitter

    def emit(self, record: logging.LogRecord):
        try:
            msg = self.format(record)
            self.emitter.message.emit(msg, record.levelname.lower())
        except Exception:
            pass


def start_worker(worker: QObject, slot_connectors=None):
    """
    把 worker 放入 QThread 并启动; 返回线程。
    slot_connectors: 可选 [(worker_signal, slot), ...] 在 moveToThread 前连接。
    """
    thread = QThread()
    worker.moveToThread(thread)
    thread.started.connect(worker.run)
    worker.finished.connect(thread.quit)
    thread.finished.connect(worker.deleteLater)
    thread.start()
    return thread