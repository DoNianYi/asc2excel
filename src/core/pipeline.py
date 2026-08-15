# -*- coding: utf-8 -*-
"""
转换流水线(高性能流式版)
==========================
把 .asc 日志一键转换为格式化 Excel:

  convert_file():   两趟式 预扫描 -> 流式解析+直写 xlsx
                    内存 O(1), 100 万行级日志可轻松处理
  convert_batch():  多文件并发转换(线程池), 带总进度与取消
"""
import os
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from typing import Callable, Dict, List, Optional

from src.core import asc_parser
from src.core.asc_parser import ParseStats
from src.core.fast_xlsx import FastXlsxWriter, SummarySheet

# 转换选项(从 config.json 加载)
@dataclass
class ConvertOptions:
    use_summary: bool = True
    freeze_header: bool = True
    auto_filter: bool = True
    max_workers: int = 4

    @classmethod
    def from_config(cls, cfg: dict) -> "ConvertOptions":
        c = cfg.get("convert", {})
        return cls(
            use_summary=c.get("use_summary_sheet", True),
            freeze_header=c.get("freeze_header", True),
            auto_filter=c.get("auto_filter", True),
            max_workers=int(c.get("max_workers", 4)),
        )


@dataclass
class FileResult:
    """单个文件的转换结果"""
    src_path: str
    out_path: str = ""
    ok: bool = False
    error: str = ""
    frame_count: int = 0
    elapsed_ms: int = 0
    detail: str = ""


@dataclass
class BatchResult:
    """批量转换结果"""
    total: int = 0
    success: int = 0
    failed: int = 0
    results: List[FileResult] = field(default_factory=list)
    elapsed_ms: int = 0

    @property
    def ok(self) -> bool:
        return self.failed == 0


def default_output_name(asc_path: str, out_dir: str) -> str:
    """输出文件名: #原名.xlsx"""
    base = os.path.splitext(os.path.basename(asc_path))[0]
    return os.path.join(out_dir, f"#{base}.xlsx")


def _headers(num_bytes: int) -> List[str]:
    return ["时间(s)", "通道", "ID", "方向", "类型", "长度"] + \
           [f"byte{i}" for i in range(num_bytes)]


def _col_styles(num_bytes: int) -> List[int]:
    return [FastXlsxWriter.S_TIME, FastXlsxWriter.S_TEXT, FastXlsxWriter.S_TEXT,
            FastXlsxWriter.S_TEXT, FastXlsxWriter.S_TEXT, FastXlsxWriter.S_NUM] + \
           [FastXlsxWriter.S_TEXT] * num_bytes


def _widths(num_bytes: int) -> List[int]:
    return [14, 8, 14, 8, 7, 7] + [7] * num_bytes


def _fmt(seconds: float) -> str:
    return f"{seconds:.6f}"


def convert_file(asc_path: str, out_path: str, options: ConvertOptions,
                 progress_cb: Optional[Callable[[int, int], None]] = None,
                 cancel_event: Optional[threading.Event] = None) -> FileResult:
    """
    转换单个文件(两趟流式, 内存 O(1))。

    第 1 趟: 预扫描 -> 总行数 / 帧数 / 最大 DLC(决定字节列数)
    第 2 趟: 流式解析 + 直写 xlsx

    :param progress_cb: 进度回调(done, total), total 为 总行数*2(含扫描趟)
    """
    result = FileResult(src_path=asc_path, out_path=out_path)
    start = time.perf_counter()
    try:
        # ---- 第 1 趟: 预扫描 ----
        if progress_cb:
            progress_cb(0, 1)
        scan = asc_parser.scan_asc_file(asc_path, cancel_event=cancel_event)
        if cancel_event is not None and cancel_event.is_set():
            result.error = "已取消"
            return result
        total_lines = scan.total_lines or 1
        total_units = total_lines * 2
        if progress_cb:
            progress_cb(total_lines, total_units)   # 扫描完成(50%)

        num_bytes = max(scan.max_dlc, 8)
        num_bytes = min(num_bytes, 64)
        headers = _headers(num_bytes)

        stats = ParseStats()
        stats.file_name = os.path.basename(asc_path)
        stats.total_lines = scan.total_lines
        stats.skipped_lines = scan.skipped_lines

        # ---- 第 2 趟: 流式解析 + 直写 ----
        writer = FastXlsxWriter(
            out_path, headers, _col_styles(num_bytes), _widths(num_bytes),
            freeze_header=options.freeze_header, banded=False,
            auto_filter=options.auto_filter,
        )
        # 表头行
        writer.append_row(headers, row_index=1,
                          styles=[FastXlsxWriter.S_HEADER] * len(headers))

        n = 0
        with open(asc_path, "r", encoding="utf-8", errors="replace") as f:
            for done, line in enumerate(f, start=1):
                if cancel_event is not None and cancel_event.is_set():
                    break
                parsed = asc_parser.parse_frame_fast(line)
                if parsed is not None:
                    t, ch, cid, dr, ft, dlc, data = parsed
                    n += 1
                    writer.append_frame_row(t, ch, cid, dr, ft, dlc, data, num_bytes)
                    stats.record_parsed(t, cid, dr, dlc)
                if progress_cb and (done % 10000 == 0 or done == total_lines):
                    progress_cb(total_lines + done, total_units)

        if cancel_event is not None and cancel_event.is_set():
            result.error = "已取消"
            try:
                os.unlink(out_path)
            except OSError:
                pass
            return result

        # ---- 统计表 ----
        summary = build_summary(stats) if options.use_summary else None
        writer.finish(summary)

        result.ok = True
        result.frame_count = stats.frame_count
        result.elapsed_ms = int((time.perf_counter() - start) * 1000)
        result.detail = (
            f"帧数={stats.frame_count}, 跳过={stats.skipped_lines}, "
            f"时长={stats.duration:.2f}s, 用时={result.elapsed_ms}ms"
        )
        return result
    except Exception as e:
        result.error = f"{type(e).__name__}: {e}"
        result.elapsed_ms = int((time.perf_counter() - start) * 1000)
        return result


def build_summary(stats: ParseStats) -> SummarySheet:
    """构造统计表(基本信息 + 各 ID 分布/周期)"""
    ss = SummarySheet("统计")
    S = FastXlsxWriter
    title = f"转换统计  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ss.append_row([title], styles=[S.S_TEXT])
    ss.append_row([])
    ss.append_row(["基本信息"], styles=[S.S_HEADER, S.S_HEADER, S.S_HEADER])
    info = [
        ("文件名", stats.file_name),
        ("总行数", stats.total_lines),
        ("有效数据帧数", stats.frame_count),
        ("跳过非数据行", stats.skipped_lines),
        ("开始时间(s)", round(stats.first_time, 6) if stats.first_time is not None else "-"),
        ("结束时间(s)", round(stats.last_time, 6) if stats.last_time is not None else "-"),
        ("总时长(s)", round(stats.duration, 6)),
        ("最大数据长度(字节)", stats.max_dlc),
    ]
    for k, v in info:
        ss.append_row([k, v], styles=[S.S_TEXT, S.S_NUM])

    ss.append_row([])
    ss.append_row(["各 ID 报文统计(按帧数降序)"], styles=[S.S_TEXT])
    ss.append_row(["ID", "总帧数", "Rx帧数", "Tx帧数", "平均周期(ms)", "最小周期(ms)", "最大周期(ms)"],
                  styles=[S.S_HEADER] * 7)
    items = sorted(stats.id_counts.items(), key=lambda kv: kv[1], reverse=True)
    for cid, cnt in items:
        avg, mn, mx = asc_parser.compute_period_stats(stats.id_times.get(cid, []))
        vals = [cid, cnt, stats.id_rx.get(cid, 0), stats.id_tx.get(cid, 0),
                avg if avg is not None else "-", mn if mn is not None else "-",
                mx if mx is not None else "-"]
        ss.append_row(vals, styles=[S.S_TEXT, S.S_NUM, S.S_NUM, S.S_NUM,
                                    S.S_NUM, S.S_NUM, S.S_NUM])
    return ss


def convert_batch(asc_paths: List[str], out_dir: Optional[str], options: ConvertOptions,
                  progress_cb: Optional[Callable[[int, int], None]] = None,
                  file_done_cb: Optional[Callable[[FileResult], None]] = None,
                  cancel_event: Optional[threading.Event] = None,
                  file_progress_cb: Optional[Callable[[int, int], None]] = None) -> BatchResult:
    """批量转换多个文件(线程池并发)。

    :param out_dir: 指定输出目录; None 表示输出到每个 .asc 所在的源目录
    :param file_progress_cb: 单文件内部进度回调(done, total), total 为该文件总行数*2
    """
    result = BatchResult(total=len(asc_paths))
    start = time.perf_counter()
    if not asc_paths:
        return result

    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    done_count = 0

    def _run_one(asc_path: str) -> FileResult:
        target_dir = out_dir if out_dir else os.path.dirname(asc_path)
        out_path = default_output_name(asc_path, target_dir)
        return convert_file(asc_path, out_path, options,
                            progress_cb=file_progress_cb,
                            cancel_event=cancel_event)

    with ThreadPoolExecutor(max_workers=options.max_workers) as executor:
        futures = {executor.submit(_run_one, p): p for p in asc_paths}
        for fut in as_completed(futures):
            if cancel_event is not None and cancel_event.is_set():
                break
            fr = fut.result()
            done_count += 1
            result.results.append(fr)
            if fr.ok:
                result.success += 1
            else:
                result.failed += 1
            if file_done_cb:
                file_done_cb(fr)
            if progress_cb:
                progress_cb(done_count, result.total)

    result.elapsed_ms = int((time.perf_counter() - start) * 1000)
    return result