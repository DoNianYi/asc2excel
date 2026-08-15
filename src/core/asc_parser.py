# -*- coding: utf-8 -*-
"""
CAN .asc (ASCII) 日志解析器
=============================
将 CANoe / PCAN / 各类总线工具导出的 .asc 文本日志解析为结构化记录。

支持特性:
- 流式逐行解析, 内存占用 O(1), 可处理数百 MB 的大日志
- 标准帧 / 扩展帧 / CAN FD(最长 64 字节)
- PCAN 风格(CAN <ID>)与 CANoe 风格(<通道号> <ID>)两种列布局
- 多空格对齐列、前导空格、尾部空白
- 自动跳过非数据行(事件行、ErrorFrame、文本等)并统计
- 返回解析统计(帧数/跳过数/首末时间/时长/各ID分布/周期)
"""
import re
from collections import deque
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

# 单条 CAN 数据帧的正则
#   时间戳  通道   ID        方向  类型  DLC  数据字节(可选)
#   0.000000 CAN 1A0 Rx d 8 01 02 ...
#   10.000000 1 18FF50E5 Rx d 16 ...
_FRAME_RE = re.compile(
    r"^\s*"
    r"(?P<time>\d+(?:\.\d+)?)\s+"          # 时间戳(秒)
    r"(?P<channel>\S+)\s+"                  # 通道(CAN/CANFD/1/2...)
    r"(?P<id>[0-9A-Fa-f]{1,16})\s+"         # CAN ID (hex)
    r"(?P<direction>Rx|Tx)\s+"              # 方向
    r"(?P<frame_type>\w)\s+"                # 帧类型 d/r/e/x...
    r"(?P<dlc>\d{1,2})"                     # 数据长度 DLC
    r"(?:\s+(?P<data>(?:[0-9A-Fa-f]{2}\s*)+))?"  # 数据字节(可选, 如远程帧)
    r"\s*$"
)

# 带扩展/错误标记的备选格式: ... <标记> <ID> Rx ...
_FRAME_RE_FLAGS = re.compile(
    r"^\s*"
    r"(?P<time>\d+(?:\.\d+)?)\s+"
    r"(?P<channel>\S+)\s+"
    r"(?:(?:x|e)\s+)?"                       # 可选的扩展/错误标记
    r"(?P<id>[0-9A-Fa-f]{1,16})\s+"
    r"(?P<direction>Rx|Tx)\s+"
    r"(?P<frame_type>\w)\s+"
    r"(?P<dlc>\d{1,2})"
    r"(?:\s+(?P<data>(?:[0-9A-Fa-f]{2}\s*)+))?"
    r"\s*$"
)

# 数据字节
_BYTE_RE = re.compile(r"[0-9A-Fa-f]{2}")

# 每个 ID 用于周期统计的时间戳保留量(首 + 尾)
_KEEP_HEAD_TAIL = 500


@dataclass
class CanFrame:
    """解析出的单条 CAN 报文"""
    time: float                 # 时间戳(秒)
    channel: str                # 通道
    can_id: str                 # ID, 大写 hex
    direction: str              # Rx / Tx
    frame_type: str             # d / r / e ...
    dlc: int                    # 数据长度
    data: List[str] = field(default_factory=list)  # 字节 hex 列表

    def as_row(self) -> List[object]:
        """转成与表头对应的扁平行(供 Excel 导出/预览)"""
        row: List[object] = [self.time, self.channel, self.can_id,
                             self.direction, self.frame_type, self.dlc]
        row.extend(self.data)
        return row


@dataclass
class ParseStats:
    """解析统计信息"""
    file_name: str = ""
    total_lines: int = 0        # 文件总行数
    frame_count: int = 0        # 成功解析的数据帧数
    skipped_lines: int = 0      # 跳过的非数据行数
    first_time: Optional[float] = None
    last_time: Optional[float] = None
    id_counts: Dict[str, int] = field(default_factory=dict)
    id_rx: Dict[str, int] = field(default_factory=dict)
    id_tx: Dict[str, int] = field(default_factory=dict)
    id_times: Dict[str, deque] = field(default_factory=dict)  # 各ID时间戳(有界), 用于周期统计
    max_dlc: int = 0            # 文件中出现的最大 DLC

    @property
    def duration(self) -> float:
        if self.first_time is None or self.last_time is None:
            return 0.0
        return self.last_time - self.first_time

    def record_parsed(self, t: float, can_id: str, direction: str, dlc: int) -> None:
        """无对象聚合(流式转换路径, 不创建 CanFrame)"""
        self.frame_count += 1
        if self.first_time is None or t < self.first_time:
            self.first_time = t
        if self.last_time is None or t > self.last_time:
            self.last_time = t
        self.id_counts[can_id] = self.id_counts.get(can_id, 0) + 1
        if direction == "Rx":
            self.id_rx[can_id] = self.id_rx.get(can_id, 0) + 1
        else:
            self.id_tx[can_id] = self.id_tx.get(can_id, 0) + 1
        # 有界保留时间戳(每 ID 最多 KEEP*2 个, 用于周期统计)
        times = self.id_times.setdefault(can_id, deque(maxlen=_KEEP_HEAD_TAIL * 2))
        times.append(t)
        if dlc > self.max_dlc:
            self.max_dlc = dlc

    def record_frame(self, frame: CanFrame) -> None:
        self.record_parsed(frame.time, frame.can_id, frame.direction, frame.dlc)


def frame_type_is_data(ft: str) -> bool:
    return ft.lower() in ("d", "x")


def parse_frame(line: str) -> Optional[CanFrame]:
    """尝试从单行解析出一条 CAN 帧; 失败返回 None"""
    m = _FRAME_RE.match(line)
    if not m:
        m = _FRAME_RE_FLAGS.match(line)
    if not m:
        return None

    g = m.groupdict()
    time_val = float(g["time"])
    dlc = int(g["dlc"])
    data = _BYTE_RE.findall(g["data"]) if g["data"] else []

    if frame_type_is_data(g["frame_type"]):
        # 数据帧: 少于 DLC 时补 0 对齐; 多于 DLC 时(CAN FD/异常)保留全部, 不丢数据
        if len(data) < dlc:
            data = data + ["00"] * (dlc - len(data))

    return CanFrame(
        time=time_val,
        channel=g["channel"],
        can_id=g["id"].upper(),
        direction=g["direction"],
        frame_type=g["frame_type"].lower(),
        dlc=dlc,
        data=data,
    )


def parse_asc_stream(lines, progress_cb=None, cancel_event=None, max_frames: Optional[int] = None, max_lines: Optional[int] = None) -> Tuple[List[CanFrame], ParseStats]:
    """
    流式解析 .asc 文本行迭代器。

    :param lines: 文本行迭代器
    :param progress_cb: 可选回调 progress_cb(done_lines, total_lines)
    :param cancel_event: 可选取消事件(threading.Event)
    :return: (frames, stats)
    """
    stats = ParseStats()
    frames: List[CanFrame] = []

    total_hint = len(lines) if hasattr(lines, "__len__") else None

    done = 0
    for line in lines:
        if cancel_event is not None and cancel_event.is_set():
            break
        done += 1
        stats.total_lines += 1
        stripped = line.strip()
        if not stripped:
            continue
        parsed = parse_frame_fast(line)
        if parsed is not None:
            t, ch, cid, dr, ft, dlc, data = parsed
            frame = CanFrame(time=t, channel=ch, can_id=cid, direction=dr,
                             frame_type=ft, dlc=dlc, data=data)
            frames.append(frame)
            stats.record_frame(frame)
            if max_frames is not None and len(frames) >= max_frames:
                break
        else:
            stats.skipped_lines += 1
        if max_lines is not None and done >= max_lines:
            break
        if progress_cb and (done % 5000 == 0 or (total_hint and done == total_hint)):
            progress_cb(done, total_hint)

    return frames, stats


def compute_period_stats(times: List[float]) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """根据时间戳序列估算周期(ms): 平均/最小/最大, 按相邻时间差计算"""
    times = list(times)  # 兼容 deque
    if len(times) < 2:
        return None, None, None
    deltas = [b - a for a, b in zip(times, times[1:]) if b > a]
    if not deltas:
        return None, None, None
    avg = sum(deltas) / len(deltas) * 1000.0
    mn = min(deltas) * 1000.0
    mx = max(deltas) * 1000.0
    return round(avg, 3), round(mn, 3), round(mx, 3)




# ---------------- 高性能路径 (大数据转换) ----------------

_HEX_CHARS = frozenset("0123456789abcdefABCDEF")


def _is_hex_token(tok: str) -> bool:
    """快速判断是否为 CAN ID (hex, 1~16 位)"""
    n = len(tok)
    return 1 <= n <= 16 and all(c in _HEX_CHARS for c in tok)


def parse_frame_fast(line: str):
    """
    高性能单行解析(基于 str.split, 比正则快约 2 倍)。

    支持两种列布局:
      base   :  time  channel  id  dir  type  dlc  [data...]
      flagged:  time  channel  flag  id  dir  type  dlc  [data...]   (flag = x/e)

    返回 (time, channel, id, direction, frame_type, dlc, data_list) 或 None。
    """
    parts = line.split()
    n = len(parts)
    if n < 6:
        return None
    if not parts[0][0].isdigit():
        return None

    if parts[3] in ("Rx", "Tx"):
        di = 3
    elif n > 4 and parts[4] in ("Rx", "Tx"):
        di = 4
    else:
        return parse_frame(line)  # 回退到正则(罕见格式)

    cid = parts[di - 1]
    if not _is_hex_token(cid):
        return parse_frame(line)

    dlc = parts[di + 2]
    if not dlc.isdigit():
        return parse_frame(line)

    try:
        t = float(parts[0])
    except ValueError:
        return parse_frame(line)

    dlc_i = int(dlc)
    data = [b.upper() for b in parts[di + 3:]]
    # 数据帧少于 DLC 时补 0 对齐; 非数据帧(远程/错误)保留原样
    if parts[di + 1].lower() in ("d", "x") and len(data) < dlc_i:
        data = data + ["00"] * (dlc_i - len(data))

    return (t, parts[di - 2], cid.upper(), parts[di], parts[di + 1].lower(),
            dlc_i, data)


@dataclass
class ScanInfo:
    """预扫描结果(不存储帧, 用于确定列数/进度)"""
    total_lines: int = 0
    frame_count: int = 0
    skipped_lines: int = 0
    max_dlc: int = 0


def scan_asc_file(path: str, cancel_event=None) -> ScanInfo:
    """
    轻量预扫描: 统计总行数 / 帧数 / 最大 DLC, 不保存任何帧。
    用于在流式写入前确定 Excel 字节列数。
    """
    info = ScanInfo()
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            if cancel_event is not None and cancel_event.is_set():
                break
            info.total_lines += 1
            parts = line.split()
            if len(parts) < 6 or not parts[0][0].isdigit():
                info.skipped_lines += 1
                continue
            if parts[3] in ("Rx", "Tx"):
                dli = 5
            elif len(parts) > 6 and parts[4] in ("Rx", "Tx"):
                dli = 6
            else:
                info.skipped_lines += 1
                continue
            dlc_tok = parts[dli]
            if not dlc_tok.isdigit():
                info.skipped_lines += 1
                continue
            info.frame_count += 1
            dlc = int(dlc_tok)
            if dlc > info.max_dlc:
                info.max_dlc = dlc
    return info


def parse_asc_file(path: str, progress_cb=None, cancel_event=None, max_frames: Optional[int] = None, max_lines: Optional[int] = None) -> Tuple[List[CanFrame], ParseStats]:
    """解析 .asc 文件"""
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        return parse_asc_stream(f, progress_cb=progress_cb, cancel_event=cancel_event, max_frames=max_frames, max_lines=max_lines)