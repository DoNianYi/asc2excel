# -*- coding: utf-8 -*-
"""硬件检测与最优并发线程数计算"""
import os
import subprocess
from typing import Optional


def detect_cpu_cores() -> int:
    """CPU 逻辑核心数"""
    return os.cpu_count() or 4


def detect_memory_gb() -> Optional[float]:
    """物理内存总量(GB), 失败返回 None"""
    try:
        import psutil
        vm = psutil.virtual_memory()
        return round(vm.total / (1024 ** 3), 1)
    except Exception:
        return None


def detect_gpu_info():
    """返回 (GPU名称, 显存GB, 核心频率MHz); 检测不到返回 (None, None, None)"""
    try:
        out = subprocess.run(
            ["nvidia-smi", "--query-gpu=name,memory.total,clocks.gr",
             "--format=csv,noheader,nounits"],
            capture_output=True, text=True, timeout=5,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if out.returncode == 0 and out.stdout.strip():
            parts = [p.strip() for p in out.stdout.strip().split(",")]
            if len(parts) >= 3:
                name = parts[0]
                vram = float(parts[1]) / 1024.0
                clock = float(parts[2])
                return name, round(vram, 1), round(clock)
    except Exception:
        pass
    return None, None, None


def _compute_workers(logical: int, mem_gb: Optional[float], vram_gb: Optional[float]) -> int:
    """
    依据硬件计算最适并发线程数(内部上限 32)。

    转换任务单文件为流式解析+压缩, 主要受 CPU 与磁盘 I/O 影响,
    多线程可并行处理不同文件, 但线程过多会增加 GIL 竞争与磁盘争用, 收益递减。
    """
    physical = max(1, logical // 2)
    workers = physical
    if mem_gb is not None:
        if mem_gb >= 32:
            workers += 2
        elif mem_gb >= 16:
            workers += 1
        elif mem_gb < 6:
            workers = min(workers, 2)
        elif mem_gb < 4:
            workers = min(workers, 1)
    # 显存较大的机器整体性能更好, 适当上浮
    if vram_gb is not None and vram_gb >= 8:
        workers += 1
    return max(1, min(32, workers))


def hardware_profile() -> dict:
    """检测硬件并返回包含最优并发线程数的配置信息"""
    logical = detect_cpu_cores()
    mem = detect_memory_gb()
    gpu, vram, clock = detect_gpu_info()
    return {
        "cpu_logical": logical,
        "memory_gb": mem,
        "gpu": gpu,
        "vram_gb": vram,
        "gpu_clock_mhz": clock,
        "optimal_workers": _compute_workers(logical, mem, vram),
    }