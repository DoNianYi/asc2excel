# -*- coding: utf-8 -*-
"""
asc2excel 配置加载
====================
从项目根目录的 config.json 加载路径与转换选项。
"""
import os
import sys
import json

_FROZEN = getattr(sys, "frozen", False)


def _install_root():
    """安装结构: <安装目录>/src/asc2excel.exe -> 返回安装目录, 否则 None"""
    if _FROZEN:
        exe_dir = os.path.dirname(sys.executable)
        if os.path.basename(exe_dir).lower() == "src":
            return os.path.dirname(exe_dir)
    return None


_INSTALL_ROOT = _install_root()
if _FROZEN:
    PROJECT_ROOT = _INSTALL_ROOT or getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    CONFIG_JSON_PATH = os.path.join(getattr(sys, "_MEIPASS", PROJECT_ROOT), "config.json")
else:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    PROJECT_ROOT = os.path.dirname(os.path.dirname(script_dir))  # src/core -> 项目根
    CONFIG_JSON_PATH = os.path.join(PROJECT_ROOT, "config.json")


def load_config():
    if os.path.exists(CONFIG_JSON_PATH):
        with open(CONFIG_JSON_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


_config = load_config()

# 目录
if _INSTALL_ROOT:
    LOGS_DIR = os.path.join(_INSTALL_ROOT, "logs")
elif _FROZEN:
    LOGS_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "asc2excel", "logs")
else:
    LOGS_DIR = os.path.join(PROJECT_ROOT, _config.get("logs_dir", "logs"))

# UI 配置
UI_CONFIG = _config.get("ui", {})
# 转换选项
CONVERT_CONFIG = _config.get("convert", {})