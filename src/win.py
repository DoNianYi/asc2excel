# -*- coding: utf-8 -*-
"""
asc2excel 程序入口(PySide6)
============================
用法: python win.py  (项目根目录执行 RUN.bat 亦可)
"""
import os
import sys
import logging
from datetime import datetime

# 保证从任意 cwd 启动都能正确 import
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(CURRENT_DIR)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QIcon

from src.core.config import LOGS_DIR
from src.ui import theme
from src.ui.main_window import MainWindow


def setup_file_logging():
    """把日志写入 logs/asc2excel_YYYY_MM_DD_AM|PM.log(一天最多两个文件)"""
    os.makedirs(LOGS_DIR, exist_ok=True)
    now = datetime.now()
    suffix = "AM" if now.hour < 12 else "PM"
    log_path = os.path.join(
        LOGS_DIR,
        f"asc2excel_{now.strftime('%Y_%m_%d')}_{suffix}.log",
    )
    handler = logging.FileHandler(log_path, mode="a", encoding="utf-8")
    handler.setLevel(logging.DEBUG)
    handler.setFormatter(logging.Formatter(
        "%(asctime)s,%(msecs)03d - [%(levelname)s] - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"))
    root = logging.getLogger()
    root.setLevel(logging.DEBUG)
    root.addHandler(handler)
    return log_path


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("asc2excel")
    app.setStyleSheet(theme.LIGHT_QSS)

    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        resource_root = os.path.dirname(exe_dir) if os.path.basename(exe_dir).lower() == "src" else getattr(sys, "_MEIPASS", PROJECT_ROOT)
    else:
        resource_root = PROJECT_ROOT
    icon_path = os.path.join(resource_root, "static", "transfer.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    setup_file_logging()
    logging.info("程序启动")

    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()