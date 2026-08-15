# -*- coding: utf-8 -*-
"""tkinter 版本入口"""
import os
import sys

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(CURRENT_DIR)
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from src.ui.tk_app import run_tk_app


if __name__ == "__main__":
    run_tk_app()