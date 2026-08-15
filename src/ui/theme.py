# -*- coding: utf-8 -*-
"""界面主题: 简约低饱和工业工具风(浅灰 / 深灰 / 低饱和中性蓝)"""
import os
import sys

APP_NAME = "asc2excel - CAN/FD Message to Excel Tool"

def _resource_root():
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        if os.path.basename(exe_dir).lower() == "src":
            install_root = os.path.dirname(exe_dir)
            if os.path.isdir(os.path.join(install_root, "static")):
                return install_root
        return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


_ROOT = _resource_root()
_STATIC_DIR = os.path.join(_ROOT, "static")
STATIC_DIR = _STATIC_DIR
CHECK_ICON = os.path.join(_STATIC_DIR, "check.svg").replace("\\", "/")

LIGHT_QSS = """
* {
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", sans-serif;
    font-size: 14px;
    color: #3A3F47;
}
QMainWindow, QDialog, QWidget#centralPanel {
    background-color: #F5F6F7;
}
QToolTip {
    background-color: #FFFFFF;
    color: #3A3F47;
    border: 1px solid #D4D9DF;
    padding: 5px 8px;
    border-radius: 4px;
    font-size: 12px;
}
QToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #E2E5E9;
    padding: 6px;
    spacing: 6px;
}
QToolButton {
    background-color: #F2F3F5;
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    padding: 7px 16px;
    color: #3A3F47;
    font-weight: 600;
}
QToolButton:hover {
    background-color: #E8EEF5;
    border-color: #C7D4E4;
}
QToolButton:pressed {
    background-color: #DEE7F1;
}
QPushButton {
    background-color: #F2F3F5;
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    padding: 7px 16px;
    color: #3A3F47;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #E8EEF5;
    border-color: #C7D4E4;
}
QPushButton:pressed {
    background-color: #DEE7F1;
}
QPushButton:disabled {
    color: #A2A8B1;
    background-color: #F0F1F3;
    border-color: #E7E9EC;
}
QPushButton#primaryButton {
    background-color: #7A95B3;
    color: #FFFFFF;
    border: none;
    font-size: 15px;
    font-weight: 700;
    padding: 9px 22px;
}
QPushButton#primaryButton:hover {
    background-color: #849DB9;
}
QPushButton#primaryButton:pressed {
    background-color: #6B87A3;
}
QPushButton#primaryButton:disabled {
    background-color: #B5C3D3;
    color: #F2F5F8;
}
QPushButton#dangerButton {
    background-color: #C59B9B;
    color: #FFFFFF;
    border: none;
    font-weight: 700;
    padding: 8px 20px;
}
QPushButton#dangerButton:hover {
    background-color: #CBA5A5;
}
QPushButton#dangerButton:pressed {
    background-color: #B48A8A;
}
QPushButton#dangerButton:disabled {
    background-color: #D9C6C6;
    color: #FAF3F3;
}
QGroupBox {
    background-color: #FAFBFC;
    border: 1px solid #E2E5E9;
    border-radius: 8px;
    margin-top: 14px;
    padding-top: 12px;
    font-weight: 700;
    color: #3A3F47;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 12px;
    padding: 0 6px;
}
QLabel {
    background: transparent;
    color: #3A3F47;
}
QLabel#sectionTitle {
    font-size: 16px;
    font-weight: 700;
    color: #4A5260;
    padding: 2px;
}
QTableWidget, QTableView {
    background-color: #FFFFFF;
    alternate-background-color: #F6F7F9;
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    gridline-color: #EEF0F3;
    selection-background-color: #DCE5F0;
    selection-color: #2F3640;
    font-size: 13px;
}
QHeaderView::section {
    background-color: #E3E8EE;
    color: #3A3F47;
    border: none;
    border-bottom: 1px solid #D4D9DF;
    padding: 7px 8px;
    font-weight: 700;
    font-size: 13px;
}
QTableCornerButton::section {
    background-color: #E3E8EE;
    border: none;
}
QLineEdit, QSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #D4D9DF;
    border-radius: 6px;
    padding: 6px 9px;
    color: #3A3F47;
    font-size: 13px;
    selection-background-color: #DCE5F0;
}
QLineEdit:focus, QSpinBox:focus {
    border-color: #6B8CAE;
}
QProgressBar {
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    background-color: #E9ECEF;
    text-align: center;
    color: #3A3F47;
    font-weight: 600;
    height: 18px;
}
QProgressBar::chunk {
    background-color: #7A95B3;
    border-radius: 5px;
}
QPlainTextEdit {
    background-color: #FFFFFF;
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 12px;
    color: #3A3F47;
}
QStatusBar {
    background-color: #FFFFFF;
    border-top: 1px solid #E2E5E9;
    color: #8A919C;
    font-size: 13px;
}
QStatusBar::item {
    border: none;
}
QSplitter::handle {
    background-color: #E2E5E9;
}
QCheckBox {
    spacing: 7px;
    padding: 3px;
    color: #3A3F47;
}
QCheckBox::indicator {
    width: 17px;
    height: 17px;
    border: 1px solid #C5CBD3;
    border-radius: 3px;
    background: #FFFFFF;
}
QCheckBox::indicator:checked {
    border-color: #6B8CAE;
    background-color: #FFFFFF;
    image: url("__CHECK__");
}
QCheckBox::indicator:hover {
    border-color: #6B8CAE;
}
QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #C3C9D1;
    border-radius: 5px;
    min-height: 24px;
}
QScrollBar::handle:vertical:hover {
    background: #A8AFBA;
}
QScrollBar:horizontal {
    background: transparent;
    height: 10px;
    margin: 0;
}
QScrollBar::handle:horizontal {
    background: #C3C9D1;
    border-radius: 5px;
    min-width: 24px;
}
QScrollBar::add-line, QScrollBar::sub-line {
    width: 0;
    height: 0;
}
QTabWidget::pane {
    border: 1px solid #E2E5E9;
    border-radius: 6px;
    background: #FFFFFF;
    top: -1px;
}
QTabBar::tab {
    background: transparent;
    color: #8A919C;
    padding: 8px 20px;
    font-weight: 600;
    margin-right: 4px;
    border-bottom: 2px solid transparent;
}
QTabBar::tab:selected {
    color: #3A3F47;
    border-bottom: 2px solid #6B8CAE;
}
QTabBar::tab:hover:!selected {
    color: #4A5260;
}
""".replace("__CHECK__", CHECK_ICON)