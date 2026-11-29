# -*- coding: utf-8 -*-
"""PDF 批量双面打印工具 —— 统一启动入口（WebView2 界面）。

本文件保持为唯一启动入口（桌面快捷方式与 PyInstaller 冻结包均指向它）。
界面统一使用 pywebview + WebView2，业务逻辑拆分到：
  * core_utils.py    —— 异常、页码解析、拖拽数据解析等通用工具
  * pdf_layout.py    —— 页码/补页/双面页序/N-up/小册子/排版合成
  * printer_core.py  —— GDI 打印、DEVMODE、打印机状态与队列监听
  * settings_store.py—— 打印设置记忆
  * webapp/main.py   —— WebView2 界面入口、静态资源路由、无窗口自检与 Word worker 复用
  * webapp/bridge.py —— 前端桥接、原生文件选择、转换及打印任务编排

命令行：
    python pdf_duplex_print.py               # 启动 WebView2 界面
    python pdf_duplex_print.py --self-check  # 无窗口自检（供安装/升级脚本使用）
"""

import os
import sys

import pdf_layout as _pdf_layout
import printer_core as _printer_core
from log_setup import get_logger


def _check_dependencies() -> bool:
    """启动前检查 PyMuPDF / pywin32，缺失时给出中文安装提示。"""
    missing = []
    if getattr(_pdf_layout, "fitz", None) is None:
        missing.append("PyMuPDF（安装命令：pip install PyMuPDF）")
    if getattr(_printer_core, "win32print", None) is None:
        missing.append("pywin32（安装命令：pip install pywin32）")
    if not missing:
        return True
    print("缺少运行依赖：\n\n" + "\n".join(missing), flush=True)
    return False


def _install_exception_logging(logger) -> None:
    def log_unhandled(exc_type, exc_value, exc_tb):
        logger.critical("未处理异常", exc_info=(exc_type, exc_value, exc_tb))

    sys.excepthook = log_unhandled


def main(argv=None) -> int:
    """依赖检查后转入统一 WebView2 入口。

    Word/WPS 转换子进程（``--word-convert-worker``）与无窗口自检
    （``--self-check``）均由 ``webapp.main`` 复用同一可执行文件处理，
    以保证源码运行与冻结 EXE 行为一致。
    """
    logger = get_logger()
    _install_exception_logging(logger)
    logger.info(
        "应用启动：executable=%s source=%s cwd=%s argv=%s",
        sys.executable, os.path.abspath(__file__), os.getcwd(),
        sys.argv[1:] if argv is None else argv,
    )

    if not _check_dependencies():
        return 1

    from webapp import main as webapp_main
    return webapp_main.main(argv)


if __name__ == "__main__":
    raise SystemExit(main())
