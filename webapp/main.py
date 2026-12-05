# -*- coding: utf-8 -*-
"""pywebview 版入口：UI 用 WebView2（GPU 合成，resize 丝滑），后端 100% 复用。

路由方案：自建 bottle WSGI app 精确控制静态资源根目录，
绕开 pywebview 相对路径的 commonpath 解析（实测在子目录布局下 404）。
"""
import ctypes
import os
import sys
import tempfile

def _bundle_root() -> str:
    """源码根目录或 PyInstaller 解包根目录（onedir 的 _internal）。"""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return meipass
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


BUNDLE_ROOT = _bundle_root()
sys.path.insert(0, BUNDLE_ROOT)

import bottle
import webview

import window_geometry
from app_identity import get_process_app_user_model_id, set_process_app_user_model_id
from log_setup import get_logger
from webapp.bridge import AppBridge, WINDOW_DEFAULT_SIZE, WINDOW_MIN_SIZE

MIN_SIZE = WINDOW_MIN_SIZE
DEFAULT_SIZE = WINDOW_DEFAULT_SIZE
WEBAPP_DIR = os.path.join(BUNDLE_ROOT, "webapp")
STATIC_DIR = os.path.join(WEBAPP_DIR, "static")
APP_ICON = os.path.join(BUNDLE_ROOT, "app_icon.ico")

app = bottle.Bottle()


@app.route("/")
def index():
    return bottle.static_file("index.html", root=STATIC_DIR)


@app.route("/static/<file:path>")
def assets(file):
    return bottle.static_file(file, root=STATIC_DIR)


@app.route("/app-icon.ico")
def app_icon():
    return bottle.static_file("app_icon.ico", root=BUNDLE_ROOT)


def _init_dpi_awareness() -> None:
    """在读取显示器工作区前声明系统级 DPI 感知。

    pywebview 在 webview.start() 创建 WinForms 窗口时才调用 SetProcessDPIAware；
    若启动前读取几何，进程仍处于 DPI 虚拟化状态，150% DPI 下 Win32 会返回
    96 DPI 的“虚拟”像素，恢复出来的窗口会被再放大 1.5 倍。这里提前做同样的
    系统级声明（幂等，与 pywebview 的 DPI 口径一致）。
    """
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        get_logger().exception("设置进程 DPI 感知失败，窗口几何将按 96 DPI 处理")


def _startup_geometry(saved: str):
    """解析保存的窗口几何，返回 pywebview 需要的逻辑像素 (宽, 高, x, y)。

    复用 window_geometry：物理工作区按 DPI 换算后校验可见性，记录落在可见
    工作区内则恢复并夹回边界；无记录 / 多屏断开 / 越界 / 尺寸过小时回退为
    主屏居中的默认尺寸。异常时返回 None，由 pywebview 使用默认居中。
    """
    try:
        work_areas = window_geometry.list_work_areas()
        scale = window_geometry.system_dpi_scale()
        return window_geometry.choose_logical_geometry(
            saved, work_areas, scale, DEFAULT_SIZE, MIN_SIZE)
    except Exception:
        get_logger().exception("解析窗口几何失败，使用默认尺寸")
        return None


def _self_check() -> int:
    """无窗口自检：验证 WebView 运行所需依赖、打包资源与任务栏身份。

    结果写入环境变量 PDF_DUPLEX_SELF_CHECK_FILE 指定的文件（可选），否则
    打印到 stdout；首行 `ok=True/False` 供 tools/build_exe.py 判定冻结包
    是否完整（静态资源未打进 EXE 时这里会失败，而不是等到运行时 404）。
    """
    missing_deps = []
    for module_name in ("webview", "bottle", "fitz", "win32print", "pywinauto", "comtypes"):
        try:
            __import__(module_name)
        except Exception:
            missing_deps.append(module_name)
    missing_static = [name for name in ("index.html", "app.js", "style.css")
                      if not os.path.isfile(os.path.join(STATIC_DIR, name))]
    icon_exists = os.path.isfile(APP_ICON)
    aumid = ""
    try:
        set_process_app_user_model_id()
        aumid = get_process_app_user_model_id()
    except Exception:
        get_logger().exception("自检设置 AppUserModelID 失败")
    ok = (not missing_deps and not missing_static and icon_exists and bool(aumid))
    lines = [
        f"ok={ok}",
        "ui=webview",
        f"deps_missing={','.join(missing_deps) or '-'}",
        f"static_missing={','.join(missing_static) or '-'}",
        f"static_dir={STATIC_DIR}",
        f"icon_exists={icon_exists}",
        f"icon_size={os.path.getsize(APP_ICON) if icon_exists else 0}",
        f"aumid={aumid}",
        f"argv={' '.join(sys.argv[1:])}",
        f"pid={os.getpid()}",
    ]
    target = os.environ.get("PDF_DUPLEX_SELF_CHECK_FILE", "")
    if target:
        try:
            folder = os.path.dirname(os.path.abspath(target))
            os.makedirs(folder, exist_ok=True)
            fd, temp_target = tempfile.mkstemp(prefix="self_check_", dir=folder)
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write("\n".join(lines) + "\n")
            os.replace(temp_target, target)
        except OSError:
            get_logger().exception("自检结果写入失败：%s", target)
    else:
        print("\n".join(lines), flush=True)
    return 0 if ok else 1


def main(argv=None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    # 冻结 EXE 的 Word/WPS 转换子进程复用同一可执行文件（见 word_convert）。
    if args and args[0] == "--word-convert-worker":
        from word_convert import _main as word_convert_main
        return word_convert_main(args[1:])
    if "--self-check" in args:
        return _self_check()

    # 必须在创建 WinForms/WebView2 窗口前设置，任务栏才不会并入 pythonw.exe。
    set_process_app_user_model_id()
    _init_dpi_awareness()
    if os.environ.get("WV_SELFTEST") == "1":
        os.environ["APPDATA"] = tempfile.mkdtemp(prefix="pdf-duplex-selftest-")
    bridge = AppBridge()
    title = "PDF 批量双面打印工具"
    if os.environ.get("WV_SELFTEST") == "1":
        title += " [自检]"
    width, height = DEFAULT_SIZE
    x = y = None
    geometry = _startup_geometry(str(bridge.vars.get("window_geometry") or ""))
    if geometry is not None:
        width, height, x, y = geometry
    window = webview.create_window(
        title,
        app,                      # WSGI app：pywebview 自动起本地服务
        js_api=bridge,
        width=width,
        height=height,
        x=x,
        y=y,
        min_size=MIN_SIZE,
    )
    bridge.attach(window)
    # WebView2 (EdgeChromium)：Windows 默认引擎，GPU 合成渲染
    # 同时在 WinForms 初始化阶段设置 Form.Icon；bridge 再补齐窗口类/小图标。
    webview.start(gui="edgechromium", debug=os.environ.get("WV_DEBUG") == "1",
                  icon=APP_ICON)
    return 0


if __name__ == "__main__":
    sys.exit(main())
