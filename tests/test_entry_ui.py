# -*- coding: utf-8 -*-
"""启动入口与打包脚本：源码运行与发行版必须进入同一 WebView2 界面。"""
import os
import subprocess
import sys

import pdf_duplex_print

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as handle:
        return handle.read()


def test_entry_forwards_to_webview():
    """统一入口必须转入 webapp.main（WebView2），不再提供 Tk 界面分支。"""
    source = _read("pdf_duplex_print.py")
    assert "from webapp import main as webapp_main" in source
    assert "--ui" not in source
    assert pdf_duplex_print._check_dependencies() in (True, False)


def test_webview_entry_handles_word_worker_and_self_check():
    """冻结 EXE 复用同一可执行文件跑 Word worker 与无窗口自检。"""
    source = _read("webapp", "main.py")
    assert '"--word-convert-worker"' in source
    assert '"--self-check"' in source


def test_build_script_bundles_webview_and_static_assets():
    build = _read("tools", "build_exe.py")
    assert '"--onefile"' in build
    assert '"--collect-all", "webview"' in build
    assert '"--collect-all", "pywinauto"' in build
    assert '"--add-data", "webapp/static;webapp/static"' in build
    assert '"pdf_duplex_print.py"' in build
    # 旧 Tk 界面与批处理构建入口均已移除。
    assert "tkinterdnd2" not in build
    assert not os.path.exists(os.path.join(ROOT, "tools", "build_exe.bat"))
    assert not os.path.exists(os.path.join(ROOT, "run.bat"))
    workflow = _read(".github", "workflows", "windows.yml")
    assert ".venv\\Scripts\\python tools\\build_exe.py" in workflow
    assert "build_exe.bat" not in workflow
    assert "docs/audit_evidence/pdf_config_probe.py" not in workflow
    assert "docs/audit_evidence/integration_probe.py" not in workflow
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "cp1252"
    help_result = subprocess.run(
        [sys.executable, os.path.join(ROOT, "tools", "build_exe.py"), "--help"],
        cwd=ROOT, env=env, capture_output=True, timeout=30, check=False)
    assert help_result.returncode == 0, help_result.stderr.decode("utf-8", errors="replace")
    assert "用于构建的 Python 解释器" in help_result.stdout.decode("utf-8")
