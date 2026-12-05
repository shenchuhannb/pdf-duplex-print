# -*- coding: utf-8 -*-
"""从最终版真实窗口生成 README 主界面与 Acrobat 后端截图，不执行打印。"""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import time

import capture_webapp_round3 as capture

ROOT = Path(__file__).resolve().parent.parent
SHOTS = ROOT / "docs" / "screenshots"
SAMPLE_DIR = Path(capture.tempfile.mkdtemp(prefix="pdf-final-src-"))
MAIN_SHOT = SHOTS / "final_main_1280.png"
ACROBAT_SHOT = SHOTS / "final_acrobat_backend_1280.png"


def main() -> int:
    for target in (MAIN_SHOT, ACROBAT_SHOT):
        if target.exists():
            target.unlink()
    pdf_a = capture.make_sample(str(SAMPLE_DIR / "季度报告-A.pdf"), 6, "季度报告 A")
    pdf_b = capture.make_sample(str(SAMPLE_DIR / "附录说明-B.pdf"), 4, "附录说明 B")
    bridge = capture.AppBridge()
    window = capture.webview.create_window(
        "PDF 批量双面打印工具", capture.app, js_api=bridge,
        width=1280, height=800, min_size=(1024, 680),
    )
    bridge.attach(window)

    def js(code):
        return window.evaluate_js(code)

    def wait_js(code, timeout=30.0):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            try:
                if js(code):
                    return True
            except Exception:
                pass
            time.sleep(0.15)
        return False

    def wait_preview(timeout=45.0):
        return wait_js(
            "(()=>{const img=document.querySelector('#preview-stage img');"
            "const st=document.getElementById('preview-status').textContent;"
            "return !!img && img.complete && img.naturalWidth>0"
            " && !st.includes('正在') && !document.querySelector("
            "'#preview-stage .preview-empty')})()", timeout=timeout)

    def worker():
        try:
            ready = wait_js(
                "!!(window.pywebview && window.pywebview.api && state.schemes"
                " && document.getElementById('btn-add'))")
            if not ready:
                raise RuntimeError("WebView 桥接未就绪")
            window.resize(1280, 800)
            js(f"void doAdd({json.dumps([pdf_a, pdf_b])})")
            if not wait_js("state.files.length === 2 && state.selected.size === 2"):
                raise RuntimeError("示例文件未加载")
            if not wait_preview():
                raise RuntimeError("最终版预览未加载")
            time.sleep(0.8)
            hwnd = int(window.native.Handle.ToInt64())
            capture.grab(hwnd, str(MAIN_SHOT))

            js("openAdvanced();"
               "document.getElementById('adv-print_backend').value='acrobat';"
               "document.getElementById('adv-print_backend').scrollIntoView({block:'center'});")
            time.sleep(0.8)
            capture.grab(hwnd, str(ACROBAT_SHOT))
            print("FINAL_SCREENSHOTS_OK", flush=True)
        except Exception:
            import traceback
            print("SHOT_ERROR:\n" + traceback.format_exc(), flush=True)
        finally:
            try:
                window.destroy()
            except Exception:
                pass

    capture.webview.start(gui="edgechromium", func=worker)
    return 0 if MAIN_SHOT.is_file() and ACROBAT_SHOT.is_file() else 1


if __name__ == "__main__":
    sys.exit(main())
