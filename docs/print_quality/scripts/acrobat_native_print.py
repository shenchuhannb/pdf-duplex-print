# -*- coding: utf-8 -*-
"""通过 Acrobat 原生打印对话框打印质量样本到 Microsoft Print to PDF。"""
import json
import os
import subprocess
import time
from pathlib import Path

from pywinauto import Desktop
from pywinauto.keyboard import send_keys

BASE = Path(__file__).resolve().parents[1]
OUT = BASE / "out"
SOURCE = OUT / "quality_sample.pdf"
OUTPUT = OUT / "acrobat_print.pdf"
ACROBAT = Path(r"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe")


def describe(window):
    rows = []
    for control in window.descendants():
        try:
            text = control.window_text()
            rect = control.rectangle()
            rows.append({"name": text, "type": control.element_info.control_type,
                         "rect": [rect.left, rect.top, rect.right, rect.bottom]})
        except Exception:
            continue
    return rows


def main():
    if OUTPUT.exists():
        OUTPUT.unlink()
    subprocess.Popen([str(ACROBAT), str(SOURCE)])
    main_window = None
    for _ in range(60):
        candidates = [w for w in Desktop(backend="uia").windows()
                      if "quality_sample" in w.window_text() and "Acrobat" in w.window_text()]
        if candidates:
            main_window = candidates[0]
            break
        time.sleep(1)
    if main_window is None:
        raise RuntimeError("未找到 Acrobat 文档主窗口")
    main_window.set_focus()
    time.sleep(2)
    existing = [w for w in main_window.descendants()
                if w.window_text() in ("打印", "Print") and w.element_info.control_type == "Window"]
    if not existing:
        send_keys("^p")
    dialog = None
    for _ in range(40):
        candidates = [w for w in main_window.descendants()
                      if w.window_text() in ("打印", "Print") and w.element_info.control_type == "Window"]
        if candidates:
            dialog = candidates[0]
            break
        time.sleep(0.5)
    if dialog is None:
        titles = [w.window_text() for w in Desktop(backend="uia").windows()]
        main_window.capture_as_image().save(OUT / "acrobat_after_ctrl_p.png")
        print(json.dumps({"windows": titles}, ensure_ascii=False))
        raise RuntimeError("未找到 Acrobat 打印对话框")
    time.sleep(2)
    dialog.capture_as_image().save(OUT / "acrobat_dialog.png")
    controls = describe(main_window)
    with open(OUT / "acrobat_controls.json", "w", encoding="utf-8") as handle:
        json.dump(controls, handle, ensure_ascii=False, indent=2)
    if os.environ.get("ACROBAT_SUBMIT") != "1":
        print(json.dumps({"dialog": dialog.window_text(), "controls": controls}, ensure_ascii=False))
        print("INSPECT_ONLY")
        return

    def control(title, kind):
        return next(w for w in main_window.descendants()
                    if w.element_info.control_type == kind and w.window_text() == title)

    shrink = control("缩小过大的页面", "RadioButton")
    if not shrink.is_selected():
        shrink.click()
    all_pages = control("所有页面(A)", "RadioButton")
    if not all_pages.is_selected():
        all_pages.click()
    auto = control("自动 ", "RadioButton")
    if not auto.is_selected():
        auto.click()
    for title in ("以灰度（黑白色）打印(Y)", "节省墨水/墨粉", "按照 PDF 页面大小选择纸张来源(Z)"):
        checkbox = control(title, "CheckBox")
        if checkbox.get_toggle_state():
            checkbox.click()
    combos = [c for c in main_window.descendants() if c.element_info.control_type == "ComboBox"]
    printer_combo = next(c for c in combos if c.rectangle().top < 500)
    comments_combo = next(c for c in combos if c.rectangle().top > 1000)
    try:
        comments_combo.select("文档")
    except Exception:
        comments_combo.click()
        send_keys("{END}")  # 本版本列表最后一项不是目标时，由下方读值检查阻止误打印。
        candidates = [w for w in main_window.descendants()
                      if w.element_info.control_type == "ListItem" and w.window_text() == "文档"]
        if not candidates:
            raise RuntimeError("未能选择 Acrobat‘注释和表单=文档’")
        candidates[0].click()
    time.sleep(1)
    settings = {
        "printer": getattr(printer_combo.iface_value, "CurrentValue", ""),
        "copies": control("1", "Edit").get_value() if False else 1,
        "page_range": "所有页面", "scaling": "缩小过大的页面",
        "orientation": "自动", "comments": getattr(comments_combo.iface_value, "CurrentValue", ""),
        "grayscale": control("以灰度（黑白色）打印(Y)", "CheckBox").get_toggle_state(),
        "ink_saver": control("节省墨水/墨粉", "CheckBox").get_toggle_state(),
        "choose_by_pdf_size": control("按照 PDF 页面大小选择纸张来源(Z)", "CheckBox").get_toggle_state(),
        "print_as_image": False,
    }
    with open(OUT / "acrobat_settings.json", "w", encoding="utf-8") as handle:
        json.dump(settings, handle, ensure_ascii=False, indent=2)
    if "Microsoft Print to PDF" not in str(settings["printer"]):
        raise RuntimeError(f"目标打印机核验失败：{settings['printer']!r}")
    if settings["comments"] and settings["comments"] != "文档":
        raise RuntimeError(f"注释和表单设置核验失败：{settings['comments']!r}")
    dialog.capture_as_image().save(OUT / "acrobat_dialog_final.png")
    print_button = next(w for w in main_window.descendants()
                        if w.element_info.control_type == "Button" and w.window_text() == "打印")
    print_button.click()
    save_dialog = None
    save_owner = None
    for _ in range(60):
        for top in Desktop(backend="uia").windows():
            candidates = [top] + top.descendants()
            matches = [w for w in candidates
                       if w.window_text() in ("将打印输出另存为", "Save Print Output As")
                       and w.element_info.control_type == "Window"]
            if matches:
                save_dialog = matches[0]
                save_owner = top
                break
        if save_dialog is not None:
            break
        time.sleep(0.5)
    if save_dialog is None:
        raise RuntimeError("未出现 Microsoft Print to PDF 保存对话框")
    save_dialog.set_focus()
    file_edit = next(c for c in save_owner.descendants()
                     if c.element_info.control_type == "Edit" and c.window_text() in ("文件名:", "File name:"))
    file_edit.set_edit_text(str(OUTPUT))
    save_button = next(c for c in save_owner.descendants()
                       if c.element_info.control_type == "Button" and c.window_text() in ("保存(S)", "Save"))
    save_button.click()
    deadline = time.monotonic() + 120
    previous = -1
    stable = 0
    while time.monotonic() < deadline:
        if OUTPUT.exists():
            size = OUTPUT.stat().st_size
            if size > 0 and size == previous:
                stable += 1
                if stable >= 6:
                    break
            else:
                stable = 0
            previous = size
        time.sleep(0.5)
    else:
        raise TimeoutError("Acrobat 打印输出未稳定")
    print(json.dumps({"ok": True, "output": str(OUTPUT), "settings": settings}, ensure_ascii=False))


if __name__ == "__main__":
    main()
