# -*- coding: utf-8 -*-
"""生成打印质量测试页，并执行本软件真实排版/GDI 打印链路（仅虚拟打印机）。"""
import ctypes
import hashlib
import json
import os
import platform
import sys
import threading
import time
from pathlib import Path

import fitz
import numpy as np
from PIL import Image, ImageDraw

PROJECT = Path(__file__).resolve().parents[3]
BASE = Path(__file__).resolve().parents[1]
OUT = BASE / "out"
PRINTER = "Microsoft Print to PDF"
DPI = int(os.environ.get("PRODUCT_DPI", "300"))
PRINT_QUALITY = os.environ.get("PRODUCT_PRINT_QUALITY", "normal")
sys.path.insert(0, str(PROJECT))

import pdf_layout  # noqa: E402
import printer_core  # noqa: E402


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def make_chart(path):
    w, h = 2400, 1400
    image = Image.new("RGB", (w, h), "white")
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, w - 1, h - 1), outline="black", width=4)
    # 水平/垂直线对：周期 4、8、16、32、64 像素。
    for index, period in enumerate((4, 8, 16, 32, 64)):
        x0 = 50 + index * 430
        for x in range(x0, min(x0 + 330, w - 50), period):
            draw.rectangle((x, 60, min(x + period // 2 - 1, w - 1), 420), fill="black")
        for y in range(480, 780, period):
            draw.rectangle((x0, y, min(x0 + 330, w - 1), y + period // 2 - 1), fill="black")
        draw.text((x0, 800), f"{period}px", fill="black")
    # 连续灰阶与 RGB 渐变。
    for x in range(50, w - 50):
        value = round(255 * (x - 50) / (w - 101))
        draw.line((x, 900, x, 1050), fill=(value, value, value))
        draw.line((x, 1100, x, 1250), fill=(value, 255 - value, (value * 3) % 256))
    # 斜线用于观察锯齿及重采样。
    for offset in range(-500, 2200, 80):
        draw.line((offset, 1380, offset + 500, 880), fill=(20, 20, 20), width=2)
    image.save(path, "PNG", dpi=(600, 600))


def make_sample():
    OUT.mkdir(parents=True, exist_ok=True)
    chart = OUT / "image_chart.png"
    source = OUT / "quality_sample.pdf"
    if source.exists() and chart.exists():
        return source, chart
    make_chart(chart)
    doc = fitz.open()
    page = doc.new_page(width=595.276, height=841.89)
    chinese_font = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "msyh.ttc"
    font_kwargs = {"fontname": "msyh", "fontfile": str(chinese_font)} if chinese_font.exists() else {}
    page.insert_text((36, 38), "打印质量对照测试 / Print Quality Audit", fontsize=14,
                     color=(0, 0, 0), **font_kwargs)
    page.insert_text((36, 58), "A4 · vector text + rules + 600 dpi PNG + grayscale/RGB", fontsize=8,
                     color=(0.15, 0.15, 0.15), **font_kwargs)
    y = 88
    for size in (5, 6, 7, 8, 10, 12):
        page.insert_text((36, y), f"{size} pt  中文字体边缘  Microsoft YaHei  0123456789  il1IL|",
                         fontsize=size, color=(0, 0, 0), **font_kwargs)
        y += 25
    page.insert_text((36, 242), "矢量细线：0.10 / 0.25 / 0.50 / 0.75 / 1.00 pt",
                     fontsize=8, **font_kwargs)
    for index, width in enumerate((0.10, 0.25, 0.50, 0.75, 1.00)):
        yy = 262 + index * 18
        page.draw_line((36, yy), (330, yy), color=(0, 0, 0), width=width)
        page.draw_line((350 + index * 20, 255), (350 + index * 20, 340), color=(0, 0, 0), width=width)
    for offset in range(0, 240, 20):
        page.draw_line((36 + offset, 355), (116 + offset, 275), color=(0, 0, 0), width=0.25)
    page.insert_image(fitz.Rect(36, 380, 370, 575), filename=str(chart), keep_proportion=False)
    page.insert_text((36, 594), "嵌入 PNG 原图 2400×1400，600 dpi 元数据；此处按 89×52 mm 放置（约 685 dpi）",
                     fontsize=6.5, **font_kwargs)
    # 11 级灰阶、RGB/二次色与连续渐变。
    for index in range(11):
        gray = index / 10
        page.draw_rect(fitz.Rect(400 + (index % 4) * 38, 380 + (index // 4) * 38,
                                 432 + (index % 4) * 38, 412 + (index // 4) * 38),
                       color=None, fill=(gray, gray, gray))
        page.insert_text((400 + (index % 4) * 38, 425 + (index // 4) * 38),
                         f"{index * 10}%", fontsize=6, **font_kwargs)
    colors = ((1, 0, 0), (0, 1, 0), (0, 0, 1), (0, 1, 1), (1, 0, 1), (1, 1, 0))
    for index, color in enumerate(colors):
        page.draw_rect(fitz.Rect(400 + (index % 3) * 52, 505 + (index // 3) * 52,
                                 446 + (index % 3) * 52, 551 + (index // 3) * 52),
                       color=None, fill=color)
    # 对齐/重影观察标记与页面边界安全标记。
    for x, yy in ((36, 650), (559, 650), (36, 800), (559, 800)):
        page.draw_line((x - 10, yy), (x + 10, yy), color=(0, 0, 0), width=0.25)
        page.draw_line((x, yy - 10), (x, yy + 10), color=(0, 0, 0), width=0.25)
        page.draw_circle((x, yy), 5, color=(0, 0, 0), width=0.25)
    page.insert_text((36, 690), "REGISTRATION / 重影检查：细十字与圆应只有一个边缘，不应出现双线。",
                     fontsize=8, **font_kwargs)
    doc.save(source, garbage=4, deflate=True)
    doc.close()
    return source, chart


def wait_file(path, timeout=120):
    deadline = time.monotonic() + timeout
    previous = -1
    stable = 0
    while time.monotonic() < deadline:
        if path.exists():
            size = path.stat().st_size
            if size > 0 and size == previous:
                stable += 1
                if stable >= 4:
                    return size
            else:
                stable = 0
            previous = size
        time.sleep(0.25)
    raise TimeoutError(f"打印输出未稳定：{path}")


def run_product(source):
    original_startdoc = printer_core._gdi32.StartDocW
    original_create_dc = printer_core._create_printer_dc
    output = OUT / "product_print.pdf"
    layout_pdf = OUT / "product_layout.pdf"
    capture = {}
    try:
        strict_hdc, strict_buffer = original_create_dc(PRINTER, printer_core.PrinterOptions(
            dpi=DPI, color_mode="color", print_quality=PRINT_QUALITY, ink_saver=False, annots=False))
        printer_core._gdi32.DeleteDC(strict_hdc)
        capture["strict_default_precheck"] = {"ok": True}
    except Exception as exc:
        capture["strict_default_precheck"] = {"ok": False, "error": str(exc)}

    def startdoc_with_output(hdc, ptr):
        info = ctypes.cast(ptr, ctypes.POINTER(printer_core._DOCINFOW)).contents
        info.lpszOutput = str(output)
        return original_startdoc(hdc, ctypes.byref(info))

    def create_dc_capture(name, options):
        hdc, buffer = original_create_dc(name, options)
        capture.update({
            "HORZRES": int(printer_core._gdi32.GetDeviceCaps(hdc, 8)),
            "VERTRES": int(printer_core._gdi32.GetDeviceCaps(hdc, 10)),
            "PHYSICALWIDTH": int(printer_core._gdi32.GetDeviceCaps(hdc, 110)),
            "PHYSICALHEIGHT": int(printer_core._gdi32.GetDeviceCaps(hdc, 111)),
            "PHYSICALOFFSETX": int(printer_core._gdi32.GetDeviceCaps(hdc, 112)),
            "PHYSICALOFFSETY": int(printer_core._gdi32.GetDeviceCaps(hdc, 113)),
            "LOGPIXELSX": int(printer_core._gdi32.GetDeviceCaps(hdc, 88)),
            "LOGPIXELSY": int(printer_core._gdi32.GetDeviceCaps(hdc, 90)),
            "effective_render_dpi": printer_core._effective_render_dpi(
                options, int(printer_core._gdi32.GetDeviceCaps(hdc, 88)),
                int(printer_core._gdi32.GetDeviceCaps(hdc, 90))),
            "options": dict(options.__dict__),
        })
        return hdc, buffer

    printer_core._gdi32.StartDocW = startdoc_with_output
    printer_core._create_printer_dc = create_dc_capture
    try:
        insets = printer_core.get_printable_insets_pt(PRINTER)
        options = pdf_layout.LayoutOptions(manual_duplex=False, annots=False,
                                           scale_mode="shrink", printable_insets_pt=insets)
        result = pdf_layout.compose_layout_pdf(str(source), [1], str(layout_pdf), options)
        capture["printable_insets_pt"] = insets
        capture["layout_side_scales"] = result.side_scales
        capture["layout_paper_pt"] = result.paper_pt
        if output.exists():
            output.unlink()
        printer = printer_core.GdiPrinter(PRINTER, printer_core.PrinterOptions(
            dpi=DPI, color_mode="color", print_quality=PRINT_QUALITY, ink_saver=False, annots=False))
        printer.print_pages(str(layout_pdf), [1], "PrintQuality-Product", threading.Event())
        wait_file(output)
    finally:
        printer_core._gdi32.StartDocW = original_startdoc
        printer_core._create_printer_dc = original_create_dc
    return layout_pdf, output, capture


def inspect_pdf(path):
    with fitz.open(path) as doc:
        images = []
        for page in doc:
            for info in page.get_images(full=True):
                xref = info[0]
                streams = doc.xref_get_key(xref, "Filter")
                images.append({"width": info[2], "height": info[3], "bpc": info[4],
                               "colorspace": info[5], "filter": streams[1]})
        return {"pages": doc.page_count, "page_rects": [list(p.rect) for p in doc],
                "text_chars": sum(len(p.get_text()) for p in doc),
                "fonts": sum(len(p.get_fonts()) for p in doc), "images": images,
                "bytes": path.stat().st_size, "sha256": sha256(path)}


def main():
    source, chart = make_sample()
    layout, product, capture = run_product(source)
    data = {
        "date": "2026-11-30", "os": platform.platform(), "python": sys.version,
        "pymupdf": fitz.VersionBind, "printer": PRINTER, "requested_dpi": DPI,
        "print_quality": PRINT_QUALITY, "devmode_compatibility_injection": False,
        "source": str(source), "chart": str(chart), "capture": capture,
        "pdfs": {name: inspect_pdf(path) for name, path in
                 (("source", source), ("product_layout", layout), ("product_print", product))},
    }
    with open(OUT / "product_run.json", "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
    print(json.dumps(data, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
