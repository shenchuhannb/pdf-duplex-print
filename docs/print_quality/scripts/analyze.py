# -*- coding: utf-8 -*-
"""对源文件、本软件打印和 Acrobat 原生打印做同渲染器、同 DPI 的 ROI 比较。"""
import hashlib
import json
import math
from pathlib import Path

import cv2
import fitz
import numpy as np
from PIL import Image, ImageDraw
from skimage.metrics import structural_similarity

BASE = Path(__file__).resolve().parents[1]
OUT = BASE / "out"
DPI = 600
PATHS = {"source": OUT / "quality_sample.pdf",
         "product": OUT / "product_print.pdf",
         "acrobat": OUT / "acrobat_print.pdf"}
ROIS = {
    "text": (30, 68, 560, 225),
    "fine_lines": (30, 245, 555, 350),
    "image": (36, 380, 370, 575),
    "grayscale": (395, 375, 555, 490),
    "color": (395, 500, 555, 560),
    "registration": (20, 630, 580, 815),
    "full_page": (0, 0, 595.276, 841.89),
}


def render(path):
    with fitz.open(path) as doc:
        pix = doc[0].get_pixmap(dpi=DPI, colorspace=fitz.csRGB, alpha=False)
        array = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3).copy()
        page_rect = tuple(doc[0].rect)
    return array, page_rect


def crop(array, rect):
    scale = DPI / 72.0
    x0, y0, x1, y1 = [round(v * scale) for v in rect]
    return array[y0:y1, x0:x1]


def metrics(reference, candidate):
    ref = cv2.cvtColor(reference, cv2.COLOR_RGB2GRAY).astype(np.float64)
    out = cv2.cvtColor(candidate, cv2.COLOR_RGB2GRAY).astype(np.float64)
    diff = np.abs(ref - out)
    mse = float(np.mean((ref - out) ** 2))
    return {
        "rgb_mae_255": round(float(np.abs(reference.astype(np.float64) - candidate.astype(np.float64)).mean()), 4),
        "gray_mae_255": round(float(diff.mean()), 4),
        "gray_rmse_255": round(math.sqrt(mse), 4),
        "psnr_db": round(float(10 * math.log10(255 ** 2 / mse)), 4) if mse else None,
        "ssim": round(float(structural_similarity(ref, out, data_range=255)), 6),
        "diff_gt_32_ratio": round(float((diff > 32).mean()), 6),
        "diff_gt_16_ratio": round(float((diff > 16).mean()), 6),
    }


def line_profile_metrics(arrays):
    result = {}
    scale = DPI / 72.0
    y0, y1 = round(270 * scale), round(330 * scale)
    for name, array in arrays.items():
        gray = cv2.cvtColor(array, cv2.COLOR_RGB2GRAY).astype(np.float64)
        rows = []
        for index, width_pt in enumerate((0.10, 0.25, 0.50, 0.75, 1.00)):
            expected = round((350 + index * 20) * scale)
            profile = gray[y0:y1, expected - 10:expected + 11].mean(axis=0)
            minimum = float(profile.min())
            center = int(profile.argmin())
            threshold = (255.0 + minimum) / 2.0
            left = center
            while left > 0 and profile[left] < threshold:
                left -= 1
            right = center
            while right < len(profile) - 1 and profile[right] < threshold:
                right += 1
            fwhm = float(right - left)
            rows.append({"width_pt": width_pt, "min_gray": round(minimum, 3),
                         "fwhm_device_px": round(fwhm, 3),
                         "fwhm_mm": round(fwhm / DPI * 25.4, 5)})
        result[name] = rows
    return result


def patch_metrics(arrays):
    result = {}
    scale = DPI / 72.0
    for name, array in arrays.items():
        grays = []
        for index in range(11):
            cx = 400 + (index % 4) * 38 + 16
            cy = 380 + (index // 4) * 38 + 16
            x0, x1 = round((cx - 7) * scale), round((cx + 7) * scale)
            y0, y1 = round((cy - 7) * scale), round((cy + 7) * scale)
            patch = array[y0:y1, x0:x1].reshape(-1, 3)
            grays.append({"level": index * 10,
                          "mean_rgb": [round(float(v), 3) for v in patch.mean(axis=0)],
                          "std_rgb": [round(float(v), 3) for v in patch.std(axis=0)]})
        colors = []
        for index in range(6):
            cx = 400 + (index % 3) * 52 + 23
            cy = 505 + (index // 3) * 52 + 23
            x0, x1 = round((cx - 10) * scale), round((cx + 10) * scale)
            y0, y1 = round((cy - 10) * scale), round((cy + 10) * scale)
            patch = array[y0:y1, x0:x1].reshape(-1, 3)
            colors.append({"mean_rgb": [round(float(v), 3) for v in patch.mean(axis=0)],
                           "std_rgb": [round(float(v), 3) for v in patch.std(axis=0)]})
        result[name] = {"grayscale": grays, "colors": colors}
    return result


def high_frequency_metrics(arrays):
    """嵌入图表中各周期竖直线对的灰度调制；数值越高不代表绝对越好，需与源图比较。"""
    result = {}
    scale = DPI / 72.0
    for name, array in arrays.items():
        gray = cv2.cvtColor(array, cv2.COLOR_RGB2GRAY).astype(np.float64)
        rows = []
        for index, period in enumerate((4, 8, 16, 32, 64)):
            chart_x = 50 + index * 430
            x0 = 36 + chart_x / 2400 * 334
            x1 = 36 + (chart_x + 330) / 2400 * 334
            y0 = 380 + 60 / 1400 * 195
            y1 = 380 + 420 / 1400 * 195
            patch = gray[round(y0 * scale):round(y1 * scale),
                         round(x0 * scale):round(x1 * scale)]
            rows.append({"source_period_px": period,
                         "gray_std": round(float(patch.std()), 4),
                         "p10_p90_range": round(float(np.percentile(patch, 90) - np.percentile(patch, 10)), 4)})
        result[name] = rows
    return result


def registration_alignment(arrays):
    reference = crop(arrays["source"], ROIS["registration"])
    reference_gray = cv2.cvtColor(reference, cv2.COLOR_RGB2GRAY).astype(np.float32)
    result = {}
    for name in ("product", "acrobat"):
        candidate = crop(arrays[name], ROIS["registration"])
        candidate_gray = cv2.cvtColor(candidate, cv2.COLOR_RGB2GRAY).astype(np.float32)
        (dx, dy), response = cv2.phaseCorrelate(reference_gray, candidate_gray)
        result[name] = {"dx_analysis_px": round(dx, 5), "dy_analysis_px": round(dy, 5),
                        "response": round(float(response), 6)}
    return result


def comparison_image(arrays, name, rect, zoom=2):
    crops = [crop(arrays[key], rect) for key in ("source", "product", "acrobat")]
    height = max(c.shape[0] for c in crops)
    width = max(c.shape[1] for c in crops)
    label_h = 34
    canvas = Image.new("RGB", (width * 3 + 20, height + label_h), "#dddddd")
    draw = ImageDraw.Draw(canvas)
    for index, (label, array) in enumerate(zip(("Source", "Product", "Acrobat native"), crops)):
        image = Image.fromarray(array)
        x = index * (width + 10)
        canvas.paste(image, (x, label_h))
        draw.text((x + 5, 10), label, fill="black")
    if zoom != 1:
        canvas = canvas.resize((canvas.width * zoom, canvas.height * zoom), Image.Resampling.NEAREST)
    canvas.save(OUT / f"compare_{name}.png")


def raw_image_hashes(path):
    with fitz.open(path) as doc:
        result = []
        for image in doc[0].get_images(full=True):
            xref = image[0]
            raw = doc.xref_stream_raw(xref)
            result.append({"xref": xref, "width": image[2], "height": image[3],
                           "filter": doc.xref_get_key(xref, "Filter")[1],
                           "raw_sha256": hashlib.sha256(raw).hexdigest()})
        return result


def object_summary(path):
    with fitz.open(path) as doc:
        page = doc[0]
        images = [{"width": i[2], "height": i[3], "bpc": i[4], "colorspace": i[5],
                   "filter": doc.xref_get_key(i[0], "Filter")[1]} for i in page.get_images(full=True)]
        return {"page_rect": list(page.rect), "text_chars": len(page.get_text()),
                "font_count": len(page.get_fonts()), "drawing_count": len(page.get_drawings()),
                "image_count": len(images), "images": images, "bytes": path.stat().st_size,
                "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}


def secondary_roi_metrics(dpi):
    arrays = {}
    scale = dpi / 72.0
    for name, path in PATHS.items():
        with fitz.open(path) as doc:
            pix = doc[0].get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
            arrays[name] = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                pix.height, pix.width, 3).copy()
    if len({array.shape for array in arrays.values()}) != 1:
        raise ValueError(f"{dpi} DPI 像素尺寸不一致")
    result = {}
    for roi_name in ("text", "fine_lines", "image", "grayscale", "color", "full_page"):
        rect = ROIS[roi_name]
        x0, y0, x1, y1 = [round(v * scale) for v in rect]
        source = arrays["source"][y0:y1, x0:x1]
        result[roi_name] = {name: metrics(source, arrays[name][y0:y1, x0:x1])
                            for name in ("product", "acrobat")}
    return result


def main():
    arrays = {}
    page_rects = {}
    for name, path in PATHS.items():
        arrays[name], page_rects[name] = render(path)
    shapes = {name: list(array.shape) for name, array in arrays.items()}
    if len({tuple(value) for value in shapes.values()}) != 1:
        raise ValueError(f"渲染像素尺寸不一致：{shapes}")
    result = {
        "analysis_renderer": f"PyMuPDF {fitz.VersionBind}", "analysis_dpi": DPI,
        "pixel_shapes": shapes, "page_rects": page_rects,
        "objects": {name: object_summary(path) for name, path in PATHS.items()},
        "roi_vs_source": {},
        "line_profiles": line_profile_metrics(arrays),
        "high_frequency_image": high_frequency_metrics(arrays),
        "registration_alignment": registration_alignment(arrays),
        "patches": patch_metrics(arrays),
        "layout_image_raw_stream_identical": None,
    }
    for roi_name, rect in ROIS.items():
        source = crop(arrays["source"], rect)
        result["roi_vs_source"][roi_name] = {
            name: metrics(source, crop(arrays[name], rect)) for name in ("product", "acrobat")}
    result["roi_vs_source_300dpi"] = secondary_roi_metrics(300)
    source_images = raw_image_hashes(PATHS["source"])
    layout_images = raw_image_hashes(OUT / "product_layout.pdf")
    result["layout_image_raw_stream_identical"] = bool(
        source_images and layout_images and
        source_images[0]["raw_sha256"] == layout_images[0]["raw_sha256"])
    for name, rect, zoom in (("text", (32, 70, 395, 120), 3),
                             ("fine_lines", (335, 250, 445, 340), 4),
                             ("image_detail", (40, 385, 190, 442), 3),
                             ("gray_color", (395, 375, 555, 560), 2),
                             ("registration", (25, 635, 75, 685), 5)):
        comparison_image(arrays, name, rect, zoom)
    with open(OUT / "metrics.json", "w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"pixel_shapes": shapes,
                      "roi_vs_source": result["roi_vs_source"],
                      "line_profiles": result["line_profiles"],
                      "high_frequency_image": result["high_frequency_image"],
                      "registration_alignment": result["registration_alignment"],
                      "layout_image_raw_stream_identical": result["layout_image_raw_stream_identical"]},
                     ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
