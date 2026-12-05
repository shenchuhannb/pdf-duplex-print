# 打印质量整改与复测报告

日期：2026-11-30

修复前基线：`REPORT.md`
修复范围：DIB 通道顺序、高质量模式设备 DPI、`dmColor/dmPrintQuality` 回退、分辨率/降级日志及回归测试。

## 1. 结论

本次选定问题已在代码中修复，并通过同一 PDF、同一 `Microsoft Print to PDF` 队列的修复后实测：

- **RGB/BGR 通道错误已消除**：红、蓝、青、黄均恢复正确方向。
- **高质量模式已匹配本机 600 DPI 打印 DC**：界面请求值仍为 300 DPI，实际渲染自动提升至 600 DPI，位图由 2481×3508 提升为 4961×7016。
- **未进行 `dmColor` 兼容注入的打印已成功**：当前虚拟队列的 `dmColor`、`dmPrintQuality` 回退会留下警告，不再阻断任务；纸张、方向、单面、份数等关键字段仍严格校验。
- **高频图片与极细线恢复到接近源页**：最细线对调制由 108 恢复为 255；0.10 pt 线中心灰度由 162 恢复为 61，源页为 59。
- **完整回归：330 passed**。
- 仍没有实体出纸，结论只覆盖数字落盘及当前虚拟驱动。

## 2. 代码修改

### 2.1 DIB RGB→BGR

位置：`printer_core.py:434` 附近，`_prepare_dib()`。

原机制：

```text
PyMuPDF RGB samples → 原样 DIB → GDI 按 BGR 解读 → R/B 互换
```

修复后：

```text
PyMuPDF RGB samples → Pillow raw BGR 重排 → DWORD 行对齐 → StretchDIBits
```

通道重排集中在公共 DIB 边界，由 Pillow C 层完成，避免 Python 逐像素循环；源 stride 和目标 padding 均保留正确语义。Pillow 缺失时给出明确 `PrintError`，不会退回错误通道输出。

回归：`tests/test_printer_core.py:181` 起，使用非对称 RGB 像素、非零源 padding 和两行图像验证实际内存字节。

### 2.2 高质量模式匹配设备 DPI

位置：`printer_core.py:1018`，`_effective_render_dpi()`；调用点位于 `GdiPrinter._print_once()`。

策略：

- `draft` / `normal`：尊重用户 DPI，不突然增加所有任务的渲染与 spool 开销；
- `high`：`max(用户 DPI, LOGPIXELSX, LOGPIXELSY, 72)`；
- 仍受 `MAX_RENDER_PIXELS` 安全上限约束，不能把请求 DPI 当作实际 DPI。

本机实测：请求 300 + 高质量 + 600 DPI DC → 有效渲染 600 DPI，位图 4961×7016，与 DC 像素尺寸一致，不再先 300 后放大到 600。

新增日志：

- 请求 DPI、有效 DPI、设备 X/Y DPI、纸张 DC 尺寸：`printer_core.py:1264` 附近；
- 首页实际位图尺寸和实际 X/Y DPI：`printer_core.py:1284` 附近；
- 物理纸张/偏移异常时记录可打印区回退及二次缩小风险；
- 60 MP 降采样警告由错误的“60 万”修正为“6000 万”。

### 2.3 DEVMODE 回退兼容

位置：`printer_core.py:1076`，`_validate_devmode_fields()`。

实际驱动回读：

- `dmColor`：请求 `1`，回读 `2`；
- 高质量 `dmPrintQuality`：请求 `DMRES_HIGH=-4`，回读 `600`。

处理原则：

- 颜色模式已在应用栅格中生成；高质量模式的有效 DPI 也由应用直接确定，因此这两个字段作为驱动提示回退时，可以保留驱动实际值继续打印；
- 每次回退记录请求值和实际值，不伪装成驱动已接受；
- `dmDuplex`、`dmCopies`、`dmNup`、纸张、方向、纸盒等影响页序/几何的字段仍严格失败。

## 3. 修复前后同驱动对照

复测设置：同一 `quality_sample.pdf`、A4、1 份、`shrink`、彩色、关闭省墨、批注=文档；本软件高质量模式，Acrobat 原生“缩小过大的页面”，均未启用 Acrobat“作为图像打印”。

| 指标 | 修复前 | 修复后 | Acrobat 原生 |
|---|---:|---:|---:|
| 本软件严格预检 | `dmColor` 失败 | 通过，无兼容注入 | 不适用 |
| 本软件有效渲染 DPI | 300 | 600 | 原生矢量/图片链路 |
| 本软件整页位图 | 2481×3508 | 4961×7016 | 不适用 |
| 文字 ROI SSIM（对源页） | 0.972730 | 0.995456 | 0.988119 |
| 图片 ROI SSIM（对源页） | 0.879125 | 0.987781 | 0.943752 |
| 色彩 ROI RGB MAE | 81.5040 | 0.9933 | 0.6552 |
| 4 px 图片线对 10%–90% 调制 | 108 | 255 | 254 |
| 0.10 pt 线中心灰度 | 162 | 61 | 0 |
| 0.10 pt 线半高宽 | 3 px | 2 px | 5 px |
| 本软件落盘文件大小 | 414,699 B | 1,247,272 B | 367,098 B |

解释边界：

- 修复后 SSIM 只用于本样本的前后回归，不据此宣称本软件在所有渲染器/文档上“优于 Acrobat”；源页和本软件都使用 PyMuPDF，存在同渲染器亲和性。
- 更可靠的绝对证据是：六色块恢复、位图与 DC 同为 600 DPI、高频调制恢复、细线剖面接近源页。
- Acrobat 仍保留 503 个矢量路径；本软件仍是整页栅格输出，两者对象模型不同。
- 高质量 600 DPI 文件更大、内存与 spool 开销更高，这是保留更多细节的预期代价。
- Acrobat 的 0.10 pt 线仍表现为加粗加深；本软件修复后更接近源页的灰度和宽度。

## 4. 验证

- `python -m pytest tests -q`：**330 passed**。
- 生产代码、测试及三个对照脚本 `py_compile`：通过。
- 本软件高质量真实虚拟打印：通过，`strict_default_precheck.ok=true`，`devmode_compatibility_injection=false`。
- Acrobat 原生 UI 打印完整复跑：通过。
- 修复后证据断言：通过，覆盖有效 DPI、整页位图、红/蓝通道、高频调制、0.10 pt 细线。
- 完整指标：`out/metrics.json`；运行环境：`out/product_run.json`；最新放大图：`out/compare_*.png`。

修复后代码 SHA-256：

- `printer_core.py`：`02e7f3aa3bdd19078fc8747896b2ce404b726899143ced16f9224e724820b1d7`
- `tests/test_printer_core.py`：`b88d7255758a774e3207147183cb1a6d14bc3e40b7b08fbce196f85854d21977`

## 5. 当前复现命令

```powershell
# 本软件：普通模式默认尊重用户 DPI；这里显式验证高质量设备匹配。
$env:PRODUCT_PRINT_QUALITY='high'
$env:PRODUCT_DPI='300'
python docs\print_quality\scripts\make_and_print_product.py
Remove-Item Env:PRODUCT_PRINT_QUALITY
Remove-Item Env:PRODUCT_DPI

# Acrobat 原生打印，同一源文件和虚拟队列。
$env:ACROBAT_SUBMIT='1'
python docs\print_quality\scripts\acrobat_native_print.py
Remove-Item Env:ACROBAT_SUBMIT

# 统一分析。
python docs\print_quality\scripts\analyze.py
```

## 6. 剩余限制

1. 普通/草稿模式仍按用户 DPI 渲染；若用户在 600 DPI 设备上保持普通 300 DPI，仍会发生重采样，这是当前明确保留的性能策略。
2. 60 MP 上限仍可能降低大页面或超高请求 DPI 的实际输出；必须查看实际 DPI 日志。
3. 未验证实体 HP 设备的半色调、碳粉、纸张、机械重影和实际几何；修复不能替代实纸验收。
4. 未覆盖其他 PCL/PostScript 驱动、CMYK/ICC、复杂透明度、自然照片和多字体矩阵。
5. `dmPrintQuality` 回退意味着驱动的高级质量策略未必执行；虽然应用已控制渲染 DPI，实体机仍需检查驱动半色调和质量设置。
