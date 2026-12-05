# Acrobat 原生打印后端：实现与验证报告

日期：2026-11-30

## 1. 目标与结论

针对 P1007 实纸反馈的“字体边缘和 PNG 图片仍与 Acrobat 不同”，新增可选 `acrobat` 打印后端，保留默认 `gdi` 后端。

当前验证结论：

- 应用桥接的 Acrobat 后端与 Acrobat 手动原生打印，在同一 PDF、同一 `Microsoft Print to PDF` 队列、同一 A4 和相同页面设置下，600 DPI 分析达到：
  - **SSIM = 1.0**；
  - **RGB MAE = 0**；
  - **`|Δ| > 32/255` 像素比例 = 0**。
- 两边均保留 **503 个矢量路径**，不是将整页再次栅格化后伪装成 Acrobat 输出。
- 用户已打开的 Acrobat 文档在后端结束后仍保留，实例隔离通过。
- 以上是当前 Windows/Acrobat/虚拟驱动证据；**没有向 P1007 提交实体任务，不能提前宣称实纸差异已消除**。

## 2. 为什么新增后端

GDI 路径即使已修复 RGB→BGR 并匹配 600 DPI，仍是：

```text
PDF → MuPDF 字体/图像栅格化 → 整页 DIB → P1007 驱动/半色调
```

Acrobat 原生路径则可将字体轮廓、矢量路径和图片对象交给 Acrobat 及其打印链路处理。即使最终设备 DPI 相同，字体 hinting、边缘覆盖率、图片插值和驱动半色调仍可能不同。继续只调 GDI 的 DPI，无法保证与 Acrobat 一致。

## 3. 接口核验与选择

- `AVDoc.PrintPagesSilent`：官方接口只能使用默认打印机，不符合指定 P1007 队列的要求。
- Acrobat JavaScript `PrintParams`：本机 OLE 方法返回“尚未实现”，不作为生产依赖。
- `Acrobat.exe /t`：本机探测未形成可控队列任务，且无法可靠传递缩放设置，不采用。
- 最终实现：**Acrobat 原生打印对话框 + UI Automation**。显式设置目标打印机、页面缩放、方向、批注、灰度、省墨，并关闭“作为图像打印”。

## 4. 实现结构

### 4.1 新增/修改

| 文件 | 作用 |
|---|---|
| `acrobat_backend.py` | Acrobat 实例、原生打印对话框、阶段 PDF、队列识别、会话清理 |
| `webapp/bridge.py` | 后端选择、预检、阶段分发、提交前 GDI 回退、现有状态机复用 |
| `webapp/static/app.js` | 高级设置“打印后端”；标明质量/DPI 仅用于 GDI |
| `settings_store.py` | `print_backend=gdi/acrobat` 持久化与非法值回退 |
| `requirements.txt` | 新增 `pywinauto==0.6.9` |
| `tests/test_acrobat_backend.py` | 页序、缩放、回退、队列匹配、配置和清理回归 |

### 4.2 原 PDF 直出优先

为消除“Acrobat 已调用，但输入仍被应用排版/重组”的差异，以下简单任务优先走原文件直出：

- 单文件、单面、单份、全部页；
- 无逆序、无保留排版输出要求；
- `nup=1`，非小册子；
- 不跳空白，页边距与裁切均为 0。

此路径不调用 `compose_layout_pdf`，只用 `shutil.copyfile` 创建字节完全相同的唯一命名副本供队列匹配，不解析或重写原 PDF。日志明确显示“Acrobat 原 PDF 直出”。其他任务继续使用阶段排版流程。

直出提交前失败时，先补做排版再进入 GDI；提交后异常仍禁止自动重打。

### 4.3 阶段流程

```text
现有排版 PDF + side_order
  → 严格按顺序生成唯一 acrobat_phase_<uuid>.pdf（不补页）
  → 新 Acrobat 实例 /n
  → 原生打印对话框设置参数
  → 点击“打印”
  → 按唯一阶段文件名匹配新队列任务
  → 复用 wait_for_print_job 状态机
  → 关闭本次 Acrobat 实例并删除阶段 PDF
```

`build_range_pdf()` 会在奇数页后补空白页，因此没有复用于阶段固化；新实现严格保留 `side_order` 的页数、顺序和重复页。

### 4.3 缩放与二次缩小防护

- Acrobat 负责最终物理可打印区缩放，应用排版阶段不再提前按同一物理区域缩小。
- `custom` 百分比只在应用排版执行一次；Acrobat 端使用“实际大小”，防止百分比重复应用。
- `shrink` / `fit` 由 Acrobat 执行最终适配。
- `paper` 非等比拉伸没有可靠等价项，回退 GDI。

### 4.4 回退安全线

- Acrobat 不存在、依赖缺失、`mono`/`paper` 不等价、打印对话框无法初始化：**尚未提交，允许回退 GDI**。
- 已点击“打印”后无法识别队列、界面异常、状态未知：**绝不自动换 GDI 重打**，进入现有“打印状态待确认”流程。
- `mono` 固定 128 阈值与 Acrobat 灰度打印不是同一语义，回退 GDI。

## 5. 使用方法

1. 确认安装 Adobe Acrobat / Reader 和项目 `requirements.txt` 依赖。
2. 打开“高级设置 → 打印质量 → 打印后端”。
3. 选择 **Acrobat 原生（矢量优先）**。
4. 保持彩色或灰度、所需批注、纸张和缩放设置，开始打印。
5. 打印期间不要操作 Acrobat 对话框；虚拟打印机的保存路径对话框仍需用户选择路径。

说明：

- 默认仍是 **内置 GDI**。
- “质量（GDI）”和“DPI（GDI）”不改变 Acrobat 原生渲染 DPI；Acrobat 使用自身渲染与高级设置。
- 后端会显式关闭 Acrobat“作为图像打印”，否则无法达到保留矢量边缘的目标。
- 当前控件适配中文 Acrobat 25.1 界面；其他语言或不同界面可能回退 GDI。

## 6. 验证证据

### 6.1 自动回归

- 完整测试：**347 passed**。
- `node --check webapp/static/app.js`：通过。
- `py_compile`：通过。
- 专项覆盖：
  - custom 不重复缩放；
  - mono/paper 回退；
  - 页序 `[3,1,3]` 原样保留且不补页；
  - 新队列任务唯一文件名匹配；
  - 不可用后端在提交前回退；
  - 提交后未知状态禁止 GDI 重打；
  - 配置默认值和高级控件接线。

### 6.2 真实 Acrobat 提交

- 独立 `AcrobatPrintSession`：成功识别任务 #19 并完成。
- 应用桥接 `_print_phase_acrobat`：任务 #20 完成，输出 `bridge_acrobat_print.pdf`。
- `/n` 实例隔离：任务 #21 完成后，预先打开的用户文档窗口仍存在。
- 手动 Acrobat 与桥接 Acrobat 的对象结构：
  - 均 1 页；
  - 均 503 个矢量路径；
  - 均 31 个图片对象。
- 600 DPI 像素比较：
  - 图像尺寸均 4961×7016；
  - RGB MAE = 0；
  - diff > 32 比例 = 0；
  - SSIM = 1.0。

产物位于 `docs/print_quality/out/`。

### 6.3 原文件直出对照

- 运行日志出现 **“Acrobat 原 PDF 直出”**，队列任务 `#26` 正常完成。
- 直出副本与原 PDF 文件字节完全一致；该路径未调用 `compose_layout_pdf`。
- 桥接直出与 Acrobat 手动原生输出在 600 DPI 下 **SSIM=1.0、RGB MAE=0、差异像素=0**，两者均保留 503 个矢量路径。
- 新增测试覆盖简单任务直出、原始字节不变、提交前补排版回退；多页、奇数页、逆序范围和逐页份数仍走阶段流程。

### 6.4 冻结构建

- 最终发行构建入口为 `tools/build_exe.py`，产物为单文件 `dist/PDFDuplexPrint.exe`，不再使用 `.bat` 或 onedir 目录。
- 2026-12-05 实际构建通过：冻结自检 `build/frozen-self-check.txt` 为 `ok=True`，并确认 `pywinauto`、`comtypes`、WebView2 静态资源与图标完整；EXE 版本资源为 1.3.0。
- 直接双击单文件 EXE 的真实窗口验证通过，标题为“PDF 批量双面打印工具”且正常响应；完整回归 **347 passed**，真实窗口自检 **87/87 通过**，未执行真实打印。
- 项目于 2026-12-05 在 v1.3.0 终结：数字落盘的一致性证据不等同于实纸质量已达到目标，终结原因与证据边界见 README。

## 7. P1007 实纸验收建议

1. 高级设置选择 Acrobat 原生后端和 P1007，普通彩色、关闭省墨、与手动 Acrobat 相同缩放。
2. 使用同一 `quality_sample.pdf`，先单面单份；不要同时比较 GDI 和 Acrobat 两份不同排版文件。
3. 记录应用日志中的后端、阶段文件名和队列任务 ID，确认没有发生提交前 GDI 回退。
4. 与手动 Acrobat 原生打印件盲测：5/6 pt 字体边缘、细线、PNG 高频纹理、灰阶和色彩。
5. 如出现差异，先区分：
   - 应用已回退 GDI；
   - Acrobat 缩放/纸张设置不同；
   - P1007 驱动的半色调/质量设置不同；
   - 实体走纸或扫描差异。
6. 手动双面需分别验收正面与反面页序、重复份数、奇数页、N-up 和取消后的队列状态；不能只凭单面样本推断全流程。

## 8. 限制

- 依赖本机 Acrobat 和 `pywinauto`，不是无外部阅读器方案；GDI 仍是默认和回退路径。
- UI Automation 需要交互式 Windows 桌面，不适用于 Windows 服务、锁屏或无用户会话环境。
- 原生对话框和虚拟打印保存对话框由 Acrobat/Windows 提供，无法完全替代为应用内弹窗。
- 当前只完成数字落盘及单页端到端验证，P1007 实纸和多页手动双面仍需用户现场验收。
