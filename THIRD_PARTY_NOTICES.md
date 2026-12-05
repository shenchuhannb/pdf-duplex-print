# 第三方组件与许可证说明

本项目分发时需同时保留各组件许可证。以下信息来自 `requirements.txt`、`requirements-build.txt` 和当前包元数据，不替代组件随附的完整 LICENSE 文本。

| 组件 | 版本 | 许可证/注意事项 |
|---|---|---|
| PyMuPDF | 1.28.0 | GNU AGPL v3 或 Artifex 商业许可，双许可 |
| pywin32 | 311 | PSF |
| Pillow | 12.0.0 | MIT-CMU |
| pywebview | 6.2.1 | BSD-3-Clause |
| bottle | 0.13.4 | MIT |
| pywinauto | 0.6.9 | BSD-3-Clause |
| comtypes | 随 pywinauto 安装 | MIT |
| PyInstaller | 6.22.3 | GPLv2-or-later，含允许分发冻结程序的 bootloader 例外 |

对应源码、依赖锁定版本和构建脚本均保留在 GitHub 仓库及 v1.3.0 标签中。组件的完整许可证文本也可在各自发行包和上游仓库中查阅。

## 发布前必须确认

PyMuPDF 的许可证选择取决于项目本身的发布方式。若按 AGPL 分发，需要履行对应源码和许可证义务；若项目不按 AGPL 分发，需要取得 Artifex 商业许可。当前仓库没有足够信息替维护者作出选择。

## 完整性

`tools/build_exe.py` 会在单文件 EXE 冻结自检通过后生成 `dist/SHA256SUMS.txt`。代码签名证书不包含在仓库中；最终 EXE 未做 Authenticode 签名。SHA-256 仅用于核对文件完整性，不代表发布者身份签名。
