# tools 目录说明

开发与维护辅助脚本（不属于运行时程序）：

- `build_exe.py` — 使用 PyInstaller 构建单文件免安装 EXE，执行冻结自检并生成 SHA-256 清单
- `capture_final.py` — 从最终版真实窗口生成 README 主界面与 Acrobat 后端截图，不执行打印
- `capture_webapp_round3.py` — 第三轮 UI 的历史截图与预览回归工具
- `create_shortcut.py` — 创建/更新源码运行桌面快捷方式（写入 AUMID，名称含 CodeArts）
- `make_icons.py` — 重新生成 app_icon.ico（多尺寸）
- `measure_webapp_startup.py` — 测量 WebView 首屏启动时间
- `verify_real_drag.py` — 从真实资源管理器鼠标拖放 PDF 到应用
- `verify_window_geometry.py` — 隔离 APPDATA 下验证窗口移动、缩放与重启后的坐标恢复
- `version_info.txt` — EXE 的 Windows 版本资源
- `write_checksums.py` — 为发行目录生成相对路径 SHA-256 清单

文档资源在 `docs/`：`word_compare` 为 Word 转换质量对比实验，`print_quality` 为打印质量审计与 Acrobat 后端证据，`screenshots` 为历次 UI 过程截图和最终版 README 截图。
