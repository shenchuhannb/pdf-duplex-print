# -*- coding: utf-8 -*-
"""打印设置的本地记忆（JSON）。

保存位置：%APPDATA%\\PDFDuplexPrint\\settings.json
关闭窗口、开始打印、添加文件时自动保存；启动时恢复；“恢复默认”可重置。
"""

import json
import logging
import math
import os
import tempfile
import time
from contextlib import contextmanager
from typing import Any, Dict

from core_utils import SettingsError

APP_DATA_FOLDER = "PDFDuplexPrint"
SETTINGS_FILENAME = "settings.json"
# 打印流程三选一：单一枚举，避免“整批翻面 + 每文件暂停”这类互相矛盾的组合。
PRINT_FLOW_CHOICES = ("batch_all", "batch_take", "per_file")
DEFAULT_PRINT_FLOW = "batch_all"

DEFAULT_SETTINGS: Dict[str, Any] = {
    # 打印机
    "printer": "",
    # 打印范围
    "range_mode": "all",          # all/current/custom/odd/even/recent
    "range_text": "1-5,8,10-12",
    "last_range": "",
    "per_file": False,            # 逐文件单独设置范围与份数
    # 份数 / 分页
    "copies": 1,
    "collate": "collate",         # collate（整份连续）/ uncollated（逐页重复）
    # 打印方式：首次启动默认为“手动双面”（本工具核心能力）。
    # 只有“恢复 Acrobat 等效默认”会切回单面（Acrobat 基线本身是单面输出）。
    "manual_duplex": True,        # True = 手动双面（默认）；False = 单面
    # 打印流程：batch_all=整批翻面·打完全部再取纸（默认）；
    # batch_take=整批翻面·逐文件取纸；per_file=逐文件翻面·逐文件取纸
    "print_flow": DEFAULT_PRINT_FLOW,
    "copy_exec_on": False,        # 份数>1 时按份逐份执行（每份各翻一次）
    # 图像与质量
    "print_backend": "gdi",       # gdi / acrobat（Acrobat 原生界面后端）
    "color_mode": "color",        # color/gray/mono
    "ink_saver": False,
    "print_quality": "normal",    # draft/normal/high
    "dpi": 300,
    # Acrobat 的“Comments and Forms”默认是 Document（不含批注），这里保持一致
    "annots": False,
    # 缩放与版式
    "scale_mode": "shrink",       # shrink（Acrobat 默认“收缩到可打印区”）/ fit / actual / custom / paper
    "scale_percent": 100,
    "nup": 1,
    "nup_border": False,
    "page_order": "row",          # row/column
    "booklet": False,
    # 纸张与方向
    "paper_name": "A4",
    "paper_width_mm": 210.0,
    "paper_height_mm": 297.0,
    "source_name": "自动选择",
    "orientation": "auto",        # auto/portrait/landscape
    # 默认保持源内容阅读方向；仅用户显式开启时才旋转适配 N-up/小册子槽位。
    "auto_rotate": False,
    # 一次性迁移标记：旧配置没有该版本时，废弃历史上的 auto_rotate=True 默认值。
    "auto_rotate_choice_version": 1,
    # 边距与裁切（毫米）
    # 默认 0：与 Acrobat“直接打印”一致——只在驱动返回的可打印区域内按需收缩，
    # 不额外加白边。需要装订留白时在“高级设置”里自行加大。
    "margin_left_mm": 0.0,
    "margin_top_mm": 0.0,
    "margin_right_mm": 0.0,
    "margin_bottom_mm": 0.0,
    "crop_left_mm": 0.0,
    "crop_top_mm": 0.0,
    "crop_right_mm": 0.0,
    "crop_bottom_mm": 0.0,
    # 页面处理
    "reverse": False,
    "skip_blank": False,
    # 打印完成判断
    "wait_mode": "queue",         # queue/delay
    "delay_seconds": 15.0,
    # 输出
    "auto_open": False,
    "keep_output": False,
    "output_dir": "",
    # 其他
    "recent_files": [],
    "recent_ranges": [],
    "ui_style": "A",              # 仅保留 A 浅色专业风（B/C 定义保留但不再暴露）
    # 窗口几何："WxH+X+Y"，启动时会校验是否仍在可见工作区内，否则居中
    "window_geometry": "",
    "preview_view": "single",     # single（单页）/ spread（双页并排）
}

# 数值型字段的允许范围（防止损坏的配置文件导致异常）
_NUMERIC_LIMITS = {
    "copies": (1, 99),
    "dpi": (72, 1200),
    "scale_percent": (10, 500),
    "nup": (1, 16),
    "paper_width_mm": (10.0, 2000.0),
    "paper_height_mm": (10.0, 2000.0),
    "margin_left_mm": (0.0, 100.0),
    "margin_top_mm": (0.0, 100.0),
    "margin_right_mm": (0.0, 100.0),
    "margin_bottom_mm": (0.0, 100.0),
    "crop_left_mm": (0.0, 100.0),
    "crop_top_mm": (0.0, 100.0),
    "crop_right_mm": (0.0, 100.0),
    "crop_bottom_mm": (0.0, 100.0),
    "delay_seconds": (0.0, 600.0),
}


_ENUM_CHOICES = {
    "range_mode": {"all", "current", "custom", "odd", "even", "recent"},
    "collate": {"collate", "uncollated"},
    "color_mode": {"color", "gray", "mono"},
    "print_backend": {"gdi", "acrobat"},
    "print_quality": {"draft", "normal", "high"},
    "scale_mode": {"shrink", "fit", "actual", "custom", "paper"},
    "page_order": {"row", "column"},
    "orientation": {"auto", "portrait", "landscape"},
    "wait_mode": {"queue", "delay"},
    "preview_view": {"single", "spread"},
    "ui_style": {"A"},
    "nup": {1, 2, 4, 6, 8, 9, 16},
}
_logger = logging.getLogger("pdf_duplex")


def _parse_bool(value: Any, default: bool) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)) and value in (0, 1):
        return bool(value)
    if isinstance(value, str):
        normalized = value.strip().lower()
        if normalized in {"true", "1", "yes", "on"}:
            return True
        if normalized in {"false", "0", "no", "off", ""}:
            return False
    return default


def _quarantine_corrupt(target: str) -> str:
    backup = f"{target}.corrupt-{int(time.time() * 1000)}"
    try:
        os.replace(target, backup)
        return backup
    except OSError:
        return ""


def settings_path() -> str:
    """返回配置文件路径（优先 APPDATA，失败时退回临时目录）。"""
    base = os.environ.get("APPDATA") or tempfile.gettempdir()
    return os.path.join(base, APP_DATA_FOLDER, SETTINGS_FILENAME)


def default_settings() -> Dict[str, Any]:
    """返回默认设置的深拷贝（避免调用方修改全局常量）。"""
    return json.loads(json.dumps(DEFAULT_SETTINGS))


def acrobat_defaults() -> Dict[str, Any]:
    """与 Adobe Acrobat / Reader “直接点打印、不做任何修改”等效的基线。

    核对来源（Adobe 官方帮助）：
      * 页面缩放默认 = Shrink To Printable Area（收缩到可打印区，只缩不放）；
      * “自动旋转并居中”默认开启；
      * “Comments and Forms”默认 = Document（不打印批注/表单/戳记）；
      * “Choose paper source by PDF page size”默认关闭 → 使用打印机默认纸张；
      * 份数 1、自动分页（整份连续）、彩色、标准质量。
      * 边距 0mm：Acrobat 不额外加白边，只在驱动返回的可打印区域内按需收缩。
    与本工具核心差异：本工具首次启动默认手动双面；Acrobat 基线相当于
    单面，所以“恢复 Acrobat 等效默认”会把输出方式切回单面。
    """
    data = default_settings()
    data.update({
        "range_mode": "all",
        "copies": 1,
        "collate": "collate",
        "manual_duplex": False,
        "print_flow": DEFAULT_PRINT_FLOW,
        "copy_exec_on": False,
        "color_mode": "color",
        "ink_saver": False,
        "print_quality": "normal",
        "annots": False,
        "scale_mode": "shrink",
        "scale_percent": 100,
        "nup": 1,
        "booklet": False,
        "nup_border": False,
        "page_order": "row",
        "paper_name": "A4",
        "source_name": "自动选择",
        "orientation": "auto",
        # 保留 Acrobat“自动旋转并居中”的等效语义；应用自身默认仍为 False。
        "auto_rotate": True,
        "reverse": False,
        "skip_blank": False,
        "per_file": False,
        "wait_mode": "queue",
        "auto_open": False,
        "keep_output": False,
    })
    return data


def migrate_print_flow(data: Dict[str, Any]) -> str:
    """把旧配置的 batch_mode/exec_mode + per_file_pause 映射为单一 print_flow。

    映射规则（旧键缺省时按旧版行为处理）：
      * exec_mode/batch_mode == "by_file"            -> per_file
      * exec_mode/batch_mode == "batch" + pause=true -> batch_take
      * exec_mode/batch_mode == "batch" + pause=false-> batch_all
      * 无旧键或值未知                                -> batch_all
    新键 print_flow 合法时优先使用新键，保证老文件读起来不崩。
    """
    if not isinstance(data, dict):
        return DEFAULT_PRINT_FLOW
    flow = str(data.get("print_flow") or "")
    if flow in PRINT_FLOW_CHOICES:
        return flow
    legacy = data.get("exec_mode", data.get("batch_mode"))
    legacy = str(legacy or "")
    if legacy == "by_file":
        return "per_file"
    if legacy == "batch":
        # 旧版 _print_batch_backs 在缺省 per_file_pause 时按 True 处理
        paused = _parse_bool(data.get("per_file_pause", True), True)
        return "batch_take" if paused else "batch_all"
    return DEFAULT_PRINT_FLOW


def _sanitize(data: Dict[str, Any]) -> Dict[str, Any]:
    """把读取到的配置夹到合法范围，未知字段忽略。"""
    result = default_settings()
    if not isinstance(data, dict):
        return result
    # 先做流程枚举迁移，避免旧 settings.json 里的 exec_mode/per_file_pause
    # 因为新键不存在而被静默丢弃。
    result["print_flow"] = migrate_print_flow(data)
    for key in list(result.keys()):
        if key not in data:
            continue
        value = data[key]
        default = result[key]
        if isinstance(default, bool):
            result[key] = _parse_bool(value, default)
        elif isinstance(default, (int, float)):
            try:
                number = float(value)
            except (TypeError, ValueError, OverflowError):
                continue
            if not math.isfinite(number):
                continue
            low, high = _NUMERIC_LIMITS.get(key, (None, None))
            if low is not None:
                number = min(max(number, low), high)
            result[key] = int(number) if isinstance(default, int) else number
            if key in _ENUM_CHOICES and result[key] not in _ENUM_CHOICES[key]:
                result[key] = default
        elif isinstance(default, str):
            text = str(value)
            if key in _ENUM_CHOICES and text not in _ENUM_CHOICES[key]:
                continue
            result[key] = text
        elif isinstance(default, list):
            if isinstance(value, list):
                # 与 add_recent 的 limit 保持一致，避免读入比写出更宽松
                result[key] = [str(item) for item in value][:10]
    # 非法 print_flow 字符串在通用循环里会被原样保留，这里再校正一次枚举。
    result["print_flow"] = migrate_print_flow(data)
    # v1 之前的配置把 auto_rotate=True 当作默认值。只迁移这一次；版本号写入后，
    # 用户显式开启或关闭都按保存值恢复，不能在每次加载时重复覆盖。
    try:
        auto_rotate_choice_version = float(data.get("auto_rotate_choice_version", 0))
    except (TypeError, ValueError, OverflowError):
        auto_rotate_choice_version = 0
    if (not math.isfinite(auto_rotate_choice_version)
            or auto_rotate_choice_version < 1):
        result["auto_rotate"] = False
        result["auto_rotate_choice_version"] = 1
    return result


def load_settings(path: str = "") -> Dict[str, Any]:
    """读取配置；损坏文件隔离备份后安全回退默认值。"""
    target = path or settings_path()
    try:
        with open(target, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        if not isinstance(data, dict):
            raise ValueError("配置根节点不是对象")
        return _sanitize(data)
    except FileNotFoundError:
        return default_settings()
    except OSError as exc:
        _logger.warning("读取设置失败，使用默认设置：%s", exc)
        return default_settings()
    except (ValueError, TypeError, OverflowError) as exc:
        backup = _quarantine_corrupt(target)
        _logger.warning("设置文件损坏，已回退默认值：%s；备份=%s", exc, backup or " unavailable")
        return default_settings()


@contextmanager
def _settings_write_lock(folder: str):
    if os.name != "nt":
        yield
        return
    import msvcrt

    path = os.path.join(folder, ".settings.write.lock")
    handle = open(path, "a+b")
    try:
        handle.seek(0, os.SEEK_END)
        if handle.tell() == 0:
            handle.write(b"\0")
            handle.flush()
        handle.seek(0)
        for attempt in range(50):
            try:
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                if attempt == 49:
                    raise SettingsError("另一个实例正在保存设置，请稍后重试。")
                time.sleep(0.05)
        yield
    finally:
        try:
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        except OSError:
            pass
        handle.close()


def save_settings(data: Dict[str, Any], path: str = "", base: Dict[str, Any] = None) -> str:
    """加锁保存配置；提供 base 时只合并本实例相对基线修改的字段。"""
    target = path or settings_path()
    folder = os.path.dirname(target) or "."
    try:
        os.makedirs(folder, exist_ok=True)
        with _settings_write_lock(folder):
            if base is not None and os.path.isfile(target):
                latest = load_settings(target)
                changes = {key: value for key, value in data.items()
                           if value != base.get(key)}
                latest.update(changes)
                data = latest
            fd, temp_path = tempfile.mkstemp(prefix="settings_", suffix=".json",
                                             dir=folder)
            try:
                with os.fdopen(fd, "w", encoding="utf-8") as handle:
                    json.dump(_sanitize(data), handle, ensure_ascii=False, indent=2,
                              allow_nan=False)
                    handle.flush()
                    os.fsync(handle.fileno())
                os.replace(temp_path, target)
            finally:
                if os.path.exists(temp_path):
                    try:
                        os.remove(temp_path)
                    except OSError:
                        pass
        return target
    except (OSError, TypeError, ValueError, OverflowError) as exc:
        raise SettingsError(f"无法保存设置：{target}\n{exc}") from exc


def add_recent(items: list, value: str, limit: int = 10) -> list:
    """把 value 放到最近列表首位并去重、截断。"""
    value = str(value or "").strip()
    if not value:
        return list(items)[:limit]
    result = [item for item in items if item != value]
    result.insert(0, value)
    return result[:limit]
