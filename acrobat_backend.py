# -*- coding: utf-8 -*-
"""可选 Acrobat 原生打印后端。

通过 Acrobat 原生打印对话框提交页序已固定的阶段 PDF；不把 PyMuPDF 栅格
冒充 Acrobat 渲染。只有尚未点击“打印”的故障才允许调用方回退 GDI。
"""
import logging
import os
import shutil
import subprocess
import threading
import time
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

from core_utils import CancelledByUser, PrintError, PrintJobUnknownError
from pdf_layout import open_pdf
from printer_core import PrinterOptions, enum_job_ids, wait_for_print_job

_logger = logging.getLogger("pdf_duplex")
_ACROBAT_CANDIDATES = (
    r"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
    r"C:\Program Files (x86)\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
    r"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
    r"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
)


class AcrobatUnavailableError(PrintError):
    """尚未提交打印任务时的后端/界面故障，调用方可安全回退 GDI。"""


@dataclass
class AcrobatPrintOptions:
    scale_mode: str = "shrink"
    scale_percent: int = 100
    landscape: bool = False
    color_mode: str = "color"
    ink_saver: bool = False
    annots: bool = False


def find_acrobat() -> str:
    for candidate in _ACROBAT_CANDIDATES:
        if os.path.isfile(candidate):
            return candidate
    return ""


def backend_availability() -> Tuple[bool, str]:
    if not find_acrobat():
        return False, "未检测到 Adobe Acrobat / Reader"
    try:
        import pywinauto  # noqa: F401
    except ImportError:
        return False, "缺少 pywinauto，请安装 requirements.txt 中的依赖"
    return True, ""


def validate_options(options: AcrobatPrintOptions) -> None:
    if options.scale_mode == "paper":
        raise ValueError("Acrobat 后端不支持非等比 paper 拉伸，将使用 GDI 后端")
    if options.color_mode == "mono":
        raise ValueError("Acrobat 灰度打印不等同应用 mono 固定阈值，将使用 GDI 后端")


def options_from_layout(layout, printer_options: PrinterOptions, direct: bool = False) -> AcrobatPrintOptions:
    scale_mode = str(getattr(layout, "scale_mode", "shrink"))
    # 非直出时，自定义百分比已在 compose_layout_pdf 中执行；Acrobat 必须按实际大小输出。
    # 原 PDF 直出没有经过排版，custom 则直接交给 Acrobat 执行。
    acrobat_scale_mode = "actual" if scale_mode == "custom" and not direct else scale_mode
    return AcrobatPrintOptions(
        scale_mode=acrobat_scale_mode,
        scale_percent=(100 if scale_mode == "custom" and not direct
                       else int(getattr(layout, "scale_percent", 100))),
        landscape=bool(getattr(printer_options, "landscape", False)),
        color_mode=str(getattr(printer_options, "color_mode", "color")),
        ink_saver=bool(getattr(printer_options, "ink_saver", False)),
        annots=bool(getattr(layout, "annots", False)),
    )


def _basename(path: str) -> str:
    return os.path.basename(str(path)).casefold()


def _find_new_job(printer_name: str, previous_ids: Sequence[int], phase_pdf: str):
    import win32print

    handle = win32print.OpenPrinter(printer_name)
    try:
        jobs = win32print.EnumJobs(handle, 0, -1, 2) or []
    finally:
        win32print.ClosePrinter(handle)
    previous = {int(value) for value in previous_ids}
    expected = _basename(phase_pdf)
    matches = []
    for job in jobs:
        job_id = int(job.get("JobId") or job.get("JobID") or 0)
        document = str(job.get("pDocument") or "").casefold()
        if job_id > 0 and job_id not in previous and expected in document:
            matches.append((job_id, job))
    return matches


class AcrobatPrintSession:
    """一次 Acrobat 原生阶段提交；close 只清理本次实例和阶段 PDF。"""

    def __init__(
        self,
        printer_name: str,
        options: AcrobatPrintOptions,
        stop_event: threading.Event,
        pause_event: Optional[threading.Event] = None,
        on_job_start: Optional[Callable[[int], None]] = None,
        log: Optional[Callable[[str], None]] = None,
        output_path: str = "",
        executable_path: str = "",
    ):
        self.printer_name = printer_name
        self.options = options
        self.stop_event = stop_event
        self.pause_event = pause_event
        self.on_job_start = on_job_start
        self.log = log or (lambda _text: None)
        self.output_path = output_path
        self.executable_path = executable_path or find_acrobat()
        self.phase_pdf = ""
        self.process = None
        self.main_window = None
        self.submitted = False
        self.job_id = 0

    def _check_stop(self) -> None:
        if self.stop_event.is_set():
            raise CancelledByUser("用户取消。")
        while self.pause_event is not None and self.pause_event.is_set():
            if self.stop_event.is_set():
                raise CancelledByUser("用户取消。")
            time.sleep(0.2)

    def _prepare_phase_pdf(self, pdf_path: str, side_order: List[int], direct: bool = False) -> None:
        if not side_order:
            raise ValueError("没有需要打印的页面")
        import fitz

        folder = os.path.dirname(os.path.abspath(pdf_path))
        prefix = "acrobat_direct" if direct else "acrobat_phase"
        self.phase_pdf = os.path.join(folder, f"{prefix}_{uuid.uuid4().hex}.pdf")
        if direct:
            # 仅做字节复制以取得唯一队列文档名；不解析、不重排、不重写原 PDF。
            shutil.copyfile(pdf_path, self.phase_pdf)
            return
        src = open_pdf(pdf_path)
        out = fitz.open()
        try:
            for page_no in side_order:
                if page_no < 1 or page_no > src.page_count:
                    raise PrintError("Acrobat 阶段页码超出源 PDF 页数")
                out.insert_pdf(src, from_page=page_no - 1, to_page=page_no - 1)
            # 阶段页序已经包含所有复制份和单/双面顺序，禁止再自动补空白页。
            out.save(self.phase_pdf, garbage=3, deflate=True)
        except BaseException:
            if self.phase_pdf and os.path.isfile(self.phase_pdf):
                os.remove(self.phase_pdf)
            self.phase_pdf = ""
            raise
        finally:
            out.close()
            src.close()

    def _wait_document_window(self, pdf_path: str, timeout: float = 60.0) -> None:
        from pywinauto import Desktop

        basename = os.path.splitext(os.path.basename(pdf_path))[0]
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            self._check_stop()
            for window in Desktop(backend="uia").windows():
                title = window.window_text()
                if basename in title and "Acrobat" in title:
                    self.main_window = window
                    window.set_focus()
                    return
            if self.process is not None and self.process.poll() is not None:
                raise AcrobatUnavailableError("Acrobat 打开阶段 PDF 后提前退出")
            time.sleep(0.5)
        raise AcrobatUnavailableError("等待 Acrobat 打开阶段 PDF 超时")

    def _controls(self):
        return list(self.main_window.descendants())

    def _find(self, titles, control_type: str):
        if isinstance(titles, str):
            titles = (titles,)
        for control in self._controls():
            if control.element_info.control_type == control_type \
                    and control.window_text() in titles:
                return control
        raise AcrobatUnavailableError(
            f"Acrobat 打印界面缺少控件：{' / '.join(titles)}（{control_type}）")

    def _wait_print_dialog(self, timeout: float = 30.0):
        from pywinauto.keyboard import send_keys

        deadline = time.monotonic() + timeout
        send_keys("^p")
        while time.monotonic() < deadline:
            self._check_stop()
            for control in self._controls():
                if control.element_info.control_type == "Window" \
                        and control.window_text() in ("打印", "Print"):
                    return control
            time.sleep(0.5)
        raise AcrobatUnavailableError("未出现 Acrobat 原生打印对话框")

    @staticmethod
    def _select_combo(combo, value: str) -> None:
        try:
            combo.select(value)
        except Exception:
            combo.click()
            from pywinauto import Desktop
            for top in Desktop(backend="uia").windows():
                for control in [top] + top.descendants():
                    if control.element_info.control_type == "ListItem" \
                            and control.window_text() == value:
                        control.click()
                        return
            raise
        time.sleep(0.2)

    def _set_radio(self, titles) -> None:
        control = self._find(titles, "RadioButton")
        if not control.is_selected():
            control.click()

    def _set_checkbox(self, titles, checked: bool) -> None:
        control = self._find(titles, "CheckBox")
        if bool(control.get_toggle_state()) != bool(checked):
            control.click()

    def _configure_dialog(self) -> None:
        combos = [c for c in self._controls() if c.element_info.control_type == "ComboBox"]
        if len(combos) < 2:
            raise AcrobatUnavailableError("无法识别 Acrobat 打印机/注释下拉框")
        # 不依赖窗口最大化或固定屏幕坐标：原生对话框按打印机、奇偶页、注释排序。
        printer_combo = combos[0]
        self._select_combo(printer_combo, self.printer_name)
        time.sleep(0.5)
        actual_printer = str(getattr(printer_combo.iface_value, "CurrentValue", ""))
        if actual_printer != self.printer_name:
            raise AcrobatUnavailableError(
                f"Acrobat 未接受目标打印机：{actual_printer or self.printer_name}")

        self._set_radio("所有页面(A)")
        self._set_radio("大小(I)")
        scale_controls = {
            "shrink": "缩小过大的页面", "fit": "适合(F)",
            "actual": "实际大小", "custom": "自定义比例：",
        }
        self._set_radio(scale_controls[self.options.scale_mode])
        if self.options.scale_mode == "custom":
            percent = self._find("100", "Edit")
            percent.set_edit_text(str(int(self.options.scale_percent)))
        self._set_radio("横向" if self.options.landscape else "纵向")
        self._set_checkbox("以灰度（黑白色）打印(Y)", self.options.color_mode == "gray")
        self._set_checkbox("节省墨水/墨粉", self.options.ink_saver)
        # 支持的设备上显式关闭驱动双面；不支持时控件不存在，不影响单面输出。
        duplex = next((c for c in self._controls()
                       if c.element_info.control_type == "CheckBox"
                       and c.window_text() == "双面打印(B)"), None)
        if duplex is not None and duplex.get_toggle_state():
            duplex.click()
        self._set_checkbox("按照 PDF 页面大小选择纸张来源(Z)", False)
        comments_combo = combos[-1]
        self._select_combo(comments_combo, "文档和标记" if self.options.annots else "文档")

        # 明确关闭“作为图像打印”，否则又退化为整页栅格，违背后端目的。
        self._find("高级(D)", "Button").click()
        time.sleep(0.5)
        image_checkbox = None
        for control in self._controls():
            if control.element_info.control_type == "CheckBox" \
                    and "作为图像打印" in control.window_text():
                image_checkbox = control
                break
        if image_checkbox is None:
            raise AcrobatUnavailableError("无法核验 Acrobat‘作为图像打印’设置")
        if image_checkbox.get_toggle_state():
            image_checkbox.click()
        self._find(("确定", "OK"), "Button").click()
        time.sleep(0.3)

    def _handle_save_dialog(self, timeout: float = 120.0) -> None:
        from pywinauto import Desktop

        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            self._check_stop()
            for top in Desktop(backend="uia").windows():
                controls = [top] + top.descendants()
                matches = [w for w in controls
                           if w.element_info.control_type == "Window"
                           and w.window_text() in ("将打印输出另存为", "Save Print Output As")]
                if not matches:
                    continue
                if not self.output_path:
                    self.log("虚拟打印机需要您在 Acrobat 保存对话框中选择输出路径。")
                    return
                edit = next((c for c in controls
                             if c.element_info.control_type == "Edit"
                             and c.window_text() in ("文件名:", "File name:")), None)
                button = next((c for c in controls
                               if c.element_info.control_type == "Button"
                               and c.window_text() in ("保存(S)", "Save")), None)
                if edit is None or button is None:
                    raise PrintJobUnknownError("无法填写 Acrobat 虚拟打印输出路径")
                edit.set_edit_text(os.path.abspath(self.output_path))
                button.click()
                return
            time.sleep(0.5)
        if self.output_path:
            raise PrintJobUnknownError("等待 Acrobat 虚拟打印保存对话框超时")

    def _wait_job(self, previous_ids: Sequence[int], timeout: float = 120.0) -> int:
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            self._check_stop()
            matches = _find_new_job(self.printer_name, previous_ids, self.phase_pdf)
            if matches:
                self.job_id = matches[0][0]
                if self.on_job_start is not None:
                    self.on_job_start(self.job_id)
                return self.job_id
            time.sleep(0.5)
        raise PrintJobUnknownError(
            "Acrobat 已提交打印，但未能按唯一阶段文件名识别打印队列任务；"
            "请检查 Windows 队列和实际出纸，未确认前不会继续后续阶段。")

    def submit(self, pdf_path: str, side_order: List[int], direct: bool = False) -> int:
        available, reason = backend_availability()
        if not available:
            raise AcrobatUnavailableError(reason)
        validate_options(self.options)
        self._prepare_phase_pdf(pdf_path, side_order, direct=direct)
        if self.output_path:
            output = Path(self.output_path)
            output.parent.mkdir(parents=True, exist_ok=True)
            if output.exists():
                output.unlink()
        previous_ids = enum_job_ids(self.printer_name) or []
        try:
            self.process = subprocess.Popen(
                [self.executable_path, "/n", os.path.abspath(self.phase_pdf)])
            self._wait_document_window(self.phase_pdf)
            time.sleep(1.0)
            self._wait_print_dialog()
            self._configure_dialog()
            self._find("打印", "Button").click()
            self.submitted = True
            self._handle_save_dialog()
            return self._wait_job(previous_ids)
        except (CancelledByUser, PrintJobUnknownError):
            raise
        except AcrobatUnavailableError:
            if self.submitted:
                raise PrintJobUnknownError(
                    "Acrobat 点击打印后界面异常，无法确认任务状态；请检查实际出纸。")
            raise
        except Exception as exc:
            if self.submitted:
                raise PrintJobUnknownError(
                    f"Acrobat 点击打印后发生异常，无法确认任务状态：{exc}") from exc
            raise AcrobatUnavailableError(f"Acrobat 原生打印初始化失败：{exc}") from exc

    def close(self) -> None:
        if self.main_window is not None:
            try:
                self.main_window.close()
            except Exception:
                pass
            self.main_window = None
        if self.phase_pdf:
            try:
                os.remove(self.phase_pdf)
            except OSError:
                pass
            self.phase_pdf = ""


def wait_for_acrobat_job(
    session: AcrobatPrintSession,
    wait_mode: str = "queue",
    delay: float = 15.0,
    log: Optional[Callable[[str], None]] = None,
) -> bool:
    """复用现有队列状态机；固定延时也允许取消，不自动推断出纸。"""
    if wait_mode == "delay":
        end = time.monotonic() + max(0.0, float(delay))
        while time.monotonic() < end:
            session._check_stop()
            time.sleep(min(0.2, end - time.monotonic()))
        return True
    return wait_for_print_job(
        session.printer_name, session.job_id, session.stop_event,
        log=log, pause_event=session.pause_event)
