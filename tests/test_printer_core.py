# -*- coding: utf-8 -*-
"""printer_core 纯函数回归：DEVMODE 字段、页序校验、任务状态解析、缩放几何。"""

import threading
import types

import pytest

win32print = pytest.importorskip("win32print", reason="需要 pywin32")

import printer_core
from core_utils import PrintError
from printer_core import (
    PrinterOptions, _fit_rect, _job_status_flags, _paper_dest_rect, devmode_field_updates,
    validate_side_order,
)

DMDUP_SIMPLEX = 1
DMNUP_ONEUP = 2


class TestDevmodeUpdates:
    """★ 安全线：任何选项组合都必须强制单面、单份、一页一版。"""

    def test_duplex_simplex_copies_one_nup_one(self):
        for quality in ("draft", "normal", "high"):
            updates = devmode_field_updates(PrinterOptions(print_quality=quality))
            assert updates["dmDuplex"] == DMDUP_SIMPLEX
            assert updates["dmCopies"] == 1
            assert updates["dmDisplayFlags"] == DMNUP_ONEUP

    def test_paper_code(self):
        assert devmode_field_updates(PrinterOptions(paper_name="A4"))["dmPaperSize"] == 9
        assert devmode_field_updates(PrinterOptions(paper_name="Letter"))["dmPaperSize"] == 1

    def test_custom_paper_dimensions(self):
        updates = devmode_field_updates(
            PrinterOptions(paper_name="自定义", paper_width_mm=100.0, paper_height_mm=200.0))
        # 0.1 毫米单位
        assert updates["dmPaperWidth"] == 1000
        assert updates["dmPaperLength"] == 2000

    def test_quality_mapping(self):
        assert devmode_field_updates(PrinterOptions(print_quality="draft"))["dmPrintQuality"] == -1
        assert devmode_field_updates(PrinterOptions(print_quality="high"))["dmPrintQuality"] == -4
        # normal 不覆盖驱动默认
        assert "dmPrintQuality" not in devmode_field_updates(PrinterOptions(print_quality="normal"))

    def test_color_mapping(self):
        assert devmode_field_updates(PrinterOptions(color_mode="mono"))["dmColor"] == 2
        assert devmode_field_updates(PrinterOptions(color_mode="gray"))["dmColor"] == 1


class TestDevmodeValidation:
    def test_color_and_quality_fallback_are_logged_and_allowed(self, monkeypatch):
        messages = []
        recorder = types.SimpleNamespace(
            warning=lambda message, *args: messages.append(message % args))
        monkeypatch.setattr(printer_core, "_logger", recorder)
        printer_core._validate_devmode_fields(
            types.SimpleNamespace(dmColor=2, dmPrintQuality=600),
            {"dmColor": 1, "dmPrintQuality": -4})
        assert any("驱动回退 dmColor" in message for message in messages)
        assert any("驱动回退 dmPrintQuality" in message for message in messages)
        assert any("requested=-4 actual=600" in message for message in messages)

    @pytest.mark.parametrize("field", ["dmDuplex", "dmCopies", "dmNup", "dmPaperSize"])
    def test_other_critical_field_mismatch_still_fails(self, field):
        actual = types.SimpleNamespace(**{field: 999})
        with pytest.raises(PrintError, match=field):
            printer_core._validate_devmode_fields(actual, {field: 1})


class TestEffectiveRenderDpi:
    def test_normal_and_draft_respect_requested_dpi(self):
        for quality in ("draft", "normal"):
            options = PrinterOptions(dpi=300, print_quality=quality)
            assert printer_core._effective_render_dpi(options, 600, 600) == 300

    def test_high_matches_device_without_lowering_explicit_higher_dpi(self):
        assert printer_core._effective_render_dpi(
            PrinterOptions(dpi=300, print_quality="high"), 600, 300) == 600
        assert printer_core._effective_render_dpi(
            PrinterOptions(dpi=1200, print_quality="high"), 600, 600) == 1200

    def test_pixel_cap_warning_uses_actual_wan_unit(self, monkeypatch):
        fitz = pytest.importorskip("fitz")
        messages = []
        recorder = types.SimpleNamespace(
            warning=lambda message, *args: messages.append(message % args))
        monkeypatch.setattr(printer_core, "_logger", recorder)
        sentinel = object()
        page = types.SimpleNamespace(
            rect=fitz.Rect(0, 0, 595.276, 841.89),
            get_pixmap=lambda **_kwargs: sentinel)
        assert printer_core._render_page(page, 1200) is sentinel
        assert len(messages) == 1
        assert "6000 万" in messages[0]
        assert "60 万" not in messages[0].replace("6000 万", "")


class TestPrintOnceEffectiveDpi:
    @pytest.mark.parametrize("quality,expected", [("normal", 72), ("high", 300)])
    def test_print_once_uses_effective_device_dpi(self, monkeypatch, quality, expected):
        fitz = pytest.importorskip("fitz")
        import ctypes

        caps = {8: 300, 10: 300, 110: 300, 111: 300,
                112: 0, 113: 0, 88: 300, 90: 300}
        monkeypatch.setattr(printer_core, "_create_printer_dc",
                            lambda name, options: (12345, None))
        gdi = printer_core._gdi32
        monkeypatch.setattr(gdi, "GetDeviceCaps", lambda hdc, i: caps.get(i, 0))
        monkeypatch.setattr(gdi, "SetMapMode", lambda hdc, mode: 1)
        monkeypatch.setattr(gdi, "SetStretchBltMode", lambda hdc, mode: 1)
        monkeypatch.setattr(gdi, "SetBrushOrgEx", lambda hdc, x, y, pt: 1)
        monkeypatch.setattr(gdi, "StartDocW", lambda hdc, info: 7)
        monkeypatch.setattr(gdi, "StartPage", lambda hdc: 1)
        monkeypatch.setattr(gdi, "EndPage", lambda hdc: 1)
        monkeypatch.setattr(gdi, "EndDoc", lambda hdc: 1)
        monkeypatch.setattr(gdi, "DeleteDC", lambda hdc: None)
        dimensions = []
        messages = []
        recorder = types.SimpleNamespace(
            info=lambda message, *args: messages.append(message % args),
            warning=lambda message, *args: messages.append(message % args))
        monkeypatch.setattr(printer_core, "_logger", recorder)

        def fake_stretch(hdc, x, y, w, h, sx, sy, sw, sh, bits, bmi, usage, rop):
            header = ctypes.cast(
                bmi, ctypes.POINTER(printer_core._BITMAPINFOHEADER)).contents
            dimensions.append((header.biWidth, abs(header.biHeight)))
            return h

        monkeypatch.setattr(gdi, "StretchDIBits", fake_stretch)
        doc = fitz.open()
        doc.new_page(width=72, height=72)  # 1 英寸见方，便于断言实际 DPI。
        printer = printer_core.GdiPrinter(
            "SIMULATED", PrinterOptions(dpi=72, print_quality=quality))
        printer._print_once(doc, [1], "dpi-test", threading.Event())
        doc.close()
        assert dimensions == [(expected, expected)]
        text = "\n".join(messages)
        assert f"effective_dpi={expected}" in text
        assert "首页实际渲染" in text


class TestValidateSideOrder:
    def test_valid(self):
        validate_side_order([1, 2, 3], 3)

    def test_out_of_range_rejected_before_submit(self):
        with pytest.raises(PrintError):
            validate_side_order([1, 5], 3)
        with pytest.raises(PrintError):
            validate_side_order([0, 1], 3)

    def test_empty_rejected(self):
        with pytest.raises(PrintError):
            validate_side_order([], 3)
        with pytest.raises(PrintError):
            validate_side_order([1], 0)


class TestJobStatusFlags:
    def test_int_status_passthrough(self):
        status = win32print.JOB_STATUS_PRINTING | win32print.JOB_STATUS_OFFLINE
        assert _job_status_flags({"Status": status}) == status

    def test_text_word_match(self):
        flags = _job_status_flags({"Status": None, "pStatus": "Error, Printing"})
        assert flags & win32print.JOB_STATUS_ERROR
        assert flags & win32print.JOB_STATUS_PRINTING

    def test_substring_no_false_positive(self):
        """厂商自定义文本包含 error 子串但不是一个词时，不能误判为任务错误。"""
        flags = _job_status_flags({"Status": None, "pStatus": "terrorlevel warning"})
        assert not (flags & win32print.JOB_STATUS_ERROR)


class TestPrepareDib:
    def test_rgb_is_converted_to_bgr_with_dword_padding(self):
        import ctypes

        # 3 px/行：RGB 紧密行 9 字节，源和 DIB 都补齐到 12 字节。
        # 源 padding 故意非零，确保它不会被误当成像素或复制到目标。
        source = types.SimpleNamespace(
            width=3, height=2, stride=12,
            samples=bytes([
                255, 0, 0,  0, 255, 0,  0, 0, 255,  9, 8, 7,
                0, 255, 255,  255, 0, 255,  255, 255, 0,  6, 5, 4,
            ]))
        pointer, stride, keep = printer_core._prepare_dib(source)
        actual = ctypes.string_at(pointer, stride * 2)
        assert stride == 12
        assert actual == bytes([
            0, 0, 255,  0, 255, 0,  255, 0, 0,  0, 0, 0,
            255, 255, 0,  255, 0, 255,  0, 255, 255,  0, 0, 0,
        ])
        assert keep  # 调用方必须继续持有底层字节与转换图像。


class TestFitRect:
    def test_contain_and_center(self):
        x, y, w, h = _fit_rect(100, 200, 1000, 1000)
        assert (w, h) == (500, 1000) and x == 250 and y == 0

    def test_no_upscale_distortion(self):
        x, y, w, h = _fit_rect(100, 100, 400, 200)
        assert abs(w / h - 1.0) < 0.01


class TestPaperDestRect:
    """整纸位图必须映射到物理纸张，而不是再次适配可打印区（防二次缩小）。"""

    # HP LaserJet P1007 实测 caps（600dpi，A4）
    P1007 = dict(printable_w=4736, printable_h=6824,
                 phys_w=4961, phys_h=7016, off_x=94, off_y=94)

    def test_p1007_maps_full_physical_paper(self):
        # A4@300dpi 位图 2481x3508
        x, y, w, h = _paper_dest_rect(2481, 3508, **self.P1007)
        assert w == 4961
        assert abs(h - 7016) <= 2
        assert x == -94                      # 纸的左上角在可打印区原点之外
        assert -96 <= y <= -92
        # 可打印区原点(0,0)对应纸上的 (94,94)，内容不会再被二次缩放
        assert x + 94 == 0

    def test_zero_offset_virtual_printer_full_page(self):
        # Microsoft Print to PDF：无不可打印边，整纸即整页
        x, y, w, h = _paper_dest_rect(
            2481, 3508, printable_w=4961, printable_h=7016,
            phys_w=4961, phys_h=7016, off_x=0, off_y=0)
        assert x == 0 and abs(y) <= 2 and w == 4961
        assert abs(h - 7016) <= 2

    def test_fallback_when_physical_caps_missing(self):
        args = dict(printable_w=1000, printable_h=1000,
                    phys_w=0, phys_h=0, off_x=0, off_y=0)
        assert _paper_dest_rect(100, 200, **args) == _fit_rect(100, 200, 1000, 1000)

    def test_fallback_when_caps_inconsistent(self):
        # 可打印区 + 偏移超出物理纸：驱动数据不可信，退回旧行为
        args = dict(printable_w=4736, printable_h=6824,
                    phys_w=4000, phys_h=6000, off_x=94, off_y=94)
        assert _paper_dest_rect(2481, 3508, **args) == _fit_rect(
            2481, 3508, 4736, 6824)

    def test_no_second_shrink(self):
        """整纸恰好覆盖整物理纸：GDI 不再引入第二次“适配可打印区”缩放。

        旧链路在 P1007 上会把排版好的 95.5% 再缩成约 91.1%。
        """
        x, y, w, h = _paper_dest_rect(2481, 3508, **self.P1007)
        assert abs(w - 4961) <= 1 and abs(h - 7016) <= 2
        old = _fit_rect(2481, 3508, 4736, 6824)   # 旧行为：再适配可打印区
        assert old[2] < w * 0.97


class TestPrintOncePaperMapping:
    """端到端（假 GDI）：_print_once 必须把整纸画到物理纸坐标，而非可打印区。"""

    def test_p1007_dest_uses_negative_offset(self, monkeypatch):
        fitz = pytest.importorskip("fitz")
        import ctypes

        caps = {8: 4736, 10: 6824, 110: 4961, 111: 7016, 112: 94, 113: 94}
        calls = []
        monkeypatch.setattr(printer_core, "_create_printer_dc",
                            lambda name, options: (12345, None))
        gdi = printer_core._gdi32
        monkeypatch.setattr(gdi, "GetDeviceCaps", lambda hdc, i: caps.get(i, 0))
        monkeypatch.setattr(gdi, "SetMapMode", lambda hdc, mode: 1)
        monkeypatch.setattr(gdi, "SetStretchBltMode", lambda hdc, mode: 1)
        monkeypatch.setattr(gdi, "SetBrushOrgEx", lambda hdc, x, y, pt: 1)
        monkeypatch.setattr(gdi, "StartDocW", lambda hdc, info: 7)
        monkeypatch.setattr(gdi, "StartPage", lambda hdc: 1)
        monkeypatch.setattr(gdi, "EndPage", lambda hdc: 1)
        monkeypatch.setattr(gdi, "EndDoc", lambda hdc: 1)
        monkeypatch.setattr(gdi, "DeleteDC", lambda hdc: None)

        def fake_stretch(hdc, x, y, w, h, sx, sy, sw, sh, bits, bmi, usage, rop):
            header = ctypes.cast(
                bmi, ctypes.POINTER(printer_core._BITMAPINFOHEADER)).contents
            calls.append((x, y, w, h, abs(header.biWidth), abs(header.biHeight)))
            return h
        monkeypatch.setattr(gdi, "StretchDIBits", fake_stretch)

        doc = fitz.open()
        doc.new_page(width=595.28, height=841.89)   # A4
        printer = printer_core.GdiPrinter("HP LaserJet P1007", PrinterOptions(dpi=72))
        printer._print_once(doc, [1], "mapping-test", threading.Event())
        doc.close()

        assert len(calls) == 1
        x, y, w, h, src_w, src_h = calls[0]
        assert (x, y, w, h) == _paper_dest_rect(
            src_w, src_h, 4736, 6824, 4961, 7016, 94, 94)
        # 与旧行为的本质区别：负偏移 + 绘制宽度超过可打印区（覆盖整张纸）
        assert x < 0 and y < 0
        assert w > 4736 and h > 6824


class TestOfflineDetectionUnion:
    """★ 安全线：脱机判定必须取属性位与状态位的并集。

    HP P1007 等 host-based USB 驱动在设备关机/断连时往往只置
    PRINTER_ATTRIBUTE_WORK_OFFLINE 属性位，Status 位不更新；
    只信状态位会把脱机设备放行，任务堆积后楔死驱动会话。
    """

    def _fake_printer(self, monkeypatch, status=0, attributes=0):
        fake = types.SimpleNamespace(**{
            name: getattr(win32print, name)
            for name in dir(win32print) if name.isupper()
        })
        fake.OpenPrinter = lambda name: object()
        fake.ClosePrinter = lambda handle: None
        fake.GetPrinter = lambda handle, level: {
            "Status": status, "Attributes": attributes, "cJobs": 0,
        }
        monkeypatch.setattr(printer_core, "win32print", fake)
        monkeypatch.setattr(printer_core, "get_default_printer", lambda: "")

    def test_work_offline_attribute_marks_offline(self, monkeypatch):
        self._fake_printer(
            monkeypatch, status=0,
            attributes=win32print.PRINTER_ATTRIBUTE_WORK_OFFLINE)
        assert printer_core.get_printer_status("P1007")["offline"] is True

    def test_status_bit_marks_offline(self, monkeypatch):
        self._fake_printer(
            monkeypatch, status=win32print.PRINTER_STATUS_OFFLINE, attributes=0)
        assert printer_core.get_printer_status("P1007")["offline"] is True

    def test_ready_printer_not_offline(self, monkeypatch):
        self._fake_printer(monkeypatch, status=0, attributes=0)
        assert printer_core.get_printer_status("P1007")["offline"] is False


class TestValidatePrinterConnection:
    """驱动探测必须有超时兜底：host-based 驱动的阻塞调用不可中断。"""

    def _stub_ready(self, monkeypatch):
        monkeypatch.setattr(printer_core, "check_printer_ready", lambda name: None)

    def test_timeout_raises_readable_error(self, monkeypatch):
        self._stub_ready(monkeypatch)
        hang = threading.Event()
        monkeypatch.setattr(
            printer_core, "_create_printer_dc",
            lambda name, options: hang.wait(30))
        try:
            with pytest.raises(PrintError, match="超时"):
                printer_core.validate_printer_connection(
                    "P1007", PrinterOptions(), timeout=0.3)
        finally:
            hang.set()  # 释放探测线程，避免悬挂到测试进程退出

    def test_driver_error_wrapped(self, monkeypatch):
        self._stub_ready(monkeypatch)

        def boom(name, options):
            raise RuntimeError("driver broken")

        monkeypatch.setattr(printer_core, "_create_printer_dc", boom)
        with pytest.raises(PrintError, match="无法初始化打印机驱动"):
            printer_core.validate_printer_connection(
                "P1007", PrinterOptions(), timeout=5.0)

    def test_success_path(self, monkeypatch):
        self._stub_ready(monkeypatch)
        monkeypatch.setattr(
            printer_core, "_create_printer_dc",
            lambda name, options: (12345, None))
        fake_gdi = types.SimpleNamespace(
            GetDeviceCaps=lambda hdc, index: 100,
            DeleteDC=lambda hdc: None,
        )
        monkeypatch.setattr(printer_core, "_gdi32", fake_gdi)
        printer_core.validate_printer_connection(
            "P1007", PrinterOptions(), timeout=5.0)


class TestValidatePrecheckTimeout:
    """队列预检（OpenPrinter/GetPrinter 同为 spooler RPC）也必须在超时保护内。"""

    def test_hanging_precheck_times_out(self, monkeypatch):
        hang = threading.Event()
        monkeypatch.setattr(
            printer_core, "check_printer_ready", lambda name: hang.wait(30))
        try:
            with pytest.raises(PrintError, match="超时"):
                printer_core.validate_printer_connection(
                    "P1007", PrinterOptions(), timeout=0.3)
        finally:
            hang.set()

    def test_offline_precheck_keeps_exception_type(self, monkeypatch):
        from core_utils import PrinterOfflineError

        def offline(name):
            raise PrinterOfflineError("离线")

        monkeypatch.setattr(printer_core, "check_printer_ready", offline)
        with pytest.raises(PrinterOfflineError):
            printer_core.validate_printer_connection(
                "P1007", PrinterOptions(), timeout=5.0)


class TestWaitNeverObserved:
    """任务从未在队列中观察到：首次观察及时→报错；被 OpenPrinter 重试推迟→按完成兜底。"""

    def _fake_queue(self, monkeypatch, open_fail_times=0):
        state = {"opens": 0}

        def open_printer(name):
            state["opens"] += 1
            if state["opens"] <= open_fail_times:
                raise OSError("spooler busy")
            return object()

        def get_job(handle, job_id, level):
            raise OSError("job not found")

        fake = types.SimpleNamespace(**{
            name: getattr(win32print, name)
            for name in dir(win32print) if name.isupper()
        })
        fake.OpenPrinter = open_printer
        fake.ClosePrinter = lambda handle: None
        fake.GetPrinter = lambda handle, level: {
            "Status": 0, "Attributes": 0, "cJobs": 0,
        }
        fake.GetJob = get_job
        fake.SetJob = lambda *a: None
        monkeypatch.setattr(printer_core, "win32print", fake)
        monkeypatch.setattr(printer_core, "JOB_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(printer_core, "RETRY_BACKOFF_SECONDS", 0.01)
        monkeypatch.setattr(printer_core, "PRINTER_STATUS_POLL_INTERVAL", 0.01)

    def test_prompt_observation_missing_raises(self, monkeypatch):
        self._fake_queue(monkeypatch)
        with pytest.raises(PrintError, match="未能在队列中观察到"):
            printer_core.wait_for_print_job(
                "P1007", 42, threading.Event())

    def test_delayed_observation_requires_user_confirmation(self, monkeypatch):
        self._fake_queue(monkeypatch, open_fail_times=1)
        with pytest.raises(printer_core.PrintJobUnknownError):
            printer_core.wait_for_print_job("P1007", 42, threading.Event())


class TestWaitJobDisappearedAfterObservation:
    """任务已观察到后 GetJob 连续失败：用 EnumJobs 判定任务是否已离开队列。

    HP P1007 实测：任务打印完成后 GetJob 可能持续报 winerror 87（无效句柄），
    但任务已从队列消失。旧实现一律抛 PrintJobUnknownError，导致每个正/反面
    阶段都弹“打印状态确认”。
    """

    def _install_fake(self, monkeypatch, enum_jobs, enum_jobs_broken=False):
        """安装假队列：GetJob 先成功返回一次任务，之后连续报无效句柄。"""
        state = {"reads": 0, "status": 0, "attributes": 0}
        fake = types.SimpleNamespace(**{
            name: getattr(win32print, name)
            for name in dir(win32print) if name.isupper()
        })

        def get_job(handle, job_id, level):
            state["reads"] += 1
            if state["reads"] == 1:
                return {"JobId": job_id,
                        "Status": win32print.JOB_STATUS_PRINTING,
                        "PagesPrinted": 0, "TotalPages": 4}
            raise OSError(0, "The handle is invalid.", None, 87)

        def list_jobs(handle, first_job, count, level):
            if enum_jobs_broken:
                raise OSError(0, "The handle is invalid.", None, 87)
            return [{"JobId": job} for job in enum_jobs]

        fake.OpenPrinter = lambda name: object()
        fake.ClosePrinter = lambda handle: None
        fake.GetPrinter = lambda handle, level: {
            "Status": state["status"], "Attributes": state["attributes"],
            "cJobs": len(enum_jobs)}
        fake.GetJob = get_job
        fake.EnumJobs = list_jobs
        fake.SetJob = lambda *args: None
        monkeypatch.setattr(printer_core, "win32print", fake)
        monkeypatch.setattr(printer_core, "JOB_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(printer_core, "RETRY_BACKOFF_SECONDS", 0.01)
        monkeypatch.setattr(printer_core, "PRINTER_STATUS_POLL_INTERVAL", 0.01)
        return state

    def test_job_gone_is_treated_as_complete_and_logged(self, monkeypatch):
        self._install_fake(monkeypatch, enum_jobs=[])
        logs = []
        assert printer_core.wait_for_print_job(
            "HP LaserJet P1007", 42, threading.Event(), log=logs.append) is True
        assert any("任务 #42 已从队列消失" in line for line in logs)
        assert any("按完成处理" in line for line in logs)

    def test_job_still_in_queue_keeps_unknown(self, monkeypatch):
        self._install_fake(monkeypatch, enum_jobs=[42])
        with pytest.raises(printer_core.PrintJobUnknownError):
            printer_core.wait_for_print_job(
                "HP LaserJet P1007", 42, threading.Event())

    def test_enum_jobs_unavailable_keeps_unknown(self, monkeypatch):
        self._install_fake(monkeypatch, enum_jobs=[], enum_jobs_broken=True)
        with pytest.raises(printer_core.PrintJobUnknownError):
            printer_core.wait_for_print_job(
                "HP LaserJet P1007", 42, threading.Event())

    def test_paper_out_waiting_status_does_not_block_completion(self, monkeypatch):
        """HP P1007 实测：任务出队后 status 仍为 8208（WAITING|PAPER_OUT）。

        这两个位是驱动粘滞状态，不能作为失败依据；应返回 True，且日志只出现
        一次“按完成处理”，并说明缺纸/等待中导致驱动未回传页数。
        """
        state = self._install_fake(monkeypatch, enum_jobs=[])
        state["status"] = 8208   # PRINTER_STATUS_WAITING | PRINTER_STATUS_PAPER_OUT
        state["attributes"] = 0
        logs = []
        assert printer_core.wait_for_print_job(
            "HP LaserJet P1007", 42, threading.Event(), log=logs.append) is True
        text = "\n".join(logs)
        assert "已从队列消失" in text
        assert "缺纸" in text or "等待中" in text
        assert text.count("按完成处理") == 1

    def test_printer_error_after_disappearance_still_raises(self, monkeypatch):
        """真故障位（ERROR）即便任务已出队也必须报错，不能返回 True。"""
        state = self._install_fake(monkeypatch, enum_jobs=[])
        state["status"] = win32print.PRINTER_STATUS_ERROR
        state["attributes"] = 0
        logs = []
        with pytest.raises(PrintError, match="错误"):
            printer_core.wait_for_print_job(
                "HP LaserJet P1007", 42, threading.Event(), log=logs.append)
        assert not any("按完成处理" in line for line in logs)

    def test_offline_printer_still_raises(self, monkeypatch):
        state = self._install_fake(monkeypatch, enum_jobs=[])
        # 关闭循环内的周期状态检查，强制走到“任务消失”分支再做状态判断。
        monkeypatch.setattr(printer_core, "PRINTER_STATUS_POLL_INTERVAL", 1e9)
        state["status"] = win32print.PRINTER_STATUS_OFFLINE
        from core_utils import PrinterOfflineError
        with pytest.raises(PrinterOfflineError):
            printer_core.wait_for_print_job(
                "HP LaserJet P1007", 42, threading.Event())
