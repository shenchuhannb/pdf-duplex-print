# -*- coding: utf-8 -*-
"""Acrobat 原生后端的选项、页序、回退和清理回归。"""
import os
import threading
import types
from pathlib import Path

import fitz
import pytest

import acrobat_backend
import settings_store
import webapp.bridge as bridge_module
from acrobat_backend import (
    AcrobatPrintOptions, AcrobatPrintSession, AcrobatUnavailableError,
    options_from_layout, validate_options,
)
from core_utils import PrintJobUnknownError
from pdf_layout import LayoutOptions
from printer_core import PrinterOptions


def test_custom_scale_is_applied_only_in_layout():
    layout = LayoutOptions(scale_mode="custom", scale_percent=137)
    options = options_from_layout(layout, PrinterOptions(landscape=True))
    assert options.scale_mode == "actual"
    assert options.scale_percent == 100
    assert options.landscape is True


@pytest.mark.parametrize("field,value", [("scale_mode", "paper"), ("color_mode", "mono")])
def test_non_equivalent_modes_are_rejected(field, value):
    options = AcrobatPrintOptions(**{field: value})
    with pytest.raises(ValueError):
        validate_options(options)


def test_phase_pdf_preserves_order_duplicates_and_is_cleaned(tmp_path):
    source = tmp_path / "source.pdf"
    doc = fitz.open()
    for page_no in range(1, 5):
        doc.new_page().insert_text((72, 72), f"PAGE-{page_no}")
    doc.save(source)
    doc.close()
    session = AcrobatPrintSession(
        "SIMULATED", AcrobatPrintOptions(), threading.Event())
    session._prepare_phase_pdf(str(source), [3, 1, 3])
    phase = session.phase_pdf
    assert os.path.basename(phase).startswith("acrobat_phase_")
    with fitz.open(phase) as generated:
        assert [page.get_text().strip() for page in generated] == [
            "PAGE-3", "PAGE-1", "PAGE-3"]
    session.close()
    assert not os.path.exists(phase)


def test_new_job_matches_only_new_unique_phase_document(monkeypatch):
    jobs = [
        {"JobId": 1, "pDocument": "acrobat_phase_old.pdf"},
        {"JobId": 2, "pDocument": "other.pdf"},
        {"JobId": 3, "pDocument": "acrobat_phase_unique.pdf"},
    ]
    fake = types.SimpleNamespace(
        OpenPrinter=lambda _name: object(),
        EnumJobs=lambda *_args: jobs,
        ClosePrinter=lambda _handle: None,
    )
    monkeypatch.setitem(__import__("sys").modules, "win32print", fake)
    matches = acrobat_backend._find_new_job(
        "SIMULATED", [1], r"D:\temp\acrobat_phase_unique.pdf")
    assert matches == [(3, jobs[2])]


def test_submit_unavailable_fails_before_creating_phase_pdf(tmp_path, monkeypatch):
    source = tmp_path / "source.pdf"
    source.write_bytes(b"not-needed")
    monkeypatch.setattr(acrobat_backend, "backend_availability", lambda: (False, "missing"))
    session = AcrobatPrintSession(
        "SIMULATED", AcrobatPrintOptions(), threading.Event())
    with pytest.raises(AcrobatUnavailableError, match="missing"):
        session.submit(str(source), [1])
    assert not session.phase_pdf


def _snapshot():
    return {
        "printer": "SIMULATED",
        "print_backend": "acrobat",
        "layout": LayoutOptions(printable_insets_pt=(10, 10, 10, 10)),
        "printer_options": PrinterOptions(),
        "wait_mode": "queue",
        "delay": 0,
    }


def test_prepare_backend_success_leaves_physical_scaling_to_acrobat(monkeypatch):
    monkeypatch.setattr(bridge_module, "backend_availability", lambda: (True, ""))
    app = bridge_module.AppBridge()
    app._log = lambda *_args: None
    snapshot = _snapshot()
    app._prepare_print_backend(snapshot)
    assert snapshot["print_backend"] == "acrobat"
    assert snapshot["layout"].printable_insets_pt is None


def test_prepare_backend_unavailable_falls_back_before_submit(monkeypatch):
    monkeypatch.setattr(bridge_module, "backend_availability", lambda: (False, "missing"))
    app = bridge_module.AppBridge()
    app._log = lambda *_args: None
    snapshot = _snapshot()
    app._prepare_print_backend(snapshot)
    assert snapshot["print_backend"] == "gdi"
    assert snapshot["layout"].printable_insets_pt is not None


def test_presubmit_failure_falls_back_once_without_resubmitting_acrobat(monkeypatch):
    app = bridge_module.AppBridge()
    app._post = lambda *_args: None
    app._log = lambda *_args: None
    calls = []
    fake = types.SimpleNamespace(
        submit=lambda *_args, **_kwargs: (_ for _ in ()).throw(AcrobatUnavailableError("UI missing")),
        close=lambda: calls.append("close"),
        submitted=False,
    )
    monkeypatch.setattr(bridge_module, "AcrobatPrintSession", lambda *_args, **_kwargs: fake)
    monkeypatch.setattr(app, "_print_phase_gdi", lambda *args: calls.append("gdi"))
    snapshot = _snapshot()
    app._print_phase_acrobat("unused.pdf", [1], "job", snapshot, "测试")
    assert calls == ["close", "gdi"]
    assert snapshot["print_backend"] == "gdi"


def test_postsubmit_unknown_never_falls_back_to_gdi(monkeypatch):
    app = bridge_module.AppBridge()
    app._post = lambda *_args: None
    app._log = lambda *_args: None
    calls = []
    fake = types.SimpleNamespace(
        submit=lambda *_args, **_kwargs: (_ for _ in ()).throw(PrintJobUnknownError("unknown")),
        close=lambda: calls.append("close"),
        submitted=True,
    )
    monkeypatch.setattr(bridge_module, "AcrobatPrintSession", lambda *_args, **_kwargs: fake)
    monkeypatch.setattr(app, "_print_phase_gdi", lambda *args: calls.append("gdi"))
    with pytest.raises(PrintJobUnknownError):
        app._print_phase_acrobat("unused.pdf", [1], "job", _snapshot(), "测试")
    assert calls == []


def test_settings_backend_defaults_and_invalid_value():
    assert settings_store.default_settings()["print_backend"] == "gdi"
    assert settings_store._sanitize({"print_backend": "acrobat"})["print_backend"] == "acrobat"
    assert settings_store._sanitize({"print_backend": "invalid"})["print_backend"] == "gdi"


def test_direct_custom_scale_is_left_to_acrobat():
    layout = LayoutOptions(scale_mode="custom", scale_percent=137)
    options = options_from_layout(layout, PrinterOptions(), direct=True)
    assert options.scale_mode == "custom"
    assert options.scale_percent == 137


def _simple_direct_snapshot():
    snapshot = _snapshot()
    snapshot.update({
        "copies": 1, "manual_duplex": False, "reverse": False,
        "keep_output": False, "print_flow": "batch_all",
        "jobs": [{"iid": "1", "name": "source.pdf", "path": "source.pdf",
                  "pages": 3, "abs_pages": [1, 2, 3], "copies": 1}],
    })
    snapshot["layout"].manual_duplex = False
    return snapshot


def test_direct_source_only_for_semantically_equivalent_simple_job():
    app = bridge_module.AppBridge()
    snapshot = _simple_direct_snapshot()
    assert app._direct_acrobat_source(snapshot) == "source.pdf"
    snapshot["jobs"][0]["abs_pages"] = [1, 3]
    assert app._direct_acrobat_source(snapshot) == ""
    snapshot = _simple_direct_snapshot()
    snapshot["layout"].nup = 2
    assert app._direct_acrobat_source(snapshot) == ""


def test_direct_worker_never_composes_or_rewrites_source(monkeypatch):
    app = bridge_module.AppBridge()
    app._post = lambda *_args: None
    app._log = lambda *_args: None
    calls = []
    monkeypatch.setattr(bridge_module, "compose_layout_pdf",
                        lambda *_args: calls.append("compose"))
    monkeypatch.setattr(app, "_print_phase_acrobat", lambda *args, **kwargs:
                        calls.append(kwargs.get("direct_pdf_path")))
    snapshot = _simple_direct_snapshot()
    app._worker_main(snapshot)
    assert calls == ["source.pdf"]
    assert app._last_prepared[0]["sides"] == 3


def test_direct_copy_is_byte_identical_and_uses_unique_name(tmp_path):
    source = tmp_path / "source.pdf"
    payload = b"%PDF-1.7\n%raw-content-without-parser\x00\x01"
    source.write_bytes(payload)
    session = AcrobatPrintSession(
        "SIMULATED", AcrobatPrintOptions(), threading.Event())
    session._prepare_phase_pdf(str(source), [1], direct=True)
    phase = session.phase_pdf
    assert os.path.basename(phase).startswith("acrobat_direct_")
    assert Path(phase).read_bytes() == payload
    session.close()
    assert not os.path.exists(phase)


def test_direct_presubmit_failure_composes_before_gdi(tmp_path, monkeypatch):
    source = tmp_path / "direct.pdf"
    doc = fitz.open()
    doc.new_page().insert_text((72, 72), "DIRECT-FALLBACK")
    doc.save(source)
    doc.close()
    app = bridge_module.AppBridge()
    app._post = lambda *_args: None
    app._log = lambda *_args: None
    fake = types.SimpleNamespace(
        submit=lambda *_args, **_kwargs: (_ for _ in ()).throw(AcrobatUnavailableError("no UI")),
        close=lambda: None, submitted=False)
    monkeypatch.setattr(bridge_module, "AcrobatPrintSession", lambda *_args, **_kwargs: fake)
    monkeypatch.setattr(bridge_module, "get_printable_insets_pt", lambda _printer: None)
    calls = []

    def fake_gdi(pdf_path, *_args):
        with fitz.open(pdf_path) as generated:
            calls.append(generated[0].get_text().strip())

    monkeypatch.setattr(app, "_print_phase_gdi", fake_gdi)
    snapshot = _snapshot()
    snapshot["layout"].manual_duplex = False
    app._print_phase_acrobat(
        "unused.pdf", [1], "job", snapshot, "测试", direct_pdf_path=str(source))
    assert calls == ["DIRECT-FALLBACK"]


def test_advanced_backend_control_is_wired():
    source = Path(__file__).resolve().parents[1] / "webapp" / "static" / "app.js"
    text = source.read_text(encoding="utf-8")
    assert 'sel("print_backend", schemes.print_backends' in text
    assert '"color_mode", "print_backend", "print_quality"' in text
