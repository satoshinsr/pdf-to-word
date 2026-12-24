"""Windows Application Control (WDAC / Smart App Control) simulations.

Real WDAC only exists on Windows; these tests reproduce its symptom, an ImportError
from loading PyMuPDF's _extra.pyd, by patching the backend importers.
"""

import io
import json
import logging
from pathlib import Path

import pytest

from pdf_to_word import backends, doctor
from pdf_to_word import converter as conv
from pdf_to_word.analysis import analyse_text_layer
from pdf_to_word.converter import ConversionError, convert_pdf

from .conftest import RICH_TABLE, WDAC_MESSAGE, block_backend, docx_text, make_native_pdf


@pytest.mark.parametrize(
    "exc, state",
    [
        (ImportError(WDAC_MESSAGE), backends.BLOCKED),
        (OSError("[WinError 4551] An Application Control policy has blocked this file"), backends.BLOCKED),
        (ImportError("DLL load failed while importing _extra: This program is blocked by group policy."), backends.BLOCKED),
        (ImportError("DLL load failed while importing _extra: The specified module could not be found."), backends.DLL_ERROR),
        (ModuleNotFoundError("No module named 'pdf2docx'", name="pdf2docx"), backends.MISSING),
        (ValueError("something else"), backends.ERROR),
    ],
)
def test_classify_exception(exc, state):
    assert backends.classify_exception(exc) == state


def test_classify_follows_exception_chain():
    try:
        try:
            raise ImportError(WDAC_MESSAGE)
        except ImportError as inner:
            raise RuntimeError("wrapper") from inner
    except RuntimeError as outer:
        assert backends.is_policy_block(outer)


def test_probe_is_cached_and_logged_once(monkeypatch, caplog):
    attempts = block_backend(monkeypatch, "pymupdf")
    caplog.set_level(logging.WARNING, logger="pdf_to_word")
    for _ in range(5):
        assert backends.probe("pymupdf").state == backends.BLOCKED
        assert backends.probe("pdf2docx").state == backends.BLOCKED  # depends on PyMuPDF
    assert attempts == ["pymupdf"]
    policy_logs = [r for r in caplog.records if "Application Control" in r.getMessage()]
    assert len(policy_logs) == 1


def test_auto_routes_to_pdfplumber_when_pymupdf_blocked(tmp_path, monkeypatch, caplog):
    attempts = block_backend(monkeypatch, "pymupdf")
    native_calls = []
    monkeypatch.setattr(conv, "convert_native", lambda *a, **k: native_calls.append(a))
    ocr_calls = []
    monkeypatch.setattr(conv, "convert_ocr", lambda *a, **k: ocr_calls.append(a))
    caplog.set_level(logging.WARNING, logger="pdf_to_word")

    pdfs = [make_native_pdf(tmp_path / f"doc{i}.pdf") for i in range(3)]
    results = [convert_pdf(p) for p in pdfs]

    assert attempts == ["pymupdf"]  # one DLL load attempt for the whole run
    assert not native_calls and not ocr_calls  # no pdf2docx, no flat OCR
    for res in results:
        assert res.method == "pdfplumber"
        assert "blocked by Windows Application Control policy" in res.fallback_reason
        assert not any("corrupt" in w or "text-layer check failed" in w for w in res.warnings)
        assert "Quarterly report" in docx_text(Path(res.output))
    assert len([r for r in caplog.records if "Application Control" in r.getMessage()]) == 1


def test_analysis_uses_pdfplumber_when_blocked(native_pdf, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    report = analyse_text_layer(native_pdf)
    assert report.engine == "pdfplumber" and report.has_usable_text


def test_block_discovered_during_conversion_is_remembered(native_pdf, monkeypatch, tmp_path):
    """PyMuPDF imports, but pdf2docx hits the policy when it loads _extra lazily."""
    pdf2docx = pytest.importorskip("pdf2docx")
    calls = []

    class BlockedConverter:
        def __init__(self, *a, **k):
            calls.append(a)
            raise ImportError(WDAC_MESSAGE)

    monkeypatch.setattr(pdf2docx, "Converter", BlockedConverter)
    first = convert_pdf(native_pdf)
    second = convert_pdf(make_native_pdf(tmp_path / "again.pdf"))
    assert first.method == second.method == "pdfplumber"
    assert len(calls) == 1  # pdf2docx not retried after the block
    assert backends.probe("pymupdf").state == backends.BLOCKED


def test_policy_block_is_not_reported_as_corrupt_pdf(native_pdf, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    res = convert_pdf(native_pdf, mode="native")
    assert res.method == "pdfplumber"
    assert res.warnings == []


def test_everything_blocked_falls_back_to_ocr(native_pdf, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    block_backend(monkeypatch, "pdfplumber", "DLL load failed while importing _rust: An Application Control policy has blocked this file.")
    monkeypatch.setattr(conv, "check_ocr_available", lambda opts: None)
    monkeypatch.setattr(conv, "convert_ocr", lambda src, dst, opts=None, progress=None: __import__(
        "pdf_to_word.ocr", fromlist=["build_docx"]).build_docx(["ocr text"], Path(dst)))
    res = convert_pdf(native_pdf)
    assert res.method == "ocr"
    assert "pdf2docx blocked" in res.fallback_reason and "pdfplumber blocked" in res.fallback_reason


def test_native_mode_errors_clearly_when_all_digital_blocked(native_pdf, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    block_backend(monkeypatch, "pdfplumber")
    with pytest.raises(ConversionError, match="no digital backend.*blocked by Windows Application Control"):
        convert_pdf(native_pdf, mode="native")


def test_doctor_reports_block_and_auto_backend(monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    buf = io.StringIO()
    code = doctor.doctor(as_json=True, out=buf)
    data = json.loads(buf.getvalue())
    states = {c["name"]: c["state"] for c in data["checks"]}
    assert states["PyMuPDF (+ _extra)"] == "blocked"
    assert states["pdf2docx"] == "blocked"
    assert states["pdfplumber"] == "ok"
    assert data["auto_digital_backend"] == "pdfplumber"
    assert data["policy_blocked"] == ["PyMuPDF (+ _extra)", "pdf2docx"]
    assert code == 0  # pdfplumber + OCR still give a fully working auto mode

    buf = io.StringIO()
    doctor.doctor(out=buf)
    text = buf.getvalue()
    assert "[BLCK] PyMuPDF" in text and "digital PDFs -> pdfplumber" in text


def test_wdac_rich_pdf_keeps_table_and_headings(rich_pdf, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    res = convert_pdf(rich_pdf)
    from docx import Document

    doc = Document(res.output)
    assert res.method == "pdfplumber"
    assert [[c.text for c in r.cells] for r in doc.tables[0].rows] == RICH_TABLE
    assert any(p.style.name == "Heading 1" for p in doc.paragraphs)


def test_env_var_disables_backend_without_import(native_pdf, monkeypatch):
    attempts = block_backend(monkeypatch, "pymupdf")
    monkeypatch.setenv(backends.ENV_DISABLE, "pymupdf")
    res = convert_pdf(native_pdf)
    assert attempts == []  # never even tried to load the DLL
    assert res.method == "pdfplumber"
    assert backends.probe("pdf2docx").state == backends.DISABLED
