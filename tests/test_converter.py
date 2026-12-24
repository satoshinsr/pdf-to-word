"""Converter routing. Engines are mocked where the test is about routing; real engines elsewhere."""

from pathlib import Path

import pytest

from pdf_to_word import converter as conv
from pdf_to_word.analysis import analyse_with_pdfplumber, analyse_text_layer, docx_text_chars
from pdf_to_word.converter import ConversionError, convert_pdf
from pdf_to_word.fsutil import OutputExistsError, sha256_file
from pdf_to_word.ocr import OCRDependencyError, build_docx

from .conftest import RICH_TABLE, docx_text, make_native_pdf, make_scanned_pdf


def _fake_ocr(text="Recognised scanned text"):
    calls = []

    def fake(src, dst, opts=None, progress=None):
        calls.append(Path(src))
        build_docx([text], Path(dst))
        return 1

    fake.calls = calls
    return fake


def _fake_engine(text="Digital text from the engine. " * 20):
    calls = []

    def fake(src, dst, password=None, **kwargs):
        calls.append(Path(src))
        build_docx([text] if text else [""], Path(dst))
        if not text:  # an image-only docx: no text at all
            from docx import Document

            Document().save(str(dst))

    fake.calls = calls
    return fake


def _raising(exc):
    calls = []

    def fake(*a, **k):
        calls.append(a)
        raise exc

    fake.calls = calls
    return fake


@pytest.fixture
def ocr_ok(monkeypatch):
    monkeypatch.setattr(conv, "check_ocr_available", lambda opts: None)
    fake = _fake_ocr()
    monkeypatch.setattr(conv, "convert_ocr", fake)
    return fake


@pytest.fixture
def no_ocr(monkeypatch):
    def missing(opts):
        raise OCRDependencyError("Tesseract not found. brew install tesseract")

    monkeypatch.setattr(conv, "check_ocr_available", missing)


def test_text_layer_detection_both_engines(native_pdf, scanned_pdf):
    for pdf, expect in ((native_pdf, True), (scanned_pdf, False)):
        assert analyse_text_layer(pdf).has_usable_text is expect
        assert analyse_with_pdfplumber(pdf).has_usable_text is expect


def test_auto_uses_pdf2docx_for_text_pdf(native_pdf, monkeypatch, ocr_ok):
    native = _fake_engine()
    monkeypatch.setattr(conv, "convert_native", native)
    res = convert_pdf(native_pdf)
    assert res.method == "pdf2docx" and res.fallback_reason is None
    assert Path(res.output) == native_pdf.with_suffix(".docx")
    assert native.calls and not ocr_ok.calls


def test_auto_scanned_goes_straight_to_ocr(scanned_pdf, monkeypatch, ocr_ok):
    native, plumber = _fake_engine(), _fake_engine()
    monkeypatch.setattr(conv, "convert_native", native)
    monkeypatch.setattr(conv, "convert_plumber", plumber)
    res = convert_pdf(scanned_pdf)
    assert res.method == "ocr" and "no usable text layer" in res.fallback_reason
    assert not native.calls and not plumber.calls and ocr_ok.calls == [scanned_pdf]


def test_pdf2docx_error_uses_pdfplumber_not_ocr(native_pdf, monkeypatch, ocr_ok):
    monkeypatch.setattr(conv, "convert_native", _raising(RuntimeError("layout engine crashed")))
    res = convert_pdf(native_pdf)
    assert res.method == "pdfplumber" and not ocr_ok.calls
    assert "pdf2docx failed: layout engine crashed" in res.fallback_reason
    assert "Quarterly report for the northern region" in docx_text(Path(res.output))


def test_pdf2docx_empty_output_uses_pdfplumber(native_pdf, monkeypatch, ocr_ok):
    monkeypatch.setattr(conv, "convert_native", _fake_engine(text=""))
    res = convert_pdf(native_pdf)
    assert res.method == "pdfplumber" and "pdf2docx produced no text" in res.fallback_reason
    assert not ocr_ok.calls


def test_ocr_is_last_resort_when_all_digital_backends_fail(native_pdf, monkeypatch, ocr_ok):
    monkeypatch.setattr(conv, "convert_native", _raising(RuntimeError("bad xref")))
    monkeypatch.setattr(conv, "convert_plumber", _raising(ValueError("bad stream")))
    res = convert_pdf(native_pdf)
    assert res.method == "ocr"
    assert "pdf2docx failed" in res.fallback_reason and "pdfplumber failed" in res.fallback_reason


def test_keeps_best_partial_digital_output_when_ocr_missing(native_pdf, monkeypatch, no_ocr):
    monkeypatch.setattr(conv, "convert_native", _fake_engine(text="tiny"))
    monkeypatch.setattr(conv, "convert_plumber", _raising(ValueError("bad stream")))
    res = convert_pdf(native_pdf)
    assert res.method == "pdf2docx" and res.text_chars == 4
    assert "tiny" in docx_text(Path(res.output))  # restored after pdfplumber wiped the temp file
    assert any("OCR fallback unavailable" in w for w in res.warnings)


def test_auto_scanned_without_ocr_is_clear_error(scanned_pdf, no_ocr):
    with pytest.raises(ConversionError, match="no usable text layer.*OCR fallback is unavailable"):
        convert_pdf(scanned_pdf)
    assert not scanned_pdf.with_suffix(".docx").exists()


def test_native_mode_never_runs_ocr(scanned_pdf, monkeypatch, ocr_ok):
    monkeypatch.setattr(conv, "convert_native", _fake_engine(text=""))
    res = convert_pdf(scanned_pdf, mode="native")
    assert res.method in ("pdf2docx", "pdfplumber") and not ocr_ok.calls
    assert any("--mode ocr" in w for w in res.warnings)


def test_layout_mode_real_pdfplumber_tables_and_headings(rich_pdf):
    res = convert_pdf(rich_pdf, mode="layout")
    assert res.method == "pdfplumber"
    from docx import Document

    doc = Document(res.output)
    styles = {p.text: p.style.name for p in doc.paragraphs if p.text}
    assert styles["Annual Operations Summary"] == "Heading 1"
    assert styles["Background"].startswith("Heading")
    assert any(t.startswith("The board reviewed") for t in styles)
    assert len(doc.tables) == 1
    assert [[c.text for c in r.cells] for r in doc.tables[0].rows] == RICH_TABLE


def test_ocr_mode_skips_digital(native_pdf, monkeypatch, ocr_ok):
    native = _fake_engine()
    monkeypatch.setattr(conv, "convert_native", native)
    res = convert_pdf(native_pdf, mode="ocr")
    assert res.method == "ocr" and not native.calls


def test_refuses_to_overwrite_without_flag(native_pdf, monkeypatch):
    monkeypatch.setattr(conv, "convert_native", _fake_engine())
    out = native_pdf.with_suffix(".docx")
    out.write_bytes(b"keep me")
    with pytest.raises(OutputExistsError):
        convert_pdf(native_pdf)
    assert out.read_bytes() == b"keep me"
    res = convert_pdf(native_pdf, overwrite=True)
    assert docx_text_chars(Path(res.output)) > 0


def test_source_pdf_is_not_modified(native_pdf, ocr_ok):
    before = (sha256_file(native_pdf), native_pdf.stat().st_mtime_ns)
    for i, mode in enumerate(("auto", "native", "layout", "ocr")):
        convert_pdf(native_pdf, native_pdf.with_name(f"out{i}.docx"), mode=mode)
    assert (sha256_file(native_pdf), native_pdf.stat().st_mtime_ns) == before


def test_rejects_non_pdf_and_missing(tmp_path):
    fake = tmp_path / "x.pdf"
    fake.write_text("hello")
    with pytest.raises(ConversionError, match="Not a PDF"):
        convert_pdf(fake)
    with pytest.raises(ConversionError, match="not found"):
        convert_pdf(tmp_path / "missing.pdf")


def test_rejects_output_equal_to_input(native_pdf):
    weird = native_pdf.with_name("same.docx")
    weird.write_bytes(native_pdf.read_bytes())
    with pytest.raises(ConversionError, match="same as the input"):
        convert_pdf(weird, weird, overwrite=True)


def test_failed_conversion_leaves_no_partial_file(native_pdf, monkeypatch, no_ocr):
    monkeypatch.setattr(conv, "convert_native", _raising(RuntimeError("bad")))
    monkeypatch.setattr(conv, "convert_plumber", _raising(RuntimeError("bad")))
    with pytest.raises(ConversionError):
        convert_pdf(native_pdf, mode="native")
    with pytest.raises(ConversionError):
        convert_pdf(native_pdf, mode="auto")
    assert sorted(p.name for p in native_pdf.parent.iterdir()) == ["report.pdf"]


def _encrypt(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    src = make_native_pdf(tmp_path / "plain.pdf")
    enc = tmp_path / "locked.pdf"
    doc = pymupdf.open(str(src))
    doc.save(str(enc), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="s3cret", owner_pw="owner")
    doc.close()
    return enc


@pytest.mark.parametrize("mode", ["native", "layout"])
def test_password_protected_pdf(tmp_path, mode):
    enc = _encrypt(tmp_path)
    with pytest.raises(ConversionError, match="password"):
        convert_pdf(enc, mode=mode)
    res = convert_pdf(enc, password="s3cret", mode=mode)
    assert res.text_chars > 0


def _mixed_pdf(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    a = make_native_pdf(tmp_path / "a.pdf", pages=2)
    b = make_scanned_pdf(tmp_path / "b.pdf")
    merged = pymupdf.open(str(a))
    other = pymupdf.open(str(b))
    merged.insert_pdf(other)
    merged.save(str(tmp_path / "mixed.pdf"))
    merged.close(), other.close()
    return tmp_path / "mixed.pdf"


def test_mixed_pdf_without_ocr_uses_pdf2docx_and_warns(tmp_path, monkeypatch, no_ocr):
    mixed = _mixed_pdf(tmp_path)
    monkeypatch.setattr(conv, "convert_native", _fake_engine("x" * 500))
    res = convert_pdf(mixed)
    assert res.method == "pdf2docx"
    assert any("pages 3" in w for w in res.warnings)


def test_sparse_digital_page_is_not_a_scan(tmp_path):
    from reportlab.pdfgen import canvas

    pdf = tmp_path / "sparse.pdf"
    c = canvas.Canvas(str(pdf))
    c.drawString(72, 700, "Title only")
    c.save()
    report = analyse_text_layer(pdf)
    assert report.pages_without_text == [] and report.has_usable_text
    assert convert_pdf(pdf, mode="native").method in ("pdf2docx", "pdfplumber")
