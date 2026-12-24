"""End-to-end runs with the real engines (pdf2docx, Poppler, Tesseract). Skipped if binaries are missing."""

from pathlib import Path

import pytest

from pdf_to_word.converter import convert_pdf
from pdf_to_word.fsutil import sha256_file

from .conftest import SCANNED_WORDS, docx_text, requires_ocr

pytestmark = pytest.mark.integration


def test_real_native_conversion(native_pdf):
    before = sha256_file(native_pdf)
    res = convert_pdf(native_pdf, mode="native")
    text = docx_text(Path(res.output))
    assert "Quarterly report for the northern region" in text
    assert sha256_file(native_pdf) == before


@requires_ocr
def test_real_auto_ocr_fallback_on_scanned_pdf(scanned_pdf):
    res = convert_pdf(scanned_pdf, mode="auto", ocr_options=None)
    assert res.method == "ocr" and "no usable text layer" in res.fallback_reason
    text = docx_text(Path(res.output)).upper()
    found = [w for w in SCANNED_WORDS if w in text]
    assert len(found) >= 2, text


@requires_ocr
def test_real_forced_ocr_on_native_pdf(native_pdf):
    from pdf_to_word.ocr import OCROptions

    res = convert_pdf(native_pdf, mode="ocr", ocr_options=OCROptions(dpi=200))
    assert "Quarterly report" in docx_text(Path(res.output))
