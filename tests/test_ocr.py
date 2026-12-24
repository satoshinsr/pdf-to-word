import pytest

from pdf_to_word import deps
from pdf_to_word.ocr import OCRDependencyError, OCROptions, build_docx, configure_binaries, text_to_paragraphs

from .conftest import docx_text


def test_text_to_paragraphs_joins_wrapped_lines_and_hyphens():
    raw = "The quick brown\nfox jumps over the lazy\ndog. Exam-\nple here.\n\n\nSecond   para\n\x0c"
    assert text_to_paragraphs(raw) == [
        "The quick brown fox jumps over the lazy dog. Example here.",
        "Second para",
    ]


def test_text_to_paragraphs_empty():
    assert text_to_paragraphs("  \n\n \x0c") == []


def test_build_docx_page_per_pdf_page(tmp_path):
    out = tmp_path / "o.docx"
    n = build_docx(["Page one text", "", "Page three"], out, title="t")
    assert n == 2
    text = docx_text(out)
    assert "Page one text" in text and "Page three" in text
    from docx import Document

    breaks = Document(str(out)).element.body.xml.count('w:type="page"')
    assert breaks == 2  # pagination kept even though page 2 is empty


def test_missing_tesseract_gives_install_hint(monkeypatch):
    monkeypatch.setattr("pdf_to_word.ocr.find_tesseract", lambda explicit=None: None)
    with pytest.raises(OCRDependencyError, match="Tesseract not found"):
        configure_binaries(OCROptions())


def test_missing_poppler_gives_install_hint(monkeypatch):
    monkeypatch.setattr("pdf_to_word.ocr.find_tesseract", lambda explicit=None: "/x/tesseract")
    monkeypatch.setattr("pdf_to_word.ocr.find_poppler_dir", lambda explicit=None: (None, False))
    with pytest.raises(OCRDependencyError, match="Poppler"):
        configure_binaries(OCROptions())


def test_env_var_overrides_binary_lookup(tmp_path, monkeypatch):
    fake = tmp_path / ("tesseract" + deps.EXE)
    fake.write_text("")
    monkeypatch.setenv(deps.ENV_TESSERACT, str(fake))
    assert deps.find_tesseract() == str(fake)
    monkeypatch.setenv(deps.ENV_TESSERACT, str(tmp_path / "nope"))
    assert deps.find_tesseract() is None  # an explicit but wrong path is reported, not silently ignored

    bindir = tmp_path / "poppler"
    bindir.mkdir()
    for t in ("pdftoppm", "pdfinfo"):
        (bindir / (t + deps.EXE)).write_text("")
    monkeypatch.setenv(deps.ENV_POPPLER, str(bindir))
    assert deps.find_poppler_dir() == (str(bindir), True)


@pytest.mark.parametrize("component", ["poppler", "tesseract", "pdf2docx", "Pillow"])
def test_install_hints_exist(component):
    assert deps.install_hint(component)


def test_prepare_tessdata_only_for_bundled_copies(tmp_path, monkeypatch):
    # setenv first so monkeypatch restores the original state, even though the code sets it
    monkeypatch.setenv("TESSDATA_PREFIX", "placeholder")
    monkeypatch.delenv("TESSDATA_PREFIX")
    system = tmp_path / "Tesseract-OCR"
    (system / "tessdata").mkdir(parents=True)
    deps.prepare_tessdata(str(system / "tesseract.exe"))
    assert "TESSDATA_PREFIX" not in __import__("os").environ

    bundled = tmp_path / "_internal" / "vendor" / "tesseract"
    (bundled / "tessdata").mkdir(parents=True)
    deps.prepare_tessdata(str(bundled / "tesseract.exe"))
    assert __import__("os").environ["TESSDATA_PREFIX"] == str((bundled / "tessdata").resolve())
