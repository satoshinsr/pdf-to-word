import io
import json

from pdf_to_word import doctor as doc


def test_doctor_json_structure():
    buf = io.StringIO()
    code = doc.doctor(as_json=True, out=buf)
    data = json.loads(buf.getvalue())
    names = {c["name"] for c in data["checks"]}
    for expected in ("pdf2docx", "python-docx", "pdf2image", "pytesseract", "Pillow", "Tesseract"):
        assert expected in names
    assert any(n.startswith("Poppler") for n in names)
    assert code in (0, 1, 2)
    assert set(("native_ready", "ocr_ready", "auto_ready")) <= set(data)


def test_doctor_reports_missing_binaries_with_hints(monkeypatch):
    monkeypatch.setattr(doc, "find_tesseract", lambda explicit=None: None)
    monkeypatch.setattr(doc, "find_poppler_dir", lambda explicit=None: (None, False))
    buf = io.StringIO()
    code = doc.doctor(out=buf)
    out = buf.getvalue()
    assert "[MISS] Tesseract" in out and "[MISS] Poppler" in out
    assert out.count("->") >= 2  # install hints printed
    assert "--mode ocr     NOT ready" in out
    assert code == 1  # native still works


def test_doctor_missing_python_package(monkeypatch):
    real = doc.importlib.import_module

    def fake_import(name, *a, **k):
        if name == "pdf2docx":
            raise ModuleNotFoundError("No module named 'pdf2docx'", name="pdf2docx")
        return real(name, *a, **k)

    monkeypatch.setattr(doc.importlib, "import_module", fake_import)
    checks = doc.run_checks()
    miss = [c for c in checks if c.name == "pdf2docx"][0]
    assert not miss.ok and "pip install pdf2docx" in miss.hint
    summary = doc.summarise(checks)
    assert miss.state == "missing"
    assert summary["auto_digital_backend"] == "pdfplumber"  # policy-safe backend takes over
