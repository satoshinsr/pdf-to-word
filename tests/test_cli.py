import json

import pytest

from pdf_to_word import cli
from pdf_to_word import converter as conv

from .conftest import make_native_pdf


@pytest.fixture
def fake_native(monkeypatch):
    from pdf_to_word.ocr import build_docx

    monkeypatch.setattr(conv, "convert_native", lambda s, d, password=None: build_docx(["hello world " * 50], d))


def test_convert_default_output(native_pdf, fake_native, capsys):
    assert cli.main([str(native_pdf)]) == cli.EXIT_OK
    assert native_pdf.with_suffix(".docx").exists()
    assert "report.docx" in capsys.readouterr().out


def test_existing_output_exit_code_and_overwrite(native_pdf, fake_native):
    native_pdf.with_suffix(".docx").write_bytes(b"x")
    assert cli.main([str(native_pdf)]) == cli.EXIT_EXISTS
    assert native_pdf.with_suffix(".docx").read_bytes() == b"x"
    assert cli.main([str(native_pdf), "--overwrite"]) == cli.EXIT_OK


def test_json_output_and_custom_path(native_pdf, fake_native, tmp_path, capsys):
    out = tmp_path / "custom" / "name.docx"
    assert cli.main([str(native_pdf), "-o", str(out), "--json", "--mode", "native"]) == 0
    payload = json.loads(capsys.readouterr().out.strip())
    assert payload["status"] == "ok" and payload["output"] == str(out) and out.exists()


def test_multiple_inputs_to_directory(tmp_path, fake_native):
    a = make_native_pdf(tmp_path / "a.pdf")
    b = make_native_pdf(tmp_path / "b.pdf")
    out = tmp_path / "out"
    assert cli.main([str(a), str(b), "-o", str(out)]) == 0
    assert (out / "a.docx").exists() and (out / "b.docx").exists()


def test_failure_exit_code(tmp_path, capsys):
    bad = tmp_path / "bad.pdf"
    bad.write_text("not a pdf")
    assert cli.main([str(bad)]) == cli.EXIT_FAILED
    assert "Not a PDF" in capsys.readouterr().err


def test_usage_errors(tmp_path):
    assert cli.main([]) == cli.EXIT_USAGE
    with pytest.raises(SystemExit):
        cli.main(["a.pdf", "--watch", str(tmp_path)])
    with pytest.raises(SystemExit):
        cli.main(["a.pdf", "--mode", "magic"])


def test_watch_once(tmp_path, fake_native):
    make_native_pdf(tmp_path / "w.pdf")
    assert cli.main(["--watch", str(tmp_path), "--once", "--interval", "0.01", "--stable-polls", "2"]) == 0
    assert (tmp_path / "w.docx").exists()
    assert (tmp_path / ".pdf-to-word" / "conversions.jsonl").exists()


def test_doctor_subcommand(capsys):
    code = cli.main(["doctor", "--json"])
    assert code in (0, 1, 2)
    assert "checks" in json.loads(capsys.readouterr().out)


def test_layout_mode_cli(rich_pdf, capsys):
    assert cli.main([str(rich_pdf), "--mode", "layout", "--json"]) == 0
    payload = json.loads(capsys.readouterr().out.strip())
    assert payload["method"] == "pdfplumber"
