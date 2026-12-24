import json
import shutil
from pathlib import Path

import pytest

from pdf_to_word.converter import ConversionResult
from pdf_to_word.fsutil import OutputExistsError
from pdf_to_word.watch import WatchConfig, Watcher

from .conftest import make_native_pdf


class FakeConverter:
    def __init__(self, fail_for=()):
        self.calls = []
        self.fail_for = set(fail_for)

    def __call__(self, src, out, mode="auto", overwrite=False, ocr_options=None, password=None):
        src, out = Path(src), Path(out)
        self.calls.append(src)
        if src.name in self.fail_for:
            raise RuntimeError("corrupt")
        if out.exists() and not overwrite:
            raise OutputExistsError(str(out))
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(b"docx")
        return ConversionResult(str(src), str(out), mode, "native", page_count=1, text_chars=10)


def _watcher(d, conv, **kw):
    return Watcher(WatchConfig(directory=d, stable_polls=2, interval=0.01, **kw), converter=conv)


def _log(d):
    p = Path(d) / ".pdf-to-word" / "conversions.jsonl"
    return [json.loads(l) for l in p.read_text().splitlines()] if p.exists() else []


def test_waits_for_file_to_be_stable(tmp_path):
    conv = FakeConverter()
    w = _watcher(tmp_path, conv)
    pdf = make_native_pdf(tmp_path / "a.pdf")
    assert w.poll() == []  # first sighting
    with open(pdf, "ab") as fh:  # still being written
        fh.write(b"\n%more")
    assert w.poll() == []  # changed -> counter reset
    entries = w.poll()  # unchanged for 2 polls -> convert
    assert [e["event"] for e in entries] == ["converted"]
    assert (tmp_path / "a.docx").exists()
    assert w.poll() == []  # not reprocessed


def test_sha256_dedup_and_jsonl_log(tmp_path):
    conv = FakeConverter()
    w = _watcher(tmp_path, conv)
    a = make_native_pdf(tmp_path / "a.pdf")
    shutil.copy(a, tmp_path / "copy of a.pdf")
    w.poll()
    entries = w.poll()
    events = sorted(e["event"] for e in entries)
    assert events == ["converted", "duplicate"]
    assert len(conv.calls) == 1
    log = _log(tmp_path)
    assert len(log) == 2 and all({"ts", "sha256", "source", "event"} <= set(e) for e in log)
    assert log[0]["sha256"] == log[1]["sha256"]


def test_dedup_survives_restart_and_is_quiet_for_same_file(tmp_path):
    conv = FakeConverter()
    make_native_pdf(tmp_path / "a.pdf")
    _watcher(tmp_path, conv).run_once()
    assert len(_log(tmp_path)) == 1

    (tmp_path / "a.docx").unlink()
    conv2 = FakeConverter()
    w2 = _watcher(tmp_path, conv2)
    w2.run_once()
    assert conv2.calls == []  # same content, same file: skipped silently
    assert len(_log(tmp_path)) == 1

    shutil.copy(tmp_path / "a.pdf", tmp_path / "renamed.pdf")
    w2.run_once()
    assert conv2.calls == [] and _log(tmp_path)[-1]["event"] == "duplicate"


def test_existing_output_is_skipped_not_overwritten(tmp_path):
    conv = FakeConverter()
    make_native_pdf(tmp_path / "a.pdf")
    (tmp_path / "a.docx").write_bytes(b"mine")
    _watcher(tmp_path, conv).run_once()
    assert (tmp_path / "a.docx").read_bytes() == b"mine"
    assert _log(tmp_path)[-1]["event"] == "skipped_exists"


def test_failure_is_logged_and_watcher_continues(tmp_path):
    conv = FakeConverter(fail_for={"bad.pdf"})
    make_native_pdf(tmp_path / "bad.pdf", pages=1)
    make_native_pdf(tmp_path / "good.pdf", pages=3)
    _watcher(tmp_path, conv).run_once()
    by_src = {Path(e["source"]).name: e for e in _log(tmp_path)}
    assert by_src["bad.pdf"]["event"] == "failed" and "corrupt" in by_src["bad.pdf"]["error"]
    assert by_src["good.pdf"]["event"] == "converted"


def test_output_dir_recursive_and_ignores(tmp_path):
    src = tmp_path / "in"
    (src / "sub").mkdir(parents=True)
    (src / ".hidden").mkdir()
    make_native_pdf(src / "sub" / "deep.pdf")
    make_native_pdf(src / ".hidden" / "skip.pdf")
    make_native_pdf(src / ".partial.pdf")
    (src / "notes.txt").write_text("x")
    out = tmp_path / "out"
    conv = FakeConverter()
    _watcher(src, conv, output_dir=out, recursive=True).run_once()
    assert [p.name for p in conv.calls] == ["deep.pdf"]
    assert (out / "sub" / "deep.docx").exists()


def test_missing_directory(tmp_path):
    with pytest.raises(NotADirectoryError):
        Watcher(WatchConfig(directory=tmp_path / "nope"))
