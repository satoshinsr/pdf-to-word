"""GUI: the Tk-free core always runs; the window test needs tkinter and a display (Xvfb in CI)."""

import os
import queue
import time
from pathlib import Path

import pytest

from pdf_to_word import backends, batch, gui
from pdf_to_word.backends import ENV_DISABLE
from pdf_to_word.fsutil import sha256_file

from .conftest import docx_text, make_native_pdf


def _drain(q):
    out = []
    while True:
        try:
            out.append(q.get_nowait())
        except queue.Empty:
            return out


def test_windows_default_disables_pymupdf():
    env = {}
    assert gui.apply_platform_defaults(env, "win32") is True
    assert env[ENV_DISABLE] == "pymupdf" and not gui.pymupdf_allowed(env)


@pytest.mark.parametrize("platform", ["linux", "darwin"])
def test_no_default_elsewhere(platform):
    env = {}
    assert gui.apply_platform_defaults(env, platform) is False and ENV_DISABLE not in env


def test_user_override_is_respected():
    env = {ENV_DISABLE: ""}  # explicitly allow everything
    assert gui.apply_platform_defaults(env, "win32") is False
    assert env[ENV_DISABLE] == "" and gui.pymupdf_allowed(env)


def test_toggle_keeps_other_entries():
    env = {ENV_DISABLE: "pdfplumber"}
    gui.set_pymupdf_allowed(False, env)
    assert env[ENV_DISABLE] == "pymupdf,pdfplumber"
    gui.set_pymupdf_allowed(True, env)
    assert env[ENV_DISABLE] == "pdfplumber"


def _job(*pdfs, output_dir=None, **kwargs):
    return gui.Job(items=batch.plan_outputs(batch.expand_inputs(pdfs), output_dir=output_dir), **kwargs)


def test_run_job_success_logs_and_keeps_source(rich_pdf, monkeypatch):
    monkeypatch.setenv(ENV_DISABLE, "pymupdf")
    before = sha256_file(rich_pdf)
    q = queue.Queue()
    gui.run_job(_job(rich_pdf), q)
    events = _drain(q)
    assert events[0][0] == "started" or events[0][0] == "log"
    assert events[-1][0] == "finished" and events[-2][0] == "result"
    record = events[-2][2]
    assert record["method"] == "pdfplumber" and Path(record["output"]) == rich_pdf.with_suffix(".docx")
    assert any("Saved" in e[1] for e in events if e[0] == "log")
    assert sha256_file(rich_pdf) == before
    assert "Annual Operations Summary" in docx_text(Path(record["output"]))


def test_run_job_no_clobber_then_overwrite(native_pdf):
    out = native_pdf.with_suffix(".docx")
    out.write_bytes(b"keep")
    q = queue.Queue()
    gui.run_job(_job(native_pdf, mode="layout"), q)
    events = _drain(q)
    assert events[-1][1][0]["status"] == batch.EXISTS
    assert any("Overwrite" in e[1] for e in events if e[0] == "log")
    assert out.read_bytes() == b"keep"
    gui.run_job(_job(native_pdf, mode="layout", overwrite=True), q)
    assert _drain(q)[-1][1][0]["status"] == batch.OK


def test_run_job_bad_file_does_not_stop_the_queue(tmp_path, native_pdf):
    bad = tmp_path / "bad.pdf"
    bad.write_text("nope")
    q = queue.Queue()
    gui.run_job(_job(bad, native_pdf, output_dir=tmp_path / "out", mode="layout"), q)
    records = _drain(q)[-1][1]
    assert [r["status"] for r in records] == [batch.FAILED, batch.OK]
    assert records[0]["error"] == f"Not a PDF file (missing %PDF header): {bad}"
    assert (tmp_path / "out" / "report.docx").exists()


def test_run_job_never_raises(native_pdf):
    q = queue.Queue()
    gui.run_job(_job(native_pdf, mode="nonsense"), q)
    events = _drain(q)
    assert events[-1] == ("finished", []) and "unknown mode" in events[0][1]


def test_doctor_report_mentions_backend():
    text = gui.doctor_report()
    assert "Backend for digital PDFs right now:" in text and "PDF_TO_WORD_DISABLE_BACKENDS" in text


def _tk_root():
    tk = pytest.importorskip("tkinter")
    if os.name != "nt" and not os.environ.get("DISPLAY"):
        pytest.skip("no display (run under xvfb-run)")
    for attempt in range(5):  # Windows sometimes fails to read Tcl's files for a moment
        try:
            root = tk.Tk()
            break
        except tk.TclError as exc:
            if attempt == 4:
                pytest.skip(f"Tk unavailable: {exc}")
            time.sleep(0.5)
    root.withdraw()
    return root


def _pump(root, app, until, timeout=60):
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        root.update()
        if until():
            return True
        time.sleep(0.02)
    return False


@pytest.fixture
def window(monkeypatch):
    monkeypatch.setenv(ENV_DISABLE, "pymupdf")
    root = _tk_root()
    shown = []
    for name in ("showwarning", "showinfo", "showerror"):
        monkeypatch.setattr(f"tkinter.messagebox.{name}", lambda _title, text, **_k: shown.append(text))
    try:
        app = gui.App(root)
        app.mode_var.set("layout")
        app.shown = shown
        yield root, app
    finally:
        root.destroy()
        backends.reset_cache()


def test_window_end_to_end(window, tmp_path, rich_pdf):
    root, app = window
    app.start()
    assert "Add at least one PDF" in app.shown.pop()

    bad = tmp_path / "bad.pdf"
    bad.write_text("nope")
    folder = tmp_path / "more"
    folder.mkdir()
    twin = make_native_pdf(folder / "rich.pdf")  # same name as rich_pdf
    out = tmp_path / "word files"
    app.out_var.set(str(out))
    app.add_paths([str(rich_pdf), str(bad), str(folder), str(rich_pdf)])
    assert app.sources == [rich_pdf, bad, twin]
    assert [app.row(i)[1] for i in range(3)] == [gui.QUEUED] * 3

    app.start()
    assert str(app.convert_btn["state"]) == "disabled" and str(app.stop_btn["state"]) == "normal"
    assert _pump(root, app, lambda: not app.running)
    assert [app.row(i)[1] for i in range(3)] == ["Done", "Failed", "Done"]
    assert "Not a PDF" in app.row(1)[2]
    assert sorted(p.name for p in out.iterdir()) == ["rich (2).docx", "rich.docx"]
    assert "2 of 3 converted, 1 failed" in app.status_var.get() and "bad.pdf" in app.shown.pop()
    assert str(app.convert_btn["state"]) == "normal" and str(app.open_btn["state"]) == "normal"
    assert "Saved" in app.log.get("1.0", "end")

    # Only unfinished files run again; finished ones need Overwrite.
    before = (out / "rich.docx").read_bytes()
    assert [i.index for i in app.plan()] == [1]
    app.table.selection_set("1")
    app.remove_selected()
    assert app.sources == [rich_pdf, twin] and app.row(1)[1] == "Done"
    app.start()
    assert "already converted" in app.shown.pop() and not app.running
    assert (out / "rich.docx").read_bytes() == before
    app.overwrite_var.set(True)
    assert [i.output.name for i in app.plan()] == ["rich.docx", "rich (2).docx"]

    app.pymupdf_var.set(True)
    app.toggle_pymupdf()
    assert gui.pymupdf_allowed()
    app.run_doctor()
    assert _pump(root, app, lambda: "Dependency check finished" in app.status_var.get())
    assert "auto mode on this PC" in app.log.get("1.0", "end")


def test_window_stop_leaves_the_rest_queued(window, tmp_path):
    root, app = window
    app.add_paths([str(make_native_pdf(tmp_path / f"{n}.pdf")) for n in range(3)])
    app.start()
    app.stop()
    assert _pump(root, app, lambda: not app.running)
    assert app.row(2)[1] == gui.QUEUED
    assert [i.index for i in app.plan()][-1] == 2


def test_window_single_file_can_still_be_renamed(window, tmp_path, native_pdf):
    _root, app = window
    app.add_paths([str(native_pdf)])
    assert app.plan()[0].output == native_pdf.with_suffix(".docx")
    app.out_var.set(str(tmp_path / "renamed.docx"))
    assert app.plan()[0].output == tmp_path / "renamed.docx"


@pytest.mark.skipif(os.name != "nt", reason="Windows drag and drop")
def test_window_accepts_dropped_files(window, tmp_path, native_pdf):
    """Post the message Explorer sends on a drop, with the same memory layout (DROPFILES)."""
    import ctypes
    import struct
    from ctypes import wintypes as wt

    root, app = window
    assert app.can_drop
    accented = make_native_pdf(tmp_path / "résumé ✓.pdf")
    names = "\0".join([str(native_pdf), str(accented), str(tmp_path / "x.txt")]) + "\0\0"
    data = struct.pack("<IiiII", 20, 0, 0, 0, 1) + names.encode("utf-16-le")
    kernel32, user32 = ctypes.WinDLL("kernel32"), ctypes.WinDLL("user32")
    kernel32.GlobalAlloc.argtypes, kernel32.GlobalAlloc.restype = [wt.UINT, ctypes.c_size_t], ctypes.c_void_p
    kernel32.GlobalLock.argtypes, kernel32.GlobalLock.restype = [ctypes.c_void_p], ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.PostMessageW.argtypes = [wt.HWND, wt.UINT, ctypes.c_void_p, ctypes.c_void_p]
    handle = kernel32.GlobalAlloc(0x0042, len(data))
    ctypes.memmove(kernel32.GlobalLock(handle), data, len(data))
    kernel32.GlobalUnlock(handle)
    assert user32.PostMessageW(int(root.wm_frame(), 16), 0x0233, handle, None)
    assert _pump(root, app, lambda: len(app.sources) == 2, timeout=10)
    assert app.sources == [native_pdf, accented]
    assert "Not a PDF, ignored" in app.log.get("1.0", "end")
