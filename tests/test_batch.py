"""Batch conversion: input expansion, output planning, partial failures, workers, CLI."""

import json
import threading
from pathlib import Path

import pytest

from pdf_to_word import batch, cli
from pdf_to_word import converter as conv

from .batch_helpers import fake_convert
from .conftest import docx_text, make_native_pdf


def touch(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"%PDF-1.4")
    return path


def plan(inputs, **kwargs):
    recursive = kwargs.pop("recursive", False)
    return batch.plan_outputs(batch.expand_inputs(inputs, recursive), **kwargs)


# ---- inputs
def test_folder_glob_and_repeats(tmp_path):
    for name in ("b.pdf", "A.PDF", "notes.txt", ".hidden.pdf", "~$lock.pdf", "sub/c.pdf"):
        touch(tmp_path / name)
    names = lambda items: [i.source.name for i in items]  # noqa: E731
    assert names(batch.expand_inputs([tmp_path])) == ["A.PDF", "b.pdf"]
    assert names(batch.expand_inputs([tmp_path], recursive=True)) == ["A.PDF", "b.pdf", "c.pdf"]
    assert names(batch.expand_inputs([tmp_path / "b*.pdf"])) == ["b.pdf"]
    assert names(batch.expand_inputs([tmp_path / "b.pdf", tmp_path, tmp_path / "b.pdf"])) == ["b.pdf", "A.PDF"]


def test_literal_name_with_brackets_is_not_a_pattern(tmp_path):
    pdf = touch(tmp_path / "report[1].pdf")
    touch(tmp_path / "report1.pdf")
    assert [i.source for i in batch.expand_inputs([pdf])] == [pdf]


def test_empty_folder_and_unmatched_pattern_are_failures(tmp_path):
    items = batch.expand_inputs([tmp_path, tmp_path / "x*.pdf"])
    assert "No PDF files found" in items[0].error and "No PDF files match" in items[1].error


# ---- outputs
def test_outputs_beside_source_or_in_folder(tmp_path):
    a, b = touch(tmp_path / "in/a.pdf"), touch(tmp_path / "in/sub/b.pdf")
    assert [i.output for i in plan([a, b])] == [a.with_suffix(".docx"), b.with_suffix(".docx")]
    out = tmp_path / "out"
    assert [i.output for i in plan([a, b], output_dir=out)] == [out / "a.docx", out / "b.docx"]
    tree = plan([tmp_path / "in"], output_dir=out, recursive=True)
    assert [i.output for i in tree] == [out / "a.docx", out / "sub" / "b.docx"]


def test_same_names_never_share_an_output(tmp_path):
    files = [touch(tmp_path / n) for n in ("1/report.pdf", "2/Report.pdf", "3/report (2).pdf", "4/report.pdf")]
    items = plan(files, output_dir=tmp_path / "out")
    assert [i.output.name for i in items] == ["report.docx", "Report (3).docx", "report (2).docx", "report (4).docx"]
    assert items[1].note and not items[0].note and not items[2].note


# ---- running
@pytest.mark.parametrize("workers", [1, 3])
def test_partial_failure_keeps_going(tmp_path, workers):
    files = [touch(tmp_path / n) for n in ("a.pdf", "bad.pdf", "odd.pdf", "b.pdf", "c.pdf")]
    out = tmp_path / "out"
    events = []
    records = batch.run_batch(
        plan(files, output_dir=out), workers=workers, convert=fake_convert, on_event=lambda *e: events.append(e)
    )
    assert [r["status"] for r in records] == ["ok", "failed", "failed", "ok", "ok"]
    assert [r["source"] for r in records] == [str(f) for f in files]  # input order, whatever finished first
    assert records[1]["error"] == "Cannot convert bad.pdf" and "KeyError" in records[2]["error"]
    assert sorted(p.name for p in out.iterdir()) == ["a.docx", "b.docx", "c.docx"]  # no temp files left
    assert sorted(i for kind, i, _ in events if kind == "result") == [0, 1, 2, 3, 4]
    assert {i for kind, i, _ in events if kind == "progress"} == {0, 3, 4}


def test_workers_do_not_collide(tmp_path):
    """Same-named PDFs converted at the same moment into one folder."""
    files = [touch(tmp_path / str(n) / "report.pdf") for n in range(8)]
    out = tmp_path / "out"
    records = batch.run_batch(plan(files, output_dir=out), workers=4, convert=fake_convert)
    written = [Path(r["output"]).read_text(encoding="utf-8").split("|") for r in records]
    assert [source for source, _pid in written] == [str(f) for f in files]
    assert len({pid for _source, pid in written}) > 1  # really ran in several processes
    assert len(list(out.iterdir())) == 8


def test_crashing_worker_only_fails_its_own_file(tmp_path):
    files = [touch(tmp_path / n) for n in ("a.pdf", "crash.pdf", "b.pdf", "c.pdf")]
    records = batch.run_batch(plan(files), workers=2, convert=fake_convert)
    assert [r["status"] for r in records] == ["ok", "failed", "ok", "ok"]
    assert "crashed" in records[1]["error"]


def test_falls_back_when_processes_cannot_start(tmp_path, monkeypatch):
    def refused(*_a, **_k):
        raise OSError("[WinError 1260] blocked by group policy")

    monkeypatch.setattr(batch.ProcessPoolExecutor, "submit", refused)
    files = [touch(tmp_path / n) for n in ("a.pdf", "b.pdf")]
    records = batch.run_batch(plan(files), workers=2, convert=fake_convert)
    assert [r["status"] for r in records] == ["ok", "ok"]


@pytest.mark.parametrize("workers", [1, 2])
def test_stop_cancels_the_rest(tmp_path, workers):
    stop = threading.Event()
    files = [touch(tmp_path / f"{n}.pdf") for n in range(12)]
    records = batch.run_batch(
        plan(files), workers=workers, convert=fake_convert, stop=stop,
        on_event=lambda kind, *_: stop.set() if kind == "result" else None,
    )
    statuses = [r["status"] for r in records]
    assert "ok" in statuses and statuses[-1] == "cancelled"
    assert len(list(tmp_path.glob("*.docx"))) == statuses.count("ok")


def test_effective_workers_is_bounded(monkeypatch):
    monkeypatch.setattr(batch.os, "cpu_count", lambda: 64)
    assert batch.effective_workers(100, 100) == batch.MAX_WORKERS
    assert batch.effective_workers(4, 2) == 2
    monkeypatch.setattr(batch.os, "cpu_count", lambda: None)
    assert batch.effective_workers(4, 10) == 1


# ---- CLI with the real layout backend
@pytest.fixture
def mixed(tmp_path):
    good = [make_native_pdf(tmp_path / "in" / d / "report.pdf") for d in ("x", "y") if (tmp_path / "in" / d).mkdir(parents=True) is None]
    bad = tmp_path / "in" / "bad.pdf"
    bad.write_text("not a pdf")
    return [good[0], bad, good[1]]


@pytest.mark.parametrize("workers", ["1", "2"])
def test_cli_batch_partial_failure(mixed, tmp_path, capsys, workers):
    out, log = tmp_path / "new" / "out", tmp_path / "logs" / "run.jsonl"
    args = [*map(str, mixed), "--output-dir", str(out), "--mode", "layout", "--workers", workers]
    assert cli.main([*args, "--json", "--log", str(log)]) == cli.EXIT_FAILED

    captured = capsys.readouterr()
    lines = [json.loads(line) for line in captured.out.splitlines()]
    assert sorted(r["status"] for r in lines) == ["failed", "ok", "ok"]
    assert "2 of 3 converted, 1 failed" in captured.err
    assert sorted(p.name for p in out.iterdir()) == ["report (2).docx", "report.docx"]
    assert all("Quarterly report" in docx_text(p) for p in out.iterdir())

    entries = [json.loads(line) for line in log.read_text(encoding="utf-8").splitlines()]
    assert sorted(e["event"] for e in entries[:-1]) == ["converted", "converted", "failed"]
    assert entries[-1]["event"] == "batch_summary"
    assert (entries[-1]["total"], entries[-1]["ok"], entries[-1]["failed"]) == (3, 2, 1)

    # Again without --overwrite and without the bad file: nothing replaced, exit code 3.
    before = (out / "report.docx").read_bytes()
    good = [a for a in args if not a.endswith("bad.pdf")]
    assert cli.main(good) == cli.EXIT_EXISTS
    assert (out / "report.docx").read_bytes() == before
    assert cli.main([*good, "--overwrite"]) == cli.EXIT_OK


def test_cli_folder_beside_source(mixed, tmp_path):
    assert cli.main([str(tmp_path / "in"), "--recursive", "--mode", "layout"]) == cli.EXIT_FAILED
    assert mixed[0].with_suffix(".docx").exists() and mixed[2].with_suffix(".docx").exists()


def test_cli_output_dir_for_one_file(native_pdf, tmp_path):
    out = tmp_path / "not yet there"
    assert cli.main([str(native_pdf), "--output-dir", str(out), "--mode", "layout"]) == cli.EXIT_OK
    assert (out / "report.docx").exists()


def test_cli_usage_errors(tmp_path):
    pdf = touch(tmp_path / "a.pdf")
    for extra in (
        ["--workers", "0"],
        ["-o", "x", "--output-dir", "y"],
        [str(touch(tmp_path / "b.pdf")), "-o", "one.docx"],
    ):
        with pytest.raises(SystemExit) as exc:
            cli.main([str(pdf), *extra])
        assert exc.value.code == cli.EXIT_USAGE
    with pytest.raises(SystemExit):
        cli.main(["--watch", str(tmp_path), "--workers", "2"])
    blocker = tmp_path / "file"
    blocker.write_text("x")
    assert cli.main([str(pdf), "--output-dir", str(blocker)]) == cli.EXIT_USAGE


def test_worker_logs_and_policy_warning_reach_parent_once(tmp_path, monkeypatch, caplog):
    """Workers inherit the disable switch, and their log records arrive in this process."""
    monkeypatch.setenv("PDF_TO_WORD_DISABLE_BACKENDS", "pymupdf")
    files = [make_native_pdf(tmp_path / f"{n}.pdf") for n in range(2)]
    records = batch.run_batch(plan(files), {"mode": "auto"}, workers=2)
    assert [r["method"] for r in records] == ["pdfplumber", "pdfplumber"]
    runner = batch._Batch({}, lambda *_: None, threading.Event(), None)
    import logging

    for _ in range(3):
        runner._relay_log(logging.LogRecord("pdf_to_word.backends", logging.WARNING, "", 0, "blocked", (), None))
    assert len([r for r in caplog.records if r.getMessage() == "blocked"]) == 1


def test_interrupt_exit_code(native_pdf, monkeypatch, capsys):
    def interrupted(*_a, **_k):
        raise KeyboardInterrupt

    monkeypatch.setattr(conv, "convert_pdf", interrupted)
    assert cli.main([str(native_pdf)]) == cli.EXIT_INTERRUPTED
    assert "Interrupted" in capsys.readouterr().err
