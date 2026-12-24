"""Batch conversion: expand inputs, plan outputs, convert each file in isolation.

* ``expand_inputs`` turns files, folders and glob patterns into a de-duplicated list.
* ``plan_outputs`` gives every source its own .docx path, so two PDFs with the same
  name never overwrite each other when they share an output folder.
* ``run_batch`` converts one by one in this process (``workers=1``) or in a bounded
  pool of processes. Processes, not threads: PDFium and MuPDF are not thread-safe.
  A failing PDF never stops the others; with several workers that includes a PDF
  that crashes its worker process.

Temp files cannot collide: ``fsutil.atomic_output`` creates each one exclusively
with a random name beside its own destination.
"""

from __future__ import annotations

import glob
import logging
import logging.handlers
import multiprocessing
import os
import signal
import sys
import threading
import warnings
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, wait
from concurrent.futures.process import BrokenProcessPool
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Callable, Iterable, Optional, Sequence, Union

from . import converter
from .fsutil import OutputExistsError, resolve_output_path

log = logging.getLogger(__name__)

PathLike = Union[str, Path]
MAX_WORKERS = 8  # each worker may hold 300 dpi pages and run its own Tesseract

OK, EXISTS, FAILED, CANCELLED = "ok", "exists", "failed", "cancelled"
# Names used in JSONL logs, shared with watch mode.
LOG_EVENTS = {OK: "converted", EXISTS: "skipped_exists", FAILED: "failed", CANCELLED: "cancelled"}

# on_event(kind, index, data): ("started", i, None), ("progress", i, (done, total)), ("result", i, record)
EventFn = Callable[[str, int, object], None]


@dataclass(frozen=True)
class BatchItem:
    index: int
    source: Path
    relative: Optional[Path] = None  # path inside the folder it was found in
    output: Optional[Path] = None
    error: Optional[str] = None  # known bad before conversion, e.g. an empty folder
    note: Optional[str] = None


# --------------------------------------------------------------------------- inputs
def is_pdf_name(name: str) -> bool:
    return name.lower().endswith(".pdf") and not name.startswith((".", "~$"))


def pdfs_in_folder(folder: Path, recursive: bool = False) -> list[Path]:
    """PDFs in ``folder``, sorted; hidden files/folders and ~$ lock files are ignored."""

    def on_error(exc: OSError) -> None:
        if Path(exc.filename or folder) == folder:
            raise exc
        log.warning("Skipping unreadable folder %s: %s", exc.filename, exc)

    found: list[Path] = []
    for root, dirs, files in os.walk(folder, onerror=on_error):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".")) if recursive else []
        found += [Path(root) / name for name in sorted(files, key=str.lower) if is_pdf_name(name)]
    return found


def expand_inputs(inputs: Iterable[PathLike], recursive: bool = False) -> list[BatchItem]:
    """Files, folders and glob patterns -> items in order, without repeats.

    An input that matches nothing becomes an item with ``error`` set, so it is
    reported as a failure while the rest of the batch carries on.
    """
    items: list[BatchItem] = []
    seen: set[str] = set()

    def add(source: Path, relative: Optional[Path] = None, error: Optional[str] = None) -> None:
        key = os.path.normcase(os.path.realpath(source))
        if key in seen:
            log.info("Ignoring repeated input %s", source)
            return
        seen.add(key)
        items.append(BatchItem(len(items), source, relative, error=error))

    for raw in inputs:
        path = Path(raw).expanduser()
        if path.is_dir():
            try:
                pdfs = pdfs_in_folder(path, recursive)
            except OSError as exc:
                add(path, error=f"Cannot read folder {path}: {exc}")
                continue
            if not pdfs:
                hint = "" if recursive else " (subfolders are only searched in recursive mode)"
                add(path, error=f"No PDF files found in {path}{hint}")
            for pdf in pdfs:
                add(pdf, pdf.relative_to(path))
        elif glob.has_magic(str(path)) and not path.exists():
            # cmd.exe and PowerShell pass patterns through unexpanded.
            found = (Path(p) for p in glob.glob(str(path), recursive=True))
            matches = sorted(p for p in found if is_pdf_name(p.name) and p.is_file())
            if not matches:
                add(path, error=f"No PDF files match {path}")
            for pdf in matches:
                add(pdf)
        else:
            add(path)  # missing files are reported by the converter
    return items


# --------------------------------------------------------------------------- outputs
def plan_outputs(
    items: Sequence[BatchItem],
    output_dir: Optional[PathLike] = None,
    output: Optional[PathLike] = None,
) -> list[BatchItem]:
    """Give every item a unique .docx path.

    ``output_dir``: folder for all results; the subfolders of a folder input are kept.
    ``output``: explicit file or folder for a single input. Neither: beside each PDF.
    When two sources want the same name, the first keeps it and later ones become
    ``name (2).docx``, ``name (3).docx``... The result depends only on the input list.
    """
    wanted: dict[int, Path] = {}
    for item in items:
        if item.error:
            continue
        if output_dir is not None:
            parent = item.relative.parent if item.relative else Path()
            wanted[item.index] = Path(output_dir).expanduser() / parent / (item.source.stem + ".docx")
        else:
            wanted[item.index] = resolve_output_path(item.source, output)

    def key(path: Path) -> str:
        return os.path.abspath(path).casefold()  # Windows and macOS ignore case

    natural = {key(p) for p in wanted.values()}
    claimed: set[str] = set()
    planned: list[BatchItem] = []
    for item in items:
        dest = wanted.get(item.index)
        if dest is None:
            planned.append(item)
            continue
        note = None
        if key(dest) in claimed:
            first, n = dest, 2
            while key(dest) in claimed or key(dest) in natural:
                dest = first.with_name(f"{first.stem} ({n}).docx")
                n += 1
            note = f"another input also maps to {first.name}; using {dest.name}"
        claimed.add(key(dest))
        planned.append(replace(item, output=dest, note=note))
    return planned


# --------------------------------------------------------------------------- one file
def _problem(item: BatchItem, status: str, error: str) -> dict:
    return {
        "status": status,
        "source": str(item.source),
        "output": str(item.output) if item.output else None,
        "error": error,
    }


def convert_item(item: BatchItem, options: dict, progress=None, convert: Optional[Callable] = None) -> dict:
    """Convert one item and return its JSON-ready record. Never raises for a bad file."""
    if item.error:
        return _problem(item, FAILED, item.error)
    try:
        result = (convert or converter.convert_pdf)(item.source, item.output, progress=progress, **options)
    except OutputExistsError as exc:
        return _problem(item, EXISTS, str(exc))
    except converter.ConversionError as exc:
        return _problem(item, FAILED, str(exc))
    except Exception as exc:
        log.debug("Unexpected failure for %s", item.source, exc_info=True)
        return _problem(item, FAILED, f"Unexpected error: {type(exc).__name__}: {exc}")
    record = {"status": OK, **result.to_dict()}
    if item.note:
        record["warnings"] = [*record["warnings"], item.note]
    return record


# --------------------------------------------------------------------------- worker process
_channel = None


def ensure_streams() -> None:
    """A windowed exe has no stdout/stderr; use the null device so stray prints cannot crash it."""
    for name in ("stdout", "stderr"):
        if getattr(sys, name) is None:
            setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))


class _ForwardLogs(logging.handlers.QueueHandler):
    def enqueue(self, record: logging.LogRecord) -> None:
        self.queue.put(("log", -1, record))


def _init_worker(channel, root_level: int, package_level: int) -> None:
    global _channel
    _channel = channel
    signal.signal(signal.SIGINT, signal.SIG_IGN)  # the parent handles Ctrl+C; let this file finish
    ensure_streams()
    warnings.filterwarnings("ignore", category=FutureWarning, module=r"fitz(\..*)?")
    os.environ.setdefault("OMP_THREAD_LIMIT", "1")  # one Tesseract thread per worker, no oversubscription
    # A root handler must exist before pdf2docx is imported (it calls logging.basicConfig).
    root = logging.getLogger()
    root.handlers[:] = [_ForwardLogs(channel)]
    root.setLevel(root_level)
    logging.getLogger("pdf_to_word").setLevel(package_level)


def _work(item: BatchItem, options: dict, convert: Optional[Callable]) -> dict:
    _channel.put(("started", item.index, None))

    def progress(done: int, total: int) -> None:
        _channel.put(("progress", item.index, (done, total)))

    return convert_item(item, options, progress, convert)


# --------------------------------------------------------------------------- batch
def effective_workers(requested: int, files: int) -> int:
    """Bound ``requested`` by the file count, the CPU count and MAX_WORKERS."""
    return max(1, min(requested, files, os.cpu_count() or 1, MAX_WORKERS))


def run_batch(
    items: Sequence[BatchItem],
    options: Optional[dict] = None,
    workers: int = 1,
    on_event: Optional[EventFn] = None,
    stop: Optional[threading.Event] = None,
    convert: Optional[Callable] = None,
) -> list[dict]:
    """Convert planned ``items``; returns one record per item, in input order.

    ``options`` are keyword arguments for ``convert_pdf``. Setting ``stop`` lets
    running files finish and marks the rest cancelled. Ctrl+C raises
    KeyboardInterrupt (after running workers have finished their file).
    ``convert`` replaces ``convert_pdf``; with several workers it must be
    importable by name.
    """
    batch = _Batch(options or {}, on_event or (lambda *_: None), stop or threading.Event(), convert)
    workers = effective_workers(workers, len(items))
    if workers == 1:
        batch.sequential(items)
    else:
        batch.parallel(items, workers)
    return [batch.records[item.index] for item in items]


class _Batch:
    def __init__(self, options: dict, emit: EventFn, stop: threading.Event, convert: Optional[Callable]):
        self.options, self.emit, self.stop, self.convert = options, emit, stop, convert
        self.records: dict[int, dict] = {}
        self._backend_logs: set[str] = set()

    def finish(self, item: BatchItem, record: dict) -> None:
        self.records[item.index] = record
        self.emit("result", item.index, record)

    def cancel(self, item: BatchItem) -> None:
        self.finish(item, _problem(item, CANCELLED, f"Cancelled before it started: {item.source}"))

    def sequential(self, items: Sequence[BatchItem]) -> None:
        for item in items:
            if self.stop.is_set():
                self.cancel(item)
                continue
            self.emit("started", item.index, None)

            def progress(done: int, total: int, index: int = item.index) -> None:
                self.emit("progress", index, (done, total))

            self.finish(item, convert_item(item, self.options, progress, self.convert))

    def parallel(self, items: Sequence[BatchItem], workers: int) -> None:
        todo = list(items)
        while todo:
            started = self._pool_pass(todo, workers)
            left = [i for i in todo if i.index not in self.records]
            suspects = [i for i in left if i.index in started]
            if len(left) == len(todo) and not suspects:
                log.warning("Worker processes could not start; converting one file at a time")
                self.sequential(left)
                return
            # A worker died (native crash). Re-run whatever was in flight alone to find the culprit.
            for item in suspects:
                if self.stop.is_set():
                    self.cancel(item)
                    continue
                self._pool_pass([item], 1)
                if item.index not in self.records:
                    self.finish(item, _problem(item, FAILED, f"The converter process crashed on {item.source}"))
            todo = [i for i in left if i.index not in self.records]

    def _pool_pass(self, items: Sequence[BatchItem], workers: int) -> set[int]:
        """Run ``items`` in one pool. Items without a record afterwards were lost to a
        broken pool. Returns the indexes that had started."""
        started: set[int] = set()
        ctx = multiprocessing.get_context("spawn")  # same on every OS; never forks native library state
        channel = ctx.SimpleQueue()  # writes synchronously, so "started" survives a crash

        def drain() -> None:
            while not channel.empty():
                kind, index, data = channel.get()
                if kind == "log":
                    self._relay_log(data)
                    continue
                if kind == "started":
                    started.add(index)
                self.emit(kind, index, data)

        levels = (logging.getLogger().getEffectiveLevel(), logging.getLogger("pdf_to_word").getEffectiveLevel())
        interrupted = False
        pool = ProcessPoolExecutor(workers, mp_context=ctx, initializer=_init_worker, initargs=(channel, *levels))
        futures: dict = {}
        try:
            try:
                for item in items:
                    futures[pool.submit(_work, item, self.options, self.convert)] = item
            except (BrokenProcessPool, OSError) as exc:  # OSError: process creation refused
                log.debug("Could not submit to the worker pool: %s", exc)
            pending = set(futures)
            while pending:
                try:
                    done, pending = wait(pending, timeout=0.1, return_when=FIRST_COMPLETED)
                    drain()
                    for future in done:
                        self._collect(futures[future], future)
                    if interrupted or self.stop.is_set():
                        for future in pending:
                            future.cancel()
                except KeyboardInterrupt:
                    interrupted = True  # keep draining so running workers can finish cleanly
            drain()
        finally:
            pool.shutdown(wait=True, cancel_futures=True)
            channel.close()
        if interrupted:
            raise KeyboardInterrupt
        return started

    def _collect(self, item: BatchItem, future) -> None:
        if future.cancelled():
            self.cancel(item)
            return
        exc = future.exception()
        if isinstance(exc, BrokenProcessPool):
            return  # parallel() decides whether this file is to blame
        if exc is not None:
            self.finish(item, _problem(item, FAILED, f"Unexpected error: {type(exc).__name__}: {exc}"))
            return
        self.finish(item, future.result())

    def _relay_log(self, record: logging.LogRecord) -> None:
        if record.name == "pdf_to_word.backends":  # every worker probes; report a blocked DLL once
            if record.getMessage() in self._backend_logs:
                return
            self._backend_logs.add(record.getMessage())
        logging.getLogger(record.name).handle(record)


# --------------------------------------------------------------------------- summary
def summarise(records: Sequence[dict]) -> dict:
    counts = {status: sum(r["status"] == status for r in records) for status in (OK, EXISTS, FAILED, CANCELLED)}
    return {"total": len(records), **counts}


def summary_text(records: Sequence[dict]) -> str:
    s = summarise(records)
    parts = [f"{s[OK]} of {s['total']} converted"]
    for status, label in ((EXISTS, "skipped (output exists)"), (FAILED, "failed"), (CANCELLED, "cancelled")):
        if s[status]:
            parts.append(f"{s[status]} {label}")
    return ", ".join(parts)


def log_entry(record: dict) -> dict:
    """Record -> JSONL entry with the same field names watch mode writes."""
    entry = {"event": LOG_EVENTS[record["status"]], "source": record["source"], "output": record["output"]}
    if record["status"] != OK:
        return {**entry, "error": record["error"]}
    return {
        **entry,
        "method": record["method"],
        "fallback_reason": record["fallback_reason"],
        "pages": record["page_count"],
        "text_chars": record["text_chars"],
        "duration_s": record["duration_s"],
        "warnings": record["warnings"],
    }
