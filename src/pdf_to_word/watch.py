"""Watch-folder mode: poll a directory and convert PDFs once they stop changing.

* Stability: a PDF is converted only after its size and mtime have stayed the
  same across ``stable_polls`` consecutive polls and it can be opened for reading
  (so half-copied or still-downloading files are left alone).
* Deduplication: each PDF's SHA-256 is recorded; identical content is converted
  once, whatever the file is called. State is rebuilt from the JSONL log on start.
* Log: one JSON object per line, appended and fsynced.

Polling (rather than OS file events) keeps behaviour identical on Windows,
macOS, Linux, network shares and synced folders.
"""

from __future__ import annotations

import json
import logging
import os
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterator, Optional

from .converter import convert_pdf
from .fsutil import OutputExistsError, append_jsonl, sha256_file
from .ocr import OCROptions

log = logging.getLogger(__name__)

STATE_DIRNAME = ".pdf-to-word"
LOG_FILENAME = "conversions.jsonl"


@dataclass
class _Pending:
    signature: tuple[int, int]  # (size, mtime_ns)
    stable_count: int = 1


@dataclass
class WatchConfig:
    directory: Path
    output_dir: Optional[Path] = None
    mode: str = "auto"
    overwrite: bool = False
    ocr_options: OCROptions = field(default_factory=OCROptions)
    password: Optional[str] = None
    interval: float = 2.0
    stable_polls: int = 3
    recursive: bool = False
    log_path: Optional[Path] = None


class Watcher:
    def __init__(self, config: WatchConfig, converter: Callable = convert_pdf):
        self.cfg = config
        self.directory = Path(config.directory).expanduser().resolve()
        if not self.directory.is_dir():
            raise NotADirectoryError(f"Watch directory not found: {self.directory}")
        self.output_dir = Path(config.output_dir).expanduser().resolve() if config.output_dir else None
        self.log_path = (
            Path(config.log_path).expanduser().resolve()
            if config.log_path
            else self.directory / STATE_DIRNAME / LOG_FILENAME
        )
        self.stable_polls = max(1, int(config.stable_polls))
        self._convert = converter
        self._pending: dict[Path, _Pending] = {}
        self._handled: dict[Path, tuple[int, int]] = {}
        self.known_hashes: dict[str, str] = {}
        self._known_sources: set[tuple[str, str]] = set()
        self._failed_hashes: set[str] = set()
        self._load_log()

    # ---- log ---------------------------------------------------------------
    def _load_log(self) -> None:
        if not self.log_path.exists():
            return
        with open(self.log_path, "r", encoding="utf-8") as fh:
            for line_no, line in enumerate(fh, 1):
                line = line.strip()
                if not line:
                    continue
                try:
                    entry = json.loads(line)
                except json.JSONDecodeError:
                    log.warning("Ignoring malformed log line %d in %s", line_no, self.log_path)
                    continue
                sha = entry.get("sha256")
                if sha and entry.get("event") in ("converted", "duplicate"):
                    if entry.get("event") == "converted":
                        self.known_hashes[sha] = entry.get("output", "")
                    self._known_sources.add((sha, entry.get("source", "")))
        log.info("Loaded %d known PDF hashes from %s", len(self.known_hashes), self.log_path)

    def _write_log(self, entry: dict) -> None:
        append_jsonl(self.log_path, entry)

    # ---- scanning ----------------------------------------------------------
    def _iter_pdfs(self) -> Iterator[Path]:
        state_dir = self.log_path.parent
        walker = os.walk(self.directory) if self.cfg.recursive else [(str(self.directory), [], os.listdir(self.directory))]
        for root, dirs, files in walker:
            root_path = Path(root)
            dirs[:] = [d for d in dirs if not d.startswith(".") and (root_path / d) != state_dir]
            if self.output_dir:
                dirs[:] = [d for d in dirs if (root_path / d).resolve() != self.output_dir]
            for name in files:
                if name.startswith((".", "~$")) or not name.lower().endswith(".pdf"):
                    continue
                p = root_path / name
                if p.is_file():
                    yield p

    def _output_for(self, pdf: Path) -> Path:
        if self.output_dir is None:
            return pdf.with_suffix(".docx")
        rel = pdf.relative_to(self.directory)
        return (self.output_dir / rel).with_suffix(".docx")

    @staticmethod
    def _readable(path: Path) -> bool:
        try:
            with open(path, "rb") as fh:
                fh.read(1)
            return True
        except OSError:
            return False

    def poll(self) -> list[dict]:
        """Run one scan. Returns the log entries written during it."""
        written: list[dict] = []
        seen_now: set[Path] = set()
        for pdf in self._iter_pdfs():
            seen_now.add(pdf)
            try:
                st = pdf.stat()
            except OSError:
                continue
            sig = (st.st_size, st.st_mtime_ns)
            if self._handled.get(pdf) == sig:
                continue
            pending = self._pending.get(pdf)
            if pending is None or pending.signature != sig:
                self._pending[pdf] = _Pending(sig)
                pending = self._pending[pdf]
            else:
                pending.stable_count += 1
            if st.st_size == 0 or pending.stable_count < self.stable_polls or not self._readable(pdf):
                continue
            del self._pending[pdf]
            self._handled[pdf] = sig
            entry = self._process(pdf)
            if entry:
                written.append(entry)
        for gone in set(self._pending) - seen_now:
            del self._pending[gone]
        for gone in set(self._handled) - seen_now:
            del self._handled[gone]
        return written

    def _process(self, pdf: Path) -> Optional[dict]:
        try:
            sha = sha256_file(pdf)
        except OSError as exc:
            log.warning("Cannot hash %s: %s", pdf, exc)
            self._handled.pop(pdf, None)  # retry next poll
            return None

        base = {"source": str(pdf), "sha256": sha}
        if (sha, str(pdf)) in self._known_sources:
            return None  # this exact file was already handled in an earlier run
        if sha in self.known_hashes:
            entry = {**base, "event": "duplicate", "output": self.known_hashes[sha]}
            log.info("Skip %s: same content already converted to %s", pdf.name, self.known_hashes[sha])
            self._known_sources.add((sha, str(pdf)))
            self._write_log(entry)
            return entry
        if sha in self._failed_hashes:
            return None

        out = self._output_for(pdf)
        try:
            result = self._convert(
                pdf,
                out,
                mode=self.cfg.mode,
                overwrite=self.cfg.overwrite,
                ocr_options=self.cfg.ocr_options,
                password=self.cfg.password,
            )
        except OutputExistsError:
            entry = {**base, "event": "skipped_exists", "output": str(out)}
            log.info("Skip %s: %s already exists (use --overwrite)", pdf.name, out)
        except Exception as exc:  # one bad file (ConversionError or worse) must not stop the watcher
            self._failed_hashes.add(sha)
            entry = {**base, "event": "failed", "output": str(out), "error": str(exc)}
            log.error("Failed %s: %s", pdf.name, exc)
        else:
            self.known_hashes[sha] = result.output
            self._known_sources.add((sha, str(pdf)))
            entry = {
                **base,
                "event": "converted",
                "output": result.output,
                "method": result.method,
                "fallback_reason": result.fallback_reason,
                "pages": result.page_count,
                "text_chars": result.text_chars,
                "duration_s": result.duration_s,
                "warnings": result.warnings,
            }
            log.info("Converted %s -> %s (%s)", pdf.name, result.output, result.method)
        self._write_log(entry)
        return entry

    # ---- loop --------------------------------------------------------------
    def run(self, stop: Optional[threading.Event] = None, max_polls: Optional[int] = None) -> int:
        """Poll until ``stop`` is set or ``max_polls`` scans have run. Returns entries written."""
        stop = stop or threading.Event()
        polls = written = 0
        log.info(
            "Watching %s every %.1fs (stable after %d polls); log: %s",
            self.directory, self.cfg.interval, self.stable_polls, self.log_path,
        )
        while not stop.is_set():
            written += len(self.poll())
            polls += 1
            if max_polls is not None and polls >= max_polls:
                break
            stop.wait(self.cfg.interval)
        return written

    def run_once(self) -> int:
        """Convert everything currently stable, then return (for cron / Task Scheduler)."""
        return self.run(max_polls=self.stable_polls)
