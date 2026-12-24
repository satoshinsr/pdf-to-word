"""Command-line interface.

    pdf-to-word INPUT [MORE ...] [-o OUT | --output-dir DIR] [--workers N] [--overwrite]
                (INPUT: a PDF, a folder, or a pattern such as scans/*.pdf)
    pdf-to-word --watch DIR [--output-dir DIR] [--once] [--recursive]
    pdf-to-word doctor [--json]
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
import threading
import warnings
from pathlib import Path
from typing import Optional, Sequence

from . import __version__

EXIT_OK = 0
EXIT_FAILED = 1
EXIT_USAGE = 2
EXIT_EXISTS = 3
EXIT_INTERRUPTED = 130

ENV_PASSWORD = "PDF_TO_WORD_PASSWORD"


def _setup_logging(verbosity: int) -> None:
    # Configure the root logger before pdf2docx is imported: it calls
    # logging.basicConfig() at import time, which is a no-op once we have a handler.
    level = logging.WARNING if verbosity < 0 else logging.INFO if verbosity == 0 else logging.DEBUG
    logging.basicConfig(
        level=logging.DEBUG if verbosity >= 2 else logging.WARNING,
        format="%(asctime)s %(levelname)-7s %(message)s" if verbosity >= 1 else "%(levelname)s: %(message)s",
        datefmt="%H:%M:%S",
        force=True,
    )
    logging.getLogger("pdf_to_word").setLevel(level)


def _add_common(p: argparse.ArgumentParser) -> None:
    ocr = p.add_argument_group("OCR options")
    ocr.add_argument("--lang", default="eng", help="Tesseract language(s), e.g. eng, deu, eng+fra (default: eng)")
    ocr.add_argument("--dpi", type=int, default=300, help="Render resolution for OCR (default: 300)")
    ocr.add_argument(
        "--tesseract-cmd",
        default=None,
        help="Path to the tesseract executable (or set PDF_TO_WORD_TESSERACT_CMD)",
    )
    ocr.add_argument(
        "--poppler-path",
        default=None,
        help="Folder containing pdftoppm/pdfinfo (or set PDF_TO_WORD_POPPLER_PATH)",
    )
    ocr.add_argument("--psm", type=int, default=None, help="Tesseract page segmentation mode (advanced)")
    ocr.add_argument(
        "--ocr-flat",
        action="store_true",
        help="Plain OCR text instead of layout reconstruction (columns, headings, tables)",
    )
    out = p.add_argument_group("logging")
    out.add_argument("-v", "--verbose", action="count", default=0, help="More output (-vv for debug)")
    out.add_argument("-q", "--quiet", action="store_true", help="Errors and warnings only")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf-to-word",
        description=(
            "Convert PDFs (native text or scanned) into editable .docx files. "
            "Run `pdf-to-word doctor` to check dependencies."
        ),
        epilog=(
            "Exit codes: 0 all converted, 1 at least one file failed (the rest are still converted), "
            "2 usage error, 3 nothing failed but some outputs already exist (use --overwrite)."
        ),
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    p.add_argument("inputs", nargs="*", type=Path, metavar="INPUT", help="PDF files, folders or patterns (*.pdf)")
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output .docx path, or a directory (default: next to the PDF, same name)",
    )
    p.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Folder for all .docx files, created if needed (default: beside each PDF)",
    )
    p.add_argument("--recursive", action="store_true", help="Include subfolders of folder inputs or of --watch DIR")
    p.add_argument(
        "--workers",
        type=int,
        default=1,
        metavar="N",
        help="Convert up to N files at once in separate processes (default: 1; at most 8 or the CPU count)",
    )
    p.add_argument(
        "--log",
        type=Path,
        default=None,
        help="Append one JSON line per file to this log (--watch default: DIR/.pdf-to-word/conversions.jsonl)",
    )
    p.add_argument(
        "--mode",
        choices=("auto", "native", "layout", "ocr"),
        default="auto",
        help=(
            "auto (default): pdf2docx, else pdfplumber layout, OCR for scans | "
            "native: digital backends only | layout: pdfplumber only (policy-safe) | ocr: OCR only"
        ),
    )
    p.add_argument("--overwrite", action="store_true", help="Replace an existing .docx")
    p.add_argument(
        "--password",
        default=None,
        help=f"Password for encrypted PDFs (safer: set {ENV_PASSWORD})",
    )
    p.add_argument("--json", action="store_true", help="Print one JSON object per file on stdout")

    w = p.add_argument_group("watch-folder mode")
    w.add_argument("--watch", type=Path, metavar="DIR", default=None, help="Watch DIR and convert new PDFs")
    w.add_argument("--interval", type=float, default=2.0, help="Seconds between scans (default: 2)")
    w.add_argument(
        "--stable-polls",
        type=int,
        default=3,
        help="Scans a file must stay unchanged before converting (default: 3)",
    )
    w.add_argument("--once", action="store_true", help="Convert what is there now, then exit")
    _add_common(p)
    return p


def build_doctor_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pdf-to-word doctor", description="Check dependencies and print install hints.")
    p.add_argument("--json", action="store_true", help="Machine-readable output")
    p.add_argument("--lang", default="eng", help="Tesseract language(s) to verify (default: eng)")
    p.add_argument("--tesseract-cmd", default=None)
    p.add_argument("--poppler-path", default=None)
    return p


def _ocr_options(args: argparse.Namespace, password: Optional[str]):
    from .ocr import OCROptions

    config = f"--psm {args.psm}" if args.psm is not None else ""
    return OCROptions(
        lang=args.lang,
        dpi=args.dpi,
        tesseract_cmd=args.tesseract_cmd,
        poppler_path=args.poppler_path,
        password=password,
        tesseract_config=config,
        layout=not args.ocr_flat,
    )


def _run_doctor(argv: Sequence[str]) -> int:
    from .doctor import doctor

    args = build_doctor_parser().parse_args(argv)
    return doctor(args.tesseract_cmd, args.poppler_path, args.lang, as_json=args.json)


def _run_convert(args: argparse.Namespace, parser: argparse.ArgumentParser) -> int:
    from . import batch
    from .fsutil import append_jsonl

    if args.output is not None and args.output_dir is not None:
        parser.error("give either -o/--output or --output-dir, not both")
    items = batch.expand_inputs(args.inputs, recursive=args.recursive)
    several = len(args.inputs) > 1 or any(item.source != args.inputs[0].expanduser() for item in items)
    output, output_dir = args.output, args.output_dir
    if several and output is not None:
        if output.suffix.lower() == ".docx":
            parser.error("with several inputs, -o/--output must be a directory")
        output, output_dir = None, output
    items = batch.plan_outputs(items, output_dir=output_dir, output=output)

    log_path = args.log.expanduser() if args.log is not None else None
    try:
        if output_dir is not None:
            output_dir.expanduser().mkdir(parents=True, exist_ok=True)
        if log_path is not None:
            log_path.parent.mkdir(parents=True, exist_ok=True)
            log_path.open("a", encoding="utf-8").close()
    except OSError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_USAGE

    log = logging.getLogger("pdf_to_word")

    def write_log(entry: dict) -> None:
        if log_path is None:
            return
        try:
            append_jsonl(log_path, entry)
        except OSError as exc:  # a full disk or locked log must not stop the conversions
            log.warning("Cannot write log %s: %s", log_path, exc)

    password = args.password or os.environ.get(ENV_PASSWORD)
    options = dict(
        mode=args.mode, overwrite=args.overwrite, ocr_options=_ocr_options(args, password), password=password
    )
    workers = batch.effective_workers(args.workers, len(items))
    if workers < min(args.workers, len(items)):
        log.warning("Using %d workers (the limit on this PC) instead of %d", workers, args.workers)
    names = {item.index: item.source.name for item in items}
    for item in items:
        if item.note:
            log.warning("%s: %s", item.source, item.note)

    def on_event(kind: str, index: int, data) -> None:
        if kind == "progress":
            log.info("OCR %s: page %d/%d", names[index], *data)
        elif kind == "result":
            _report(args, data)
            write_log(batch.log_entry(data))

    try:
        records = batch.run_batch(items, options, workers=workers, on_event=on_event)
    except KeyboardInterrupt:
        print("\nInterrupted; files already converted were kept.", file=sys.stderr)
        return EXIT_INTERRUPTED
    write_log({"event": "batch_summary", **batch.summarise(records)})
    if len(records) > 1 and not args.quiet:
        # with --json, stdout stays one object per file
        print(batch.summary_text(records), file=sys.stderr if args.json else sys.stdout)
    statuses = {r["status"] for r in records}
    if batch.FAILED in statuses:
        return EXIT_FAILED
    return EXIT_EXISTS if batch.EXISTS in statuses else EXIT_OK


def _report(args: argparse.Namespace, payload: dict) -> None:
    if args.json:
        print(json.dumps(payload, ensure_ascii=False), flush=True)
        return
    if payload["status"] != "ok":
        where = "" if Path(payload["source"]).name in payload["error"] else f"{payload['source']}: "
        print(f"error: {where}{payload['error']}", file=sys.stderr, flush=True)
        return
    how = payload["method"]
    if payload.get("fallback_reason"):
        how += f" (fallback: {payload['fallback_reason']})"
    if not args.quiet:
        print(f"{payload['source']} -> {payload['output']}  [{how}, {payload['duration_s']}s]", flush=True)


def _run_watch(args: argparse.Namespace) -> int:
    from .watch import WatchConfig, Watcher

    password = args.password or os.environ.get(ENV_PASSWORD)
    cfg = WatchConfig(
        directory=args.watch,
        output_dir=args.output_dir,
        mode=args.mode,
        overwrite=args.overwrite,
        ocr_options=_ocr_options(args, password),
        password=password,
        interval=args.interval,
        stable_polls=args.stable_polls,
        recursive=args.recursive,
        log_path=args.log,
    )
    try:
        watcher = Watcher(cfg)
    except NotADirectoryError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_USAGE
    if args.once:
        watcher.run_once()
        return EXIT_OK
    stop = threading.Event()
    if not args.quiet:
        print(f"Watching {watcher.directory} (Ctrl+C to stop). Log: {watcher.log_path}", file=sys.stderr)
    try:
        watcher.run(stop)
    except KeyboardInterrupt:
        stop.set()
        print("\nStopped.", file=sys.stderr)
    return EXIT_OK


def main(argv: Optional[Sequence[str]] = None) -> int:
    # pdf2docx imports the deprecated `fitz` alias; hide that noise from end users.
    warnings.filterwarnings("ignore", category=FutureWarning, module=r"fitz(\..*)?")
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == "doctor":
        return _run_doctor(argv[1:])

    parser = build_parser()
    args = parser.parse_args(argv)
    _setup_logging(-1 if args.quiet else args.verbose)

    if args.interval <= 0 or args.stable_polls < 1 or args.dpi < 50:
        parser.error("--interval must be > 0, --stable-polls >= 1 and --dpi >= 50")
    if args.workers < 1:
        parser.error("--workers must be at least 1")
    if args.watch is not None:
        if args.workers > 1:
            parser.error("--workers does not apply to --watch, which converts one file at a time")
        if args.inputs:
            parser.error("give either INPUT files or --watch DIR, not both")
        if args.output is not None:
            parser.error("use --output-dir with --watch")
        return _run_watch(args)
    if not args.inputs:
        parser.print_help(sys.stderr)
        return EXIT_USAGE
    return _run_convert(args, parser)


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
