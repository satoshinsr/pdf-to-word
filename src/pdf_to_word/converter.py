"""Conversion orchestration.

Modes:
  auto    text-layer check, then pdf2docx -> pdfplumber layout -> OCR. OCR runs for
          scanned/image-only PDFs, or as a last resort when no digital backend can read the file.
  native  digital backends only: pdf2docx, or pdfplumber when pdf2docx is unavailable/blocked
  layout  pdfplumber + python-docx only (policy-safe, no PyMuPDF)
  ocr     OCR only
"""

from __future__ import annotations

import logging
import time
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable, Optional, Union

from . import backends
from .analysis import NoAnalyserError, PasswordProtectedError, TextLayerReport, analyse_text_layer, docx_text_chars
from .fsutil import OutputExistsError, atomic_output, resolve_output_path, same_file
from .native import BackendUnavailableError, convert_native
from .ocr import OCRDependencyError, OCROptions, ProgressFn, check_ocr_available, convert_ocr
from .plumber import convert_plumber

log = logging.getLogger(__name__)

MODES = ("auto", "native", "layout", "ocr")
DIGITAL = ("pdf2docx", "pdfplumber")

# A digital backend's result is rejected when it keeps less than this share of
# the characters found in the PDF's text layer.
MIN_NATIVE_TEXT_RATIO = 0.10


class ConversionError(RuntimeError):
    """The PDF could not be converted. The message is meant for end users."""


@dataclass
class ConversionResult:
    source: str
    output: str
    mode: str
    method: str  # "pdf2docx", "pdfplumber" or "ocr"
    fallback_reason: Optional[str] = None
    page_count: Optional[int] = None
    text_chars: int = 0
    duration_s: float = 0.0
    warnings: list[str] = field(default_factory=list)
    details: dict = field(default_factory=dict)  # backend counts: images, tables, ocr_regions, ...

    def to_dict(self) -> dict:
        return asdict(self)


def _check_input(pdf_path: Path) -> None:
    if not pdf_path.exists():
        raise ConversionError(f"Input not found: {pdf_path}")
    if not pdf_path.is_file():
        raise ConversionError(f"Input is not a file: {pdf_path}")
    try:
        with open(pdf_path, "rb") as fh:
            head = fh.read(1024)
    except OSError as exc:
        raise ConversionError(f"Cannot read {pdf_path}: {exc}") from exc
    if b"%PDF-" not in head:
        raise ConversionError(f"Not a PDF file (missing %PDF header): {pdf_path}")


def digital_backends() -> list[str]:
    """Digital backends usable on this machine, best first. Probes are cached per run."""
    return [name for name in DIGITAL if backends.available(name)]


def select_auto_backend() -> str:
    """What auto mode will use for a digital PDF on this machine (shown by doctor)."""
    names = digital_backends()
    return names[0] if names else "ocr"


def convert_pdf(
    pdf_path: Union[str, Path],
    output: Union[str, Path, None] = None,
    mode: str = "auto",
    overwrite: bool = False,
    ocr_options: Optional[OCROptions] = None,
    password: Optional[str] = None,
    progress: Optional[ProgressFn] = None,
) -> ConversionResult:
    """Convert one PDF to .docx. The source PDF is only ever opened for reading.

    Raises ConversionError (bad input, conversion failed, missing dependency) or
    OutputExistsError (target exists and ``overwrite`` is False).
    """
    if mode not in MODES:
        raise ValueError(f"mode must be one of {MODES}, got {mode!r}")
    started = time.monotonic()
    src = Path(pdf_path).expanduser()
    _check_input(src)
    dest = resolve_output_path(src, output)
    if same_file(src, dest):
        raise ConversionError("Output path is the same as the input PDF; refusing to overwrite the source")
    if dest.exists() and not overwrite:
        raise OutputExistsError(f"Output already exists: {dest} (use --overwrite to replace it)")

    opts = ocr_options or OCROptions()
    if password and not opts.password:
        opts.password = password

    result = ConversionResult(source=str(src), output=str(dest), mode=mode, method=mode)

    report: Optional[TextLayerReport] = None
    if mode != "ocr":
        try:
            report = analyse_text_layer(src, password=password)
            result.page_count = report.page_count
        except PasswordProtectedError as exc:
            raise ConversionError(str(exc)) from exc
        except NoAnalyserError as exc:
            result.warnings.append(f"text-layer check skipped: {exc}")
        except Exception as exc:
            # A damaged PDF may still convert with another engine. Machine-level
            # (policy/DLL) failures are never blamed on the PDF.
            log.debug("Text-layer analysis failed: %s", exc, exc_info=True)
            if not backends.is_native_load_failure(exc):
                result.warnings.append(f"text-layer check failed: {exc}")
        if report is not None and report.page_count == 0:
            raise ConversionError(f"PDF has no pages: {src}")

    try:
        with atomic_output(dest, overwrite=overwrite) as tmp:
            if mode == "ocr":
                _run_ocr(src, tmp, opts, progress, result)
            elif mode in ("native", "layout"):
                order = ["pdfplumber"] if mode == "layout" else list(DIGITAL)
                # --mode native never runs OCR; --mode layout may OCR scanned regions on a page
                reasons = _run_digital(src, tmp, password, order, report, result, opts if mode == "layout" else None)
                if result.method not in DIGITAL:
                    raise ConversionError("no digital backend could convert this PDF: " + "; ".join(reasons))
                if _text_shortfall(result.text_chars, report):
                    result.fallback_reason = "; ".join(reasons) or None
                if result.text_chars == 0:
                    result.warnings.append("no text extracted; the PDF may be scanned, try --mode ocr")
            else:
                _run_auto(src, tmp, opts, password, progress, report, result)
    except (OutputExistsError, ConversionError):
        raise
    except PasswordProtectedError as exc:
        raise ConversionError(str(exc)) from exc
    except OCRDependencyError as exc:
        raise ConversionError(str(exc)) from exc
    except Exception as exc:
        raise ConversionError(f"Conversion failed for {src}: {exc}") from exc

    if report is not None and report.is_mixed and result.method == "pdfplumber" and result.details.get("ocr_unavailable"):
        result.warnings.append(
            f"pages {_fmt_pages(report.pages_without_text)} are scans; they were kept as pictures because OCR "
            "is not installed (run `pdf-to-word doctor`)"
        )
    if report is not None and report.is_mixed and result.method == "pdf2docx":
        how = " and were kept as images"
        result.warnings.append(
            f"pages {_fmt_pages(report.pages_without_text)} have no text layer{how}; "
            "use --mode ocr to make them editable"
        )
    result.duration_s = round(time.monotonic() - started, 3)
    for w in result.warnings:
        log.warning("%s: %s", src.name, w)
    return result


def _engine(name: str) -> Callable:
    # Resolved at call time so tests can monkeypatch convert_native / convert_plumber.
    return {"pdf2docx": convert_native, "pdfplumber": convert_plumber}[name]


def _call_engine(name: str, src: Path, tmp: Path, password: Optional[str], ocr_options: Optional[OCROptions]) -> dict:
    """ocr_options=None means: no OCR at all (scanned regions stay pictures)."""
    if name == "pdfplumber":
        out = _engine(name)(src, tmp, password=password, ocr_options=ocr_options)
    else:
        out = _engine(name)(src, tmp, password=password)
    return out if isinstance(out, dict) else {}


def _text_shortfall(chars: int, report: Optional[TextLayerReport]) -> Optional[str]:
    if chars == 0:
        return "produced no text"
    if report is not None and report.total_chars and chars < report.total_chars * MIN_NATIVE_TEXT_RATIO:
        return f"kept only {chars} of {report.total_chars} text characters"
    return None


def _run_digital(
    src: Path,
    tmp: Path,
    password: Optional[str],
    order: list[str],
    report: Optional[TextLayerReport],
    result: ConversionResult,
    ocr_options: Optional[OCROptions] = None,
) -> list[str]:
    """Try digital backends in ``order`` until one gives enough text.

    Leaves the best output found in ``tmp`` and records it in ``result`` (method
    stays unchanged if nothing ran). Returns why each earlier backend was skipped.
    """
    reasons: list[str] = []
    best: Optional[tuple] = None
    for name in order:
        status = backends.probe(name)
        if not status.available:
            reasons.append(f"{name} {status.describe()}")
            continue
        tmp.write_bytes(b"")
        try:
            details = _call_engine(name, src, tmp, password, ocr_options)
        except PasswordProtectedError:
            raise
        except BackendUnavailableError as exc:
            reasons.append(f"{name} {exc.status.describe()}")
            continue
        except Exception as exc:
            if backends.is_native_load_failure(exc):
                backends.mark_failed(name, exc)
                reasons.append(f"{name} {backends.probe(name).describe()}")
            else:
                log.debug("%s failed", name, exc_info=True)
                reasons.append(f"{name} failed: {exc}")
            continue
        chars = docx_text_chars(tmp)
        if best is None or chars > best[1]:
            best = (name, chars, tmp.read_bytes(), details)
        shortfall = _text_shortfall(chars, report)
        if shortfall is None:
            result.method, result.text_chars, result.details = name, chars, details
            if reasons:
                result.fallback_reason = "; ".join(reasons)
            return reasons
        reasons.append(f"{name} {shortfall}")
    if best is not None:
        result.method, result.text_chars, result.details = best[0], best[1], best[3]
        tmp.write_bytes(best[2])
    return reasons


def _run_ocr(
    src: Path, tmp: Path, opts: OCROptions, progress: Optional[ProgressFn], result: ConversionResult
) -> None:
    tmp.write_bytes(b"")  # discard any partial digital output
    convert_ocr(src, tmp, opts, progress)
    result.method = "ocr"
    result.text_chars = docx_text_chars(tmp)
    if result.text_chars == 0:
        result.warnings.append(
            f"OCR recognised no text; check the language (--lang, now {opts.lang!r}) or raise --dpi"
        )


def _run_auto(
    src: Path,
    tmp: Path,
    opts: OCROptions,
    password: Optional[str],
    progress: Optional[ProgressFn],
    report: Optional[TextLayerReport],
    result: ConversionResult,
) -> None:
    if report is not None and not report.has_usable_text:
        reason = f"no usable text layer ({report.pages_with_text}/{report.page_count} pages with text)"
        _ocr_or_fail(src, tmp, opts, progress, result, reason, keep_digital=False)
        return

    order = list(DIGITAL)
    if report is not None and report.is_mixed and _ocr_ready(opts):
        # Some pages (or regions) are scans: the layout backend keeps digital text and
        # OCRs only the scanned regions, where pdf2docx would leave them as pictures.
        order = ["pdfplumber", "pdf2docx"]
    reasons = _run_digital(src, tmp, password, order, report, result, opts)
    if result.method in DIGITAL and _text_shortfall(result.text_chars, report) is None:
        return  # fallback_reason already names any skipped backend

    # No digital backend delivered enough text: OCR is the last resort.
    reason = "; ".join(reasons) or "no digital backend available"
    keep = result.method in DIGITAL and result.text_chars > 0
    _ocr_or_fail(src, tmp, opts, progress, result, reason, keep_digital=keep)


def _ocr_ready(opts: OCROptions) -> bool:
    try:
        check_ocr_available(opts)
        return True
    except OCRDependencyError:
        return False


def _ocr_or_fail(
    src: Path,
    tmp: Path,
    opts: OCROptions,
    progress: Optional[ProgressFn],
    result: ConversionResult,
    reason: str,
    keep_digital: bool,
) -> None:
    try:
        check_ocr_available(opts)
    except OCRDependencyError as exc:
        if keep_digital:
            # Partial digital text beats nothing: keep it (already in tmp) and say why.
            result.warnings.append(f"{reason}; OCR fallback unavailable ({exc})")
            return
        raise ConversionError(f"{reason}, and OCR fallback is unavailable: {exc}") from exc
    log.info("%s: using OCR (%s)", src.name, reason)
    result.fallback_reason = reason
    _run_ocr(src, tmp, opts, progress, result)


def _fmt_pages(pages: list[int], limit: int = 10) -> str:
    shown = ", ".join(str(p) for p in pages[:limit])
    return shown + (f" (+{len(pages) - limit} more)" if len(pages) > limit else "")


__all__ = [
    "convert_pdf",
    "ConversionResult",
    "ConversionError",
    "OutputExistsError",
    "MODES",
    "select_auto_backend",
    "digital_backends",
]
