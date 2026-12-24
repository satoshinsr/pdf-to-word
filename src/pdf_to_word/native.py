"""Native (text-layer) conversion via pdf2docx, guarded against Application Control blocks."""

from __future__ import annotations

import logging
import warnings
from pathlib import Path
from typing import Optional

from . import backends

log = logging.getLogger(__name__)


class BackendUnavailableError(RuntimeError):
    """The backend cannot run on this machine (not installed, or blocked by policy)."""

    def __init__(self, status: "backends.BackendStatus"):
        super().__init__(f"{status.name} {status.describe()}" + (f": {status.detail}" if status.detail else ""))
        self.status = status


def owner_of_failure(exc: BaseException) -> str:
    """Which backend a native-load failure belongs to (PyMuPDF's DLLs vs pdf2docx's other deps)."""
    text = f"{exc!r} {exc.__cause__!r} {exc.__context__!r}".lower()
    return "pymupdf" if any(k in text for k in ("_extra", "mupdf", "fitz", "_mupdf")) else "pdf2docx"


def convert_native(pdf_path: Path, docx_path: Path, password: Optional[str] = None) -> None:
    """Convert ``pdf_path`` to ``docx_path`` with pdf2docx, preserving layout.

    Raises BackendUnavailableError (without retrying the import) when pdf2docx or
    PyMuPDF is missing or blocked on this machine. A DLL/policy failure raised
    during conversion is recorded so later files skip pdf2docx immediately.
    Other exceptions propagate; the caller decides on a fallback.
    """
    status = backends.probe("pdf2docx")
    if not status.available:
        raise BackendUnavailableError(status)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        from pdf2docx import Converter

    try:
        cv = Converter(str(pdf_path), password=password)
        try:
            cv.convert(str(docx_path))
        finally:
            cv.close()
    except Exception as exc:
        if backends.is_native_load_failure(exc):
            new = backends.mark_failed(owner_of_failure(exc), exc)
            raise BackendUnavailableError(backends.probe("pdf2docx") if new.name != "pdf2docx" else new) from exc
        raise
