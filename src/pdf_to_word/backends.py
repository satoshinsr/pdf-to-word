"""Probe optional native-extension backends once per run and remember the result.

On Windows 11 machines with WDAC / Smart App Control / AppLocker, importing a
compiled extension that the policy does not trust (for example PyMuPDF's
``_extra.pyd``) fails with an ImportError such as::

    DLL load failed while importing _extra: An Application Control policy has blocked this file.

Python does not cache failed imports, so every later ``import pymupdf`` retries
the DLL load and raises the same traceback again. This module imports each
backend at most once, classifies the failure, logs it once, and lets the rest
of the program route around it. A policy block is a property of the machine,
never of the PDF being converted.
"""

from __future__ import annotations

import importlib
import logging
import os
import re
import threading
import warnings
from dataclasses import dataclass
from typing import Callable, Optional

log = logging.getLogger(__name__)

# Backend states
OK = "ok"
MISSING = "missing"  # package not installed
BLOCKED = "blocked"  # Application Control / group policy refused the DLL
DLL_ERROR = "dll_error"  # other native-load failure (missing VC++ runtime, wrong arch, ...)
ERROR = "error"  # anything else raised during import
DISABLED = "disabled"  # switched off with PDF_TO_WORD_DISABLE_BACKENDS

# Comma-separated backends never to load, e.g. "pymupdf" on a WDAC PC: skipping the
# attempt also avoids a blocked-load event in the Code Integrity log on every run.
ENV_DISABLE = "PDF_TO_WORD_DISABLE_BACKENDS"

_POLICY_PATTERNS = re.compile(
    r"application control|smart app control|WinError 4551|WinError 1260|WinError 225|"
    r"blocked by (?:your )?(?:group |system administrator )?polic|"
    r"blocked this file|device guard|applocker",
    re.IGNORECASE,
)
_DLL_PATTERNS = re.compile(
    r"DLL load failed|cannot open shared object|image not found|Library not loaded|"
    r"WinError 126|WinError 193|specified module could not be found|%1 is not a valid Win32",
    re.IGNORECASE,
)


def classify_exception(exc: BaseException) -> str:
    """Map an exception raised while importing/using a native backend to a state."""
    chain: list[BaseException] = []
    cur: Optional[BaseException] = exc
    while cur is not None and cur not in chain:
        chain.append(cur)
        cur = cur.__cause__ or cur.__context__
    text = " | ".join(f"{type(e).__name__}: {e}" for e in chain)
    if _POLICY_PATTERNS.search(text):
        return BLOCKED
    if _DLL_PATTERNS.search(text):
        return DLL_ERROR
    if any(isinstance(e, ModuleNotFoundError) for e in chain):
        return MISSING
    return ERROR


def is_policy_block(exc: BaseException) -> bool:
    return classify_exception(exc) == BLOCKED


def is_native_load_failure(exc: BaseException) -> bool:
    """True for errors caused by the machine (policy or DLL load), not by the PDF."""
    return classify_exception(exc) in (BLOCKED, DLL_ERROR)


@dataclass
class BackendStatus:
    name: str
    state: str
    detail: Optional[str] = None
    version: Optional[str] = None

    @property
    def available(self) -> bool:
        return self.state == OK

    def describe(self) -> str:
        labels = {
            OK: "available",
            MISSING: "not installed",
            BLOCKED: "blocked by Windows Application Control policy",
            DLL_ERROR: "native library failed to load",
            ERROR: "import failed",
            DISABLED: f"disabled via {ENV_DISABLE}",
        }
        return labels.get(self.state, self.state)


def _import_pymupdf():
    try:
        return importlib.import_module("pymupdf")
    except ModuleNotFoundError as exc:
        if exc.name not in ("pymupdf", None):
            raise
        return importlib.import_module("fitz")


def _import_pdf2docx():
    return importlib.import_module("pdf2docx")


def _import_pdfplumber():
    return importlib.import_module("pdfplumber")


def _import_pypdfium2():
    return importlib.import_module("pypdfium2")


# Indirection so tests can simulate a WDAC block without touching real DLLs.
IMPORTERS: dict[str, Callable[[], object]] = {
    "pymupdf": _import_pymupdf,
    "pdf2docx": _import_pdf2docx,
    "pdfplumber": _import_pdfplumber,
    "pypdfium2": _import_pypdfium2,  # page renderer for figure/image crops (native pdfium DLL)
}
# pdf2docx is built on PyMuPDF: if PyMuPDF is unusable, so is pdf2docx.
DEPENDS_ON = {"pdf2docx": "pymupdf"}

_cache: dict[str, BackendStatus] = {}
_lock = threading.RLock()


def disabled_by_env() -> set[str]:
    raw = os.environ.get(ENV_DISABLE, "")
    names = {part.strip().lower() for part in raw.replace(";", ",").split(",") if part.strip()}
    if "fitz" in names:
        names.add("pymupdf")
    return names


def _version_of(module: object) -> Optional[str]:
    for attr in ("__version__", "VersionBind", "version"):
        v = getattr(module, attr, None)
        if isinstance(v, str):
            return v
        if isinstance(v, tuple) and v and isinstance(v[0], str):
            return v[0]
    return None


def _log_once(status: BackendStatus) -> None:
    if status.state == BLOCKED:
        log.warning(
            "%s is blocked by this PC's Application Control policy (%s); "
            "using policy-safe backends for this run.",
            status.name,
            status.detail,
        )
    elif status.state in (DLL_ERROR, ERROR):
        log.warning("%s could not be loaded (%s); skipping it for this run.", status.name, status.detail)
    else:
        log.debug("%s not installed", status.name)


def probe(name: str) -> BackendStatus:
    """Import backend ``name`` once and return its cached status."""
    with _lock:
        if name in _cache:
            return _cache[name]
        if name in disabled_by_env():
            _cache[name] = BackendStatus(name, DISABLED, f"{ENV_DISABLE}={os.environ.get(ENV_DISABLE)}")
            return _cache[name]
        parent = DEPENDS_ON.get(name)
        if parent:
            pst = probe(parent)
            if not pst.available:
                status = BackendStatus(name, pst.state, f"requires {pst.name}: {pst.detail}")
                _cache[name] = status
                return status
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")  # fitz deprecation noise
                module = IMPORTERS[name]()
        except BaseException as exc:  # noqa: BLE001 - import of a C extension can raise anything
            if isinstance(exc, (KeyboardInterrupt, SystemExit)):
                raise
            status = BackendStatus(name, classify_exception(exc), f"{type(exc).__name__}: {exc}")
            _log_once(status)
        else:
            status = BackendStatus(name, OK, version=_version_of(module))
        _cache[name] = status
        return status


def mark_failed(name: str, exc: BaseException) -> BackendStatus:
    """Record that a backend failed at run time because of the machine (policy/DLL).

    Later calls to ``probe(name)`` return the failure without retrying.
    Dependants (pdf2docx for PyMuPDF) are marked too.
    """
    with _lock:
        state = classify_exception(exc)
        previous = _cache.get(name)
        status = BackendStatus(name, state, f"{type(exc).__name__}: {exc}")
        _cache[name] = status
        if previous is None or previous.state != state:
            _log_once(status)
        for child, parent in DEPENDS_ON.items():
            if parent == name:
                _cache[child] = BackendStatus(child, state, f"requires {name}: {status.detail}")
        return status


def available(name: str) -> bool:
    return probe(name).available


def reset_cache() -> None:
    """Forget all probe results (tests, or long-running processes after a policy change)."""
    with _lock:
        _cache.clear()


def snapshot() -> dict[str, BackendStatus]:
    with _lock:
        return dict(_cache)
