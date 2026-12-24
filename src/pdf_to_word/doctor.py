"""`pdf-to-word doctor`: report which dependencies are present and how to install the rest."""

from __future__ import annotations

import importlib
import json
import platform
import subprocess
import sys
from dataclasses import asdict, dataclass
from typing import Optional

from .deps import find_poppler_dir, find_tesseract, install_hint

try:
    from importlib.metadata import PackageNotFoundError, version as dist_version
except ImportError:  # pragma: no cover
    from importlib_metadata import PackageNotFoundError, version as dist_version  # type: ignore

from . import backends

# (distribution name, import name, needed for). Backends with native DLLs that
# Windows Application Control may block are probed through ``backends``.
PYTHON_PACKAGES = [
    ("PyMuPDF", "pymupdf", "pdf2docx"),
    ("pdf2docx", "pdf2docx", "pdf2docx"),
    ("pdfplumber", "pdfplumber", "layout"),
    ("python-docx", "docx", "all"),
    ("pdf2image", "pdf2image", "ocr"),
    ("pytesseract", "pytesseract", "ocr"),
    ("Pillow", "PIL", "ocr"),
]
_PROBED = {"pymupdf": "pymupdf", "pdf2docx": "pdf2docx", "pdfplumber": "pdfplumber"}


@dataclass
class Check:
    name: str
    kind: str  # "python" or "binary"
    needed_for: str
    ok: bool
    version: Optional[str] = None
    location: Optional[str] = None
    hint: Optional[str] = None
    state: str = "ok"  # ok / missing / blocked / dll_error / error


def _policy_hint(dist: str) -> str:
    return (
        f"{dist} is blocked by Windows Application Control (WDAC / Smart App Control). "
        "pdf-to-word routes around it automatically; to re-enable it, ask IT to allow the "
        "Python environment's .pyd files (publisher or hash rule), or use the signed packaged build."
    )


def _check_python(dist: str, module: str, needed_for: str) -> Check:
    if module in _PROBED:
        st = backends.probe(_PROBED[module])
        if st.available:
            try:
                ver = dist_version(dist)
            except PackageNotFoundError:
                ver = st.version or "bundled"
            label = f"{dist} (+ _extra)" if module == "pymupdf" else dist
            return Check(label, "python", needed_for, True, version=ver)
        label = f"{dist} (+ _extra)" if module == "pymupdf" else dist
        if st.state == backends.DISABLED:
            return Check(label, "python", needed_for, False, hint=f"skipped on purpose ({st.detail})", state=st.state)
        if st.state == backends.BLOCKED:
            hint = _policy_hint(dist)
        elif st.state == backends.MISSING and getattr(sys, "frozen", False) and module in ("pymupdf", "pdf2docx"):
            hint = "not included in this build (WDAC-safe build without PyMuPDF/pdf2docx)"
        elif st.state == backends.MISSING:
            hint = install_hint(dist)
        else:
            hint = f"{install_hint(dist)}  (on Windows also install the latest VC++ x64 redistributable)"
        return Check(label, "python", needed_for, False, hint=f"{hint}  [{st.detail}]", state=st.state)
    try:
        importlib.import_module(module)
    except Exception as exc:  # ImportError or a broken native extension
        state = backends.classify_exception(exc)
        hint = _policy_hint(dist) if state == backends.BLOCKED else install_hint(dist)
        return Check(dist, "python", needed_for, False, hint=f"{hint}  [{exc.__class__.__name__}: {exc}]", state=state)
    try:
        ver = dist_version(dist)
    except PackageNotFoundError:
        ver = "bundled"
    return Check(dist, "python", needed_for, True, version=ver)


def _no_window() -> dict:
    """Stop console windows flashing up when the GUI (windowed exe) runs a check on Windows."""
    if sys.platform.startswith("win"):
        return {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)}
    return {}


def _run_version(cmd: list[str]) -> Optional[str]:
    try:
        out = subprocess.run(cmd, capture_output=True, text=True, timeout=15, **_no_window())
    except (OSError, subprocess.SubprocessError):
        return None
    text = (out.stdout or "") + (out.stderr or "")
    for line in text.splitlines():
        line = line.strip()
        if line:
            return line
    return None


def _check_poppler(explicit: Optional[str]) -> Check:
    poppler_dir, ok = find_poppler_dir(explicit)
    if not ok:
        where = f" (looked in {poppler_dir})" if poppler_dir else ""
        return Check("Poppler (pdftoppm, pdfinfo)", "binary", "ocr", False, hint=install_hint("poppler") + where, state="missing")
    import os
    import shutil

    exe = os.path.join(poppler_dir, "pdftoppm") if poppler_dir else (shutil.which("pdftoppm") or "pdftoppm")
    ver = _run_version([exe, "-v"])
    return Check("Poppler (pdftoppm, pdfinfo)", "binary", "ocr", True, version=ver, location=poppler_dir or exe)


def _check_tesseract(explicit: Optional[str], lang: str) -> list[Check]:
    tess = find_tesseract(explicit)
    if not tess:
        return [Check("Tesseract", "binary", "ocr", False, hint=install_hint("tesseract"), state="missing")]
    from .deps import prepare_tessdata

    prepare_tessdata(tess)
    ver = _run_version([tess, "--version"])
    checks = [Check("Tesseract", "binary", "ocr", True, version=ver, location=tess)]
    langs_out = subprocess.run([tess, "--list-langs"], capture_output=True, text=True, timeout=15, **_no_window())
    available = {
        ln.strip()
        for ln in (langs_out.stdout + langs_out.stderr).splitlines()
        if ln.strip() and not ln.lower().startswith("list of")
    }
    wanted = [part for part in lang.split("+") if part]
    missing = [w for w in wanted if w not in available]
    checks.append(
        Check(
            f"Tesseract language data ({lang})",
            "binary",
            "ocr",
            not missing,
            version=", ".join(sorted(available)) or None,
            hint=None if not missing else _lang_hint(missing),
        )
    )
    return checks


def _lang_hint(missing: list[str]) -> str:
    codes = " ".join(missing)
    if sys.platform.startswith("win"):
        return f"Re-run the Tesseract installer and tick the languages: {codes}"
    if sys.platform == "darwin":
        return "brew install tesseract-lang"
    return "sudo apt install " + " ".join(f"tesseract-ocr-{m}" for m in missing) + "  (or your distro's equivalent)"


def run_checks(tesseract_cmd: Optional[str] = None, poppler_path: Optional[str] = None, lang: str = "eng") -> list[Check]:
    checks = [_check_python(*row) for row in PYTHON_PACKAGES]
    checks.append(_check_poppler(poppler_path))
    try:
        checks.extend(_check_tesseract(tesseract_cmd, lang))
    except (OSError, subprocess.SubprocessError) as exc:
        checks.append(Check("Tesseract", "binary", "ocr", False, hint=f"{install_hint('tesseract')} [{exc}]"))
    return checks


def summarise(checks: list[Check]) -> dict:
    ok = {c.name.split(" ")[0]: c.ok for c in checks if c.kind == "python"}
    docx_ok = ok.get("python-docx", False)
    pdf2docx_ok = ok.get("pdf2docx", False) and ok.get("PyMuPDF", False) and docx_ok
    layout_ok = ok.get("pdfplumber", False) and docx_ok
    ocr_ok = docx_ok and all(c.ok for c in checks if c.needed_for == "ocr")
    if pdf2docx_ok:
        digital = "pdf2docx"
    elif layout_ok:
        digital = "pdfplumber"
    else:
        digital = "ocr" if ocr_ok else None
    blocked = [c.name for c in checks if c.state == backends.BLOCKED]
    return {
        "native_ready": pdf2docx_ok or layout_ok,
        "layout_ready": layout_ok,
        "ocr_ready": ocr_ok,
        "auto_ready": (pdf2docx_ok or layout_ok) and ocr_ok,
        "auto_digital_backend": digital,
        "auto_scanned_backend": "ocr" if ocr_ok else None,
        "policy_blocked": blocked,
    }


def doctor(
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    lang: str = "eng",
    as_json: bool = False,
    out=None,
) -> int:
    """Print a dependency report.

    Exit code 0 when auto mode is fully ready (a digital backend and OCR), 1 when
    only some modes work, 2 when nothing works.
    """
    from . import __version__

    out = out or sys.stdout
    checks = run_checks(tesseract_cmd, poppler_path, lang)
    summary = summarise(checks)
    if as_json:
        payload = {
            "pdf_to_word": __version__,
            "python": sys.version.split()[0],
            "platform": platform.platform(),
            "checks": [asdict(c) for c in checks],
            **summary,
        }
        out.write(json.dumps(payload, indent=2) + "\n")
    else:
        out.write(f"pdf-to-word {__version__} | Python {sys.version.split()[0]} | {platform.platform()}\n\n")
        for c in checks:
            mark = "OK  " if c.ok else {backends.BLOCKED: "BLCK", backends.DISABLED: "OFF "}.get(c.state, "MISS")
            detail = c.version or ""
            if c.location:
                detail = f"{detail} [{c.location}]" if detail else f"[{c.location}]"
            out.write(f"  [{mark}] {c.name:<36} ({c.needed_for}) {detail}\n")
            if not c.ok and c.hint:
                out.write(f"         -> {c.hint}\n")
        out.write("\n")
        for m in ("native", "layout", "ocr", "auto"):
            state = "ready" if summary[f"{m}_ready"] else "NOT ready"
            out.write(f"  --mode {m:<7} {state}\n")
        out.write(
            f"\n  auto mode on this PC: digital PDFs -> {summary['auto_digital_backend'] or 'none'}, "
            f"scanned PDFs -> {summary['auto_scanned_backend'] or 'none'}\n"
        )
        if summary["policy_blocked"]:
            out.write(
                "  Application Control policy blocks: " + ", ".join(summary["policy_blocked"])
                + " (handled automatically; see README 'Windows 11 / WDAC')\n"
            )
    if summary["auto_ready"]:
        return 0
    return 1 if (summary["native_ready"] or summary["ocr_ready"]) else 2
