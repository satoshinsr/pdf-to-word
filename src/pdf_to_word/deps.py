"""Locate external binaries (Tesseract, Poppler) without hardcoding user paths.

Resolution order for each binary:
  1. Explicit value passed on the command line (--tesseract-cmd / --poppler-path).
  2. Environment variable (PDF_TO_WORD_TESSERACT_CMD / PDF_TO_WORD_POPPLER_PATH).
  3. A copy bundled next to a frozen (PyInstaller) executable, under vendor/.
  4. The system PATH.
  5. Standard, system-wide install locations for the current OS (never a user's home).
"""

from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import Iterable, Optional

ENV_TESSERACT = "PDF_TO_WORD_TESSERACT_CMD"
ENV_POPPLER = "PDF_TO_WORD_POPPLER_PATH"

IS_WINDOWS = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"
EXE = ".exe" if IS_WINDOWS else ""


def bundle_root() -> Optional[Path]:
    """Directory holding bundled resources when running as a frozen executable."""
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        return Path(meipass) if meipass else Path(sys.executable).resolve().parent
    return None


def _bundle_candidates(*parts: str) -> list[Path]:
    roots: list[Path] = []
    root = bundle_root()
    if root is not None:
        roots.append(root)
        exe_dir = Path(sys.executable).resolve().parent
        if exe_dir != root:
            roots.append(exe_dir)
    return [r.joinpath("vendor", *parts) for r in roots]


def _system_dirs_tesseract() -> list[Path]:
    if IS_WINDOWS:
        dirs = []
        for var in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(var)
            if base:
                dirs.append(Path(base) / "Tesseract-OCR")
        return dirs
    if IS_MAC:
        return [Path("/opt/homebrew/bin"), Path("/usr/local/bin"), Path("/opt/local/bin")]
    return [Path("/usr/bin"), Path("/usr/local/bin"), Path("/snap/bin")]


def _system_dirs_poppler() -> list[Path]:
    if IS_WINDOWS:
        dirs = []
        for var in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(var)
            if base:
                dirs.append(Path(base) / "poppler" / "Library" / "bin")
                dirs.append(Path(base) / "poppler" / "bin")
        return dirs
    if IS_MAC:
        return [Path("/opt/homebrew/bin"), Path("/usr/local/bin"), Path("/opt/local/bin")]
    return [Path("/usr/bin"), Path("/usr/local/bin")]


def _first_file(paths: Iterable[Path]) -> Optional[Path]:
    for p in paths:
        if p.is_file():
            return p
    return None


def find_tesseract(explicit: Optional[str] = None) -> Optional[str]:
    """Return the path to the tesseract executable, or None if not found."""
    name = "tesseract" + EXE
    for value in (explicit, os.environ.get(ENV_TESSERACT)):
        if value:
            p = Path(value).expanduser()
            if p.is_dir():
                p = p / name
            return str(p) if p.is_file() else None
    hit = _first_file(d / name for d in _bundle_candidates("tesseract"))
    if hit:
        return str(hit)
    on_path = shutil.which("tesseract")
    if on_path:
        return on_path
    hit = _first_file(d / name for d in _system_dirs_tesseract())
    return str(hit) if hit else None


def prepare_tessdata(tesseract_path: str) -> None:
    """Point Tesseract at a portable/bundled tessdata folder sitting beside the exe.

    Only applies when the user has not set TESSDATA_PREFIX and the tesseract found
    is a bundled (vendor/) copy, so a normal system install keeps its own data.
    """
    if "TESSDATA_PREFIX" in os.environ:
        return
    exe_dir = Path(tesseract_path).resolve().parent
    if "vendor" not in {p.lower() for p in exe_dir.parts}:
        return
    tessdata = exe_dir / "tessdata"
    if tessdata.is_dir():
        os.environ["TESSDATA_PREFIX"] = str(tessdata)


def find_poppler_dir(explicit: Optional[str] = None) -> tuple[Optional[str], bool]:
    """Locate Poppler's bin directory.

    Returns (poppler_path, found). poppler_path is None when the binaries are on
    PATH (pdf2image then needs no explicit path); found says whether pdftoppm and
    pdfinfo were located at all.
    """
    tools = ("pdftoppm" + EXE, "pdfinfo" + EXE)

    def has_tools(d: Path) -> bool:
        return all((d / t).is_file() for t in tools)

    for value in (explicit, os.environ.get(ENV_POPPLER)):
        if value:
            d = Path(value).expanduser()
            if d.is_file():
                d = d.parent
            return (str(d), True) if has_tools(d) else (str(d), False)
    for d in _bundle_candidates("poppler", "bin") + _bundle_candidates("poppler"):
        if has_tools(d):
            return str(d), True
    if all(shutil.which(t) for t in ("pdftoppm", "pdfinfo")):
        return None, True
    for d in _system_dirs_poppler():
        if has_tools(d):
            return str(d), True
    return None, False


def install_hint(component: str) -> str:
    """OS-specific install instructions for a missing component."""
    pip = f'{"py -m" if IS_WINDOWS else "python3 -m"} pip install'
    python_pkgs = {
        "pdf2docx": f"{pip} pdf2docx",
        "PyMuPDF": f"{pip} PyMuPDF",
        "python-docx": f"{pip} python-docx",
        "pdf2image": f"{pip} pdf2image",
        "pytesseract": f"{pip} pytesseract",
        "Pillow": f"{pip} Pillow",
    }
    if component in python_pkgs:
        return python_pkgs[component] + '   (or: pip install "pdf-to-word")'

    if component == "poppler":
        if IS_WINDOWS:
            return (
                "Download the latest Poppler for Windows zip from "
                "https://github.com/oschwartz10612/poppler-windows/releases, extract it, then "
                "add its Library\\bin folder to PATH or set "
                f"{ENV_POPPLER}=<extracted folder>\\Library\\bin  (or: winget install oschwartz10612.Poppler / choco install poppler / scoop install poppler)"
            )
        if IS_MAC:
            return "brew install poppler   (MacPorts: sudo port install poppler)"
        return (
            "Debian/Ubuntu: sudo apt install poppler-utils | Fedora: sudo dnf install poppler-utils | "
            "Arch: sudo pacman -S poppler | openSUSE: sudo zypper install poppler-tools"
        )
    if component == "tesseract":
        if IS_WINDOWS:
            return (
                "Install the UB Mannheim build: https://github.com/UB-Mannheim/tesseract/wiki "
                "(or: winget install UB-Mannheim.TesseractOCR / choco install tesseract). "
                f"If it is not on PATH, set {ENV_TESSERACT}=<install dir>\\tesseract.exe"
            )
        if IS_MAC:
            return "brew install tesseract   (extra languages: brew install tesseract-lang)"
        return (
            "Debian/Ubuntu: sudo apt install tesseract-ocr (+ tesseract-ocr-<lang>) | "
            "Fedora: sudo dnf install tesseract | Arch: sudo pacman -S tesseract tesseract-data-eng"
        )
    return ""
