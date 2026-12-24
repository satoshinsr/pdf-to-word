"""Inspect a PDF's text layer (PyMuPDF, or pdfplumber when PyMuPDF is blocked) and a .docx's text."""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from . import backends

log = logging.getLogger(__name__)

# A page counts as having a usable text layer when it yields at least this many
# word characters. Scanned pages often carry a few stray glyphs (page numbers,
# invisible OCR junk) so a tiny threshold avoids false positives.
MIN_CHARS_PER_PAGE = 25
# A page without a text layer counts as scanned only if pictures cover this share of it;
# a sparse digital page (a title, a blank page) is not a scan.
MIN_IMAGE_COVER = 0.3
_WORD_CHARS = re.compile(r"\w", re.UNICODE)


class PasswordProtectedError(Exception):
    pass


class NoAnalyserError(RuntimeError):
    """Neither PyMuPDF nor pdfplumber can be loaded on this machine."""


def count_word_chars(text: Optional[str]) -> int:
    return len(_WORD_CHARS.findall(text or ""))


@dataclass
class TextLayerReport:
    page_count: int
    pages_with_text: int
    total_chars: int
    pages_without_text: list[int] = field(default_factory=list)  # 1-based: scanned (image-only) pages
    engine: str = "pymupdf"

    @property
    def has_usable_text(self) -> bool:
        """True when the PDF looks digital: fewer than half of its pages are scans."""
        if self.page_count == 0:
            return False
        if self.total_chars == 0 and not self.pages_without_text:
            return True  # no text and no pictures (blank, or text drawn as outlines): let digital try first
        return len(self.pages_without_text) * 2 < self.page_count

    @property
    def is_mixed(self) -> bool:
        return 0 < len(self.pages_without_text) < self.page_count


def _report(per_page: list[int], engine: str, image_cover: Optional[list[float]] = None) -> TextLayerReport:
    with_text = [n >= MIN_CHARS_PER_PAGE for n in per_page]
    cover = image_cover if image_cover is not None else [1.0] * len(per_page)
    scanned = [i + 1 for i, ok in enumerate(with_text) if not ok and cover[i] >= MIN_IMAGE_COVER]
    return TextLayerReport(
        page_count=len(per_page),
        pages_with_text=sum(with_text),
        total_chars=sum(per_page),
        pages_without_text=scanned,
        engine=engine,
    )


def _cover(boxes: list, width: float, height: float) -> float:
    """Share of the page covered by picture boxes (overlaps counted once on a coarse grid)."""
    if not boxes or width <= 0 or height <= 0:
        return 0.0
    n = 40
    hit = 0
    for gy in range(n):
        y = (gy + 0.5) * height / n
        for gx in range(n):
            x = (gx + 0.5) * width / n
            if any(b[0] <= x <= b[2] and b[1] <= y <= b[3] for b in boxes):
                hit += 1
    return hit / (n * n)


def analyse_with_pymupdf(pdf_path: Path, password: Optional[str] = None) -> TextLayerReport:
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        pymupdf = backends.IMPORTERS["pymupdf"]()
    doc = pymupdf.open(str(pdf_path))
    try:
        if doc.needs_pass:
            if not password or not doc.authenticate(password):
                raise PasswordProtectedError(f"{pdf_path} is password-protected; pass --password to open it")
        chars, cover = [], []
        for page in doc:
            chars.append(count_word_chars(page.get_text("text")))
            try:
                boxes = [tuple(i["bbox"]) for i in page.get_image_info()]
            except Exception:
                boxes = []
            r = page.rect
            # PyMuPDF bboxes use a top-left origin like pdfplumber
            cover.append(_cover([(b[0], b[1], b[2], b[3]) for b in boxes], r.width, r.height))
        return _report(chars, "pymupdf", cover)
    finally:
        doc.close()


def is_password_error(exc: BaseException) -> bool:
    seen: list[BaseException] = []
    cur: Optional[BaseException] = exc
    while cur is not None and cur not in seen:
        seen.append(cur)
        if "password" in type(cur).__name__.lower() or "password" in str(cur).lower():
            return True
        nxt = cur.__cause__ or cur.__context__
        if nxt is None and cur.args and isinstance(cur.args[0], BaseException):
            nxt = cur.args[0]
        cur = nxt
    return False


def analyse_with_pdfplumber(pdf_path: Path, password: Optional[str] = None) -> TextLayerReport:
    import pdfplumber

    try:
        with pdfplumber.open(str(pdf_path), password=password or "") as pdf:
            per_page, cover = [], []
            for page in pdf.pages:
                per_page.append(count_word_chars(page.extract_text() or ""))
                boxes = [(i["x0"], i["top"], i["x1"], i["bottom"]) for i in page.images]
                cover.append(_cover(boxes, float(page.width), float(page.height)))
    except Exception as exc:
        if is_password_error(exc):
            raise PasswordProtectedError(f"{pdf_path} is password-protected; pass --password to open it") from exc
        raise
    return _report(per_page, "pdfplumber", cover)


def analyse_text_layer(pdf_path: Path, password: Optional[str] = None) -> TextLayerReport:
    """Count pages with extractable text.

    Uses PyMuPDF when it loads on this machine, otherwise pdfplumber. A policy or
    DLL failure is recorded in the backend cache (logged once) and never reported
    as a problem with the PDF.
    """
    if backends.available("pymupdf"):
        try:
            return analyse_with_pymupdf(pdf_path, password)
        except PasswordProtectedError:
            raise
        except Exception as exc:
            if not backends.is_native_load_failure(exc):
                raise
            backends.mark_failed("pymupdf", exc)
    if backends.available("pdfplumber"):
        return analyse_with_pdfplumber(pdf_path, password)
    raise NoAnalyserError("neither PyMuPDF nor pdfplumber can be loaded on this machine")


def docx_text_chars(docx_path: Path) -> int:
    """Number of word characters in a .docx (body paragraphs, tables, headers, footers)."""
    from docx import Document

    document = Document(str(docx_path))
    count = 0
    for p in document.paragraphs:
        count += count_word_chars(p.text)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                count += count_word_chars(cell.text)
    for section in document.sections:
        for part in (section.header, section.footer):
            # Reading .paragraphs on a missing header would create a default one; skip those.
            if part.is_linked_to_previous:
                continue
            for p in part.paragraphs:
                count += count_word_chars(p.text)
    return count
