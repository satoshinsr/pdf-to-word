"""OCR conversion: pdf2image renders pages, pytesseract reads them, python-docx assembles the .docx."""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

from .deps import find_poppler_dir, find_tesseract, prepare_tessdata
from .layout import Element, Paragraph, Word, layout_page, write_docx

log = logging.getLogger(__name__)

DEFAULT_DPI = 300
DEFAULT_LANG = "eng"

ProgressFn = Callable[[int, int], None]


class OCRDependencyError(RuntimeError):
    """Poppler, Tesseract or an OCR Python package is missing."""


@dataclass
class OCROptions:
    lang: str = DEFAULT_LANG
    dpi: int = DEFAULT_DPI
    tesseract_cmd: Optional[str] = None
    poppler_path: Optional[str] = None
    password: Optional[str] = None
    tesseract_config: str = ""
    layout: bool = True  # False: flat text via image_to_string (old behaviour)
    min_conf: float = 30.0  # drop tiny low-confidence specks (only for 1-2 char non-words)


_HYPHEN_BREAK = re.compile(r"(\w)-\n(\w)")
_BLANK_LINES = re.compile(r"\n\s*\n+")


def text_to_paragraphs(text: str) -> list[str]:
    """Turn raw Tesseract output into flowing paragraphs.

    Blank lines separate paragraphs; hard line wraps inside a paragraph are
    joined with spaces and words hyphenated across a line break are re-joined.
    """
    text = text.replace("\r\n", "\n").replace("\f", "\n\n")
    text = _HYPHEN_BREAK.sub(r"\1\2", text)
    paragraphs = []
    for block in _BLANK_LINES.split(text):
        lines = [ln.strip() for ln in block.split("\n") if ln.strip()]
        if lines:
            paragraphs.append(re.sub(r"[ \t]+", " ", " ".join(lines)))
    return paragraphs


def _import_ocr_stack():
    try:
        import pytesseract
        from pdf2image import convert_from_path, pdfinfo_from_path
    except ImportError as exc:  # pragma: no cover - exercised via doctor
        raise OCRDependencyError(
            f"OCR needs pdf2image, pytesseract and Pillow ({exc}). Run `pdf-to-word doctor`."
        ) from exc
    return pytesseract, convert_from_path, pdfinfo_from_path


def configure_binaries(opts: OCROptions) -> tuple[str, Optional[str]]:
    """Resolve Tesseract and Poppler, raising OCRDependencyError with a hint if missing."""
    from .deps import install_hint

    tess = find_tesseract(opts.tesseract_cmd)
    if not tess:
        raise OCRDependencyError(f"Tesseract not found. {install_hint('tesseract')}")
    prepare_tessdata(tess)
    poppler_dir, ok = find_poppler_dir(opts.poppler_path)
    if not ok:
        raise OCRDependencyError(f"Poppler (pdftoppm/pdfinfo) not found. {install_hint('poppler')}")
    return tess, poppler_dir


def check_ocr_available(opts: OCROptions) -> None:
    """Raise OCRDependencyError if OCR cannot run; does no work otherwise."""
    _import_ocr_stack()
    configure_binaries(opts)


def _render_pages(pdf_path: Path, opts: OCROptions):
    """Yield (page_no, page_count, PIL image) one page at a time to keep memory flat."""
    _, convert_from_path, pdfinfo_from_path = _import_ocr_stack()
    _, poppler_dir = configure_binaries(opts)
    info = pdfinfo_from_path(str(pdf_path), userpw=opts.password, poppler_path=poppler_dir)
    page_count = int(info.get("Pages", 0))
    if page_count <= 0:
        raise RuntimeError(f"Could not read page count from {pdf_path}")
    for page_no in range(1, page_count + 1):
        images = convert_from_path(
            str(pdf_path),
            dpi=opts.dpi,
            first_page=page_no,
            last_page=page_no,
            userpw=opts.password,
            poppler_path=poppler_dir,
        )
        try:
            for img in images:
                yield page_no, page_count, img
        finally:
            for img in images:
                img.close()


def _setup_tesseract(opts: OCROptions):
    pytesseract, _, _ = _import_ocr_stack()
    tess, _ = configure_binaries(opts)
    pytesseract.pytesseract.tesseract_cmd = tess
    return pytesseract


def ocr_page_texts(pdf_path: Path, opts: OCROptions, progress: Optional[ProgressFn] = None) -> list[str]:
    """Flat OCR: raw text per page via image_to_string."""
    pytesseract = _setup_tesseract(opts)
    texts: dict[int, list[str]] = {}
    total = 0
    for page_no, total, img in _render_pages(pdf_path, opts):
        texts.setdefault(page_no, []).append(
            pytesseract.image_to_string(img, lang=opts.lang, config=opts.tesseract_config)
        )
        if progress:
            progress(page_no, total)
    return ["\n\n".join(texts.get(i, [])) for i in range(1, total + 1)]


def data_to_words(data: dict, min_conf: float = 30.0) -> list[Word]:
    """Convert pytesseract.image_to_data(..., output_type=DICT) into layout Words.

    Each word's ``size`` is the height of its Tesseract line (robust against
    ascenders/descenders); ``group`` is (block, paragraph) so Tesseract's own
    paragraph segmentation is respected.
    """
    n = len(data.get("text", []))
    rows = []
    for i in range(n):
        text = (data["text"][i] or "").strip()
        if not text:
            continue
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            conf = -1.0
        if conf < 0:
            continue
        if conf < min_conf and len(text) <= 2 and not text.isalnum():
            continue  # scanner specks such as "|" or "~"
        left, top = int(data["left"][i]), int(data["top"][i])
        width, height = int(data["width"][i]), int(data["height"][i])
        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        rows.append((key, text, left, top, left + width, top + height))

    line_height: dict[tuple, int] = {}
    for key, _t, _x0, top, _x1, bottom in rows:
        line_height[key] = max(line_height.get(key, 0), bottom - top)

    return [
        Word(text=t, x0=x0, x1=x1, top=top, bottom=bottom, size=float(line_height[key] or 1), group=key[:2])
        for key, t, x0, top, x1, bottom in rows
    ]


_DARK_RUN = {}


def _dark_runs(row: bytes, min_len: int):
    pattern = _DARK_RUN.get(min_len)
    if pattern is None:
        pattern = _DARK_RUN[min_len] = re.compile(rb"\x00{%d,}" % min_len)
    return pattern.finditer(row)


def remove_rules(img, dpi: int = DEFAULT_DPI):
    """Return a greyscale copy with long horizontal/vertical rules (table grid lines) whitened.

    Grid lines make Tesseract merge cells into garbage; once removed, cells read as
    separate words that ``layout.detect_tables`` can align into a Word table.
    Pure Pillow + regex on raw bytes, so no NumPy/OpenCV DLLs are needed.
    """
    from PIL import Image, ImageDraw

    grey = img.convert("L")
    bw = grey.point(lambda v: 0 if v < 140 else 255, mode="L")
    w, h = bw.size
    h_min = max(int(dpi * 0.6), 40)  # >= 0.6 inch of unbroken ink
    v_min = max(int(dpi * 0.35), 30)
    pad = max(1, dpi // 150)
    thick = max(3, int(dpi * 0.04))  # rules are at most ~3pt thick; thicker ink is a solid shape or photo
    px = bw.load()
    # irregular sample positions along a run, so a regular grid's crossings cannot dominate the vote
    fractions = (0.09, 0.24, 0.33, 0.47, 0.62, 0.71, 0.85)

    def thin(points, axis: str) -> bool:
        """Most sample points have a short perpendicular dark run (a line, not a filled block)."""
        votes = 0
        for x, y in points:
            n = 1
            for step in (-1, 1):
                k = 1
                while k <= thick:
                    xx, yy = (x, y + step * k) if axis == "h" else (x + step * k, y)
                    if not (0 <= xx < w and 0 <= yy < h) or px[xx, yy] != 0:
                        break
                    n += 1
                    k += 1
            votes += n <= thick
        return votes * 2 > len(points)

    raw = bw.tobytes()
    draw = ImageDraw.Draw(grey)
    for y in range(h):
        for m in _dark_runs(raw[y * w:(y + 1) * w], h_min):
            span = m.end() - m.start()
            samples = [(m.start() + int(span * f), y) for f in fractions]
            if thin(samples, "h"):
                draw.rectangle([m.start(), y - pad, m.end(), y + pad], fill=255)
    tr = bw.transpose(Image.Transpose.TRANSPOSE if hasattr(Image, "Transpose") else Image.TRANSPOSE)
    raw_t = tr.tobytes()
    tw = tr.size[0]  # == h
    for x in range(tr.size[1]):
        for m in _dark_runs(raw_t[x * tw:(x + 1) * tw], v_min):
            span = m.end() - m.start()
            samples = [(x, m.start() + int(span * f)) for f in fractions]
            if thin(samples, "v"):
                draw.rectangle([x - pad, m.start(), x + pad, m.end()], fill=255)
    return grey


def ocr_image_words(img, opts: OCROptions, pytesseract=None) -> tuple[list[Word], object]:
    """OCR an image into positioned words (pixels). Returns (words, rule-free greyscale image)."""
    pytesseract = pytesseract or _setup_tesseract(opts)
    cleaned = remove_rules(img, opts.dpi)
    data = pytesseract.image_to_data(
        cleaned, lang=opts.lang, config=opts.tesseract_config, output_type=pytesseract.Output.DICT
    )
    return data_to_words(data, opts.min_conf), cleaned


def text_quality(words: list[Word]) -> tuple[int, float]:
    """(word characters, mean confidence proxy) used to decide if an image region is text."""
    chars = sum(sum(ch.isalnum() for ch in w.text) for w in words)
    return chars, (chars / max(1, len(words)))


def looks_like_text(words: list[Word], min_chars: int = 15) -> bool:
    """True when OCR found real prose rather than noise in a photo."""
    if len(words) < 3:
        return False
    chars, per_word = text_quality(words)
    alpha_words = sum(1 for w in words if sum(ch.isalpha() for ch in w.text) >= 2)
    return chars >= min_chars and per_word >= 2.5 and alpha_words >= 0.5 * len(words)


# Line height -> font size for OCR text (Tesseract line boxes span ascenders to descenders).
OCR_SIZE_FACTOR = 0.85
OCR_LAYOUT = dict(heading_ratio=1.3, bold_headings=False, size_tolerance=0.4)


def ocr_page_elements(img, opts: OCROptions, pytesseract=None) -> list[Element]:
    """OCR one page image into paragraphs, headings, columns and approximate tables."""
    words, _ = ocr_image_words(img, opts, pytesseract)
    # Line heights in pixels vary more than font sizes, so demand a bigger jump for headings,
    # and Tesseract cannot report bold reliably.
    return layout_page(words, float(img.width), gap_factor=0.9, **OCR_LAYOUT)


def scan_page_content(img, opts: OCROptions, pytesseract=None, figures: bool = True):
    """OCR a page image and split it into text words and picture regions (all in pixels).

    Returns (words outside pictures, [(box, PIL crop, is_photo)]).
    """
    from .figures import centre_inside, ink_figures

    words, cleaned = ocr_image_words(img, opts, pytesseract)
    regions = []
    if figures:
        boxes = ink_figures(cleaned, [(w.x0, w.top, w.x1, w.bottom) for w in words], opts.dpi)
        for b in boxes:
            inside = [w for w in words if centre_inside((w.x0, w.top, w.x1, w.bottom), b)]
            if looks_like_text(inside, min_chars=40):
                continue  # mostly text (e.g. a shaded box): keep it editable
            crop = img.crop(tuple(int(v) for v in b))
            regions.append((b, crop, _is_photo(crop)))
        words = [w for w in words if not any(centre_inside((w.x0, w.top, w.x1, w.bottom), r[0]) for r in regions)]
    return words, regions


def _is_photo(img) -> bool:
    """Many distinct tones -> photo (JPEG); few -> line art (PNG)."""
    small = img.convert("L").resize((64, 64))
    return len(set(small.getdata())) > 96


def build_docx(page_texts: list[str], docx_path: Path, title: Optional[str] = None) -> int:
    """Write flat OCR text to a .docx, one Word page per PDF page. Returns paragraph count."""
    pages = [[Paragraph(p) for p in text_to_paragraphs(t)] for t in page_texts]
    stats = write_docx(
        pages,
        docx_path,
        title=title,
        comment="Converted from PDF with OCR by pdf-to-word",
    )
    return stats["paragraphs"]


def convert_ocr(
    pdf_path: Path,
    docx_path: Path,
    opts: Optional[OCROptions] = None,
    progress: Optional[ProgressFn] = None,
) -> int:
    """OCR ``pdf_path`` into ``docx_path`` keeping page size, pictures and layout.

    Returns the number of paragraphs, headings, tables and images written.
    """
    from .figures import encode
    from .layout import ImageBlock, build_page, find_running_lines, words_to_fragments

    opts = opts or OCROptions()
    if not opts.layout:
        return build_docx(ocr_page_texts(pdf_path, opts, progress), docx_path, title=pdf_path.stem)

    pytesseract = _setup_tesseract(opts)
    page_frags: dict[int, list] = {}
    page_imgs: dict[int, list] = {}
    page_size: dict[int, tuple] = {}
    total = 0
    for page_no, total, img in _render_pages(pdf_path, opts):
        words, regions = scan_page_content(img, opts, pytesseract)
        page_frags[page_no] = words_to_fragments(words, float(img.width), gap_factor=0.9)
        page_imgs[page_no] = [
            ImageBlock(b[0], b[1], b[2], b[3], encode(crop, photo), kind="figure", z=i)
            for i, (b, crop, photo) in enumerate(regions)
        ]
        page_size[page_no] = (float(img.width), float(img.height))
        log.debug("OCR page %d/%d: %d words, %d pictures", page_no, total, len(words), len(regions))
        if progress:
            progress(page_no, total)

    numbers = list(range(1, total + 1))
    frags = [page_frags.get(n, []) for n in numbers]
    sizes = [page_size.get(n, (opts.dpi * 8.5, opts.dpi * 11.0)) for n in numbers]
    running = find_running_lines(frags, [h for _, h in sizes], [w for w, _ in sizes])
    unit = 72.0 / opts.dpi
    pages = []
    for n, f, (w, h) in zip(numbers, running.pages, sizes):
        page = build_page(f, w, h, unit_pt=unit, images=page_imgs.get(n, []), **OCR_LAYOUT)
        page.size_factor = OCR_SIZE_FACTOR
        pages.append(page)
    running.apply(pages)
    stats = write_docx(pages, docx_path, title=pdf_path.stem, comment="Converted from PDF with OCR by pdf-to-word")
    return sum(stats.values())
