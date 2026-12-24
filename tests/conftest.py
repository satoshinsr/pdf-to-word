"""Shared fixtures: sample PDFs are generated on the fly, so no binary files live in the repo."""

from __future__ import annotations

import os
import shutil
from pathlib import Path

import pytest

# Some PyMuPDF releases keep the sys.stdout they were imported with and print to it later. Inside
# pytest that is a capture stream which closes after the test, so send messages to stderr instead.
os.environ.setdefault("PYMUPDF_MESSAGE", "fd:2")

NATIVE_TEXT = [
    "Quarterly report for the northern region.",
    "Revenue grew steadily across every product line this quarter.",
    "The committee approved the proposed budget without amendment.",
]
SCANNED_WORDS = ["INVOICE", "TOTAL", "PAYMENT"]


def _font(size: int):
    from PIL import ImageFont

    for name in ("DejaVuSans-Bold.ttf", "DejaVuSans.ttf", "Arial.ttf", "arial.ttf", "Helvetica.ttc"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=size)  # Pillow >= 10.1
    except TypeError:
        return ImageFont.load_default()


def make_native_pdf(path: Path, pages: int = 2) -> Path:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=A4)
    for page in range(pages):
        y = 780
        c.setFont("Helvetica", 12)
        for line in NATIVE_TEXT:
            c.drawString(72, y, f"{line} (page {page + 1})")
            y -= 24
        c.showPage()
    c.save()
    return path


def make_scanned_image(words=SCANNED_WORDS):
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (1700, 2200), "white")  # ~A4 at 200 dpi
    draw = ImageDraw.Draw(img)
    font = _font(72)
    y = 200
    for word in words:
        draw.text((180, y), word, fill="black", font=font)
        y += 220
    return img


def make_scanned_pdf(path: Path, pages: int = 1) -> Path:
    """An image-only PDF, like a scanner produces: no text layer at all."""
    imgs = [make_scanned_image() for _ in range(pages)]
    imgs[0].save(str(path), "PDF", resolution=200.0, save_all=True, append_images=imgs[1:])
    return path


@pytest.fixture(autouse=True)
def _fresh_backend_cache():
    """Each test starts with no cached backend probes (WDAC simulations patch importers)."""
    from pdf_to_word import backends

    backends.reset_cache()
    yield
    backends.reset_cache()


@pytest.fixture
def rich_pdf(tmp_path: Path) -> Path:
    return make_rich_pdf(tmp_path / "rich.pdf")


WDAC_MESSAGE = "DLL load failed while importing _extra: An Application Control policy has blocked this file."


def block_backend(monkeypatch, name: str, message: str = WDAC_MESSAGE) -> list:
    """Make importing backend ``name`` fail like WDAC does. Returns a list counting attempts."""
    from pdf_to_word import backends

    attempts: list = []

    def blocked():
        attempts.append(name)
        raise ImportError(message)

    monkeypatch.setitem(backends.IMPORTERS, name, blocked)
    return attempts


@pytest.fixture
def native_pdf(tmp_path: Path) -> Path:
    return make_native_pdf(tmp_path / "report.pdf")


@pytest.fixture
def scanned_pdf(tmp_path: Path) -> Path:
    return make_scanned_pdf(tmp_path / "scan.pdf")


def ocr_available() -> bool:
    from pdf_to_word.deps import find_poppler_dir, find_tesseract

    return bool(find_tesseract()) and find_poppler_dir()[1]


requires_ocr = pytest.mark.skipif(not ocr_available(), reason="Tesseract/Poppler not installed")
requires_poppler = pytest.mark.skipif(
    not shutil.which("pdftoppm"), reason="Poppler not installed"
)


def docx_text(path: Path) -> str:
    from docx import Document

    return "\n".join(p.text for p in Document(str(path)).paragraphs)


RICH_TABLE = [["Region", "Q1", "Q2"], ["North", "120", "135"], ["South", "98", "110"], ["West", "143", "150"]]
LOREM = (
    "The board reviewed the operating plan in detail and agreed that the northern "
    "programme should continue into the next financial year with the same staffing level. "
)


def make_rich_pdf(path: Path) -> Path:
    """Digital PDF with a title, a section heading, wrapped paragraphs and a ruled table."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    styles = getSampleStyleSheet()
    table = Table(RICH_TABLE)
    table.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
    story = [
        Paragraph("Annual Operations Summary", styles["Title"]),
        Paragraph("Background", styles["Heading2"]),
        Paragraph(LOREM * 3, styles["BodyText"]),
        Spacer(1, 12),
        Paragraph("Second paragraph about budgets and the approved hiring plan for the year.", styles["BodyText"]),
        Spacer(1, 12),
        table,
        Spacer(1, 12),
        Paragraph("Closing remarks follow the table.", styles["BodyText"]),
    ]
    SimpleDocTemplate(str(path), pagesize=A4).build(story)
    return path


def make_two_column_pdf(path: Path) -> Path:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Paragraph

    w, h = A4
    margin, gutter = 50, 30
    col_w = (w - 2 * margin - gutter) / 2
    frames = [
        Frame(margin, margin, col_w, h - 2 * margin, id="left"),
        Frame(margin + col_w + gutter, margin, col_w, h - 2 * margin, id="right"),
    ]
    doc = BaseDocTemplate(str(path), pagesize=A4, pageTemplates=[PageTemplate(frames=frames)])
    styles = getSampleStyleSheet()
    left = "LEFTCOLUMN starts here. " + "Alpha text in the first column keeps going for a while. " * 25
    right = "RIGHTCOLUMN starts here. " + "Beta text in the second column keeps going for a while. " * 25
    from reportlab.platypus import FrameBreak

    doc.build([Paragraph(left, styles["BodyText"]), FrameBreak(), Paragraph(right, styles["BodyText"])])
    return path


FIDELITY_BULLETS = ["Revenue up 12 percent", "Costs flat against plan", "Two new offices opened"]
FIDELITY_PHOTO_BOX = (56.0, 0.0, 356.0, 0.0)  # x0/x1 of the raster photo on page 1 (points)


def make_fidelity_pdf(path: Path) -> Path:
    """Three pages exercising visual fidelity.

    p1 (A4 portrait): running header/footer, coloured Helvetica-Bold heading, Times body,
       bullet list, a JPEG photo 300x150pt, a labelled vector bar chart, a borderless table.
    p2 (A4 portrait): two text columns, a scanned (raster) note with real words in it,
       and a digital line under the scan.
    p3 (A4 landscape): one line of text.
    """
    import io

    from PIL import Image, ImageDraw
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=A4)
    w, h = A4

    def header_footer(n: int) -> None:
        pw, _ph = c._pagesize
        c.setFont("Helvetica", 9)
        c.setFillColor(colors.grey)
        c.drawString(56, c._pagesize[1] - 36, "ACME Ltd - Internal report")
        c.drawRightString(pw - 56, 30, f"Page {n}")
        c.setFillColor(colors.black)

    # ---- page 1
    header_footer(1)
    c.setFont("Helvetica-Bold", 20)
    c.setFillColor(colors.HexColor("#1F4E79"))
    c.drawString(56, h - 90, "Quarterly Review")
    c.setFillColor(colors.black)
    c.setFont("Times-Roman", 11)
    y = h - 120
    for line in (
        "This report summarises the quarter. Revenue rose in every region and costs",
        "were held flat against plan, with the strongest growth in the north.",
    ):
        c.drawString(56, y, line)
        y -= 14
    y -= 10
    for b in FIDELITY_BULLETS:
        c.drawString(66, y, "\u2022")
        c.drawString(80, y, b)
        y -= 14
    photo = Image.new("RGB", (600, 300))
    d = ImageDraw.Draw(photo)
    for x in range(600):
        d.line([(x, 0), (x, 300)], fill=(x * 255 // 600, 120, 200))
    buf = io.BytesIO()
    photo.save(buf, "JPEG", quality=90)
    buf.seek(0)
    c.drawImage(ImageReader(buf), 56, y - 170, width=300, height=150)
    y -= 190
    cx, cy = 380, y + 40
    c.setStrokeColor(colors.black)
    c.line(cx, cy, cx + 160, cy)
    c.line(cx, cy, cx, cy + 130)
    for i, (v, col) in enumerate([(60, "#C00000"), (100, "#2E75B6"), (80, "#70AD47")]):
        c.setFillColor(colors.HexColor(col))
        c.rect(cx + 15 + i * 45, cy, 30, v, fill=1, stroke=0)
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 8)
    for i, label in enumerate(["North", "South", "West"]):
        c.drawString(cx + 15 + i * 45, cy - 10, label)
    c.drawString(cx + 40, cy + 135, "Sales by region")
    c.setFont("Helvetica", 10)
    ty = y - 10
    for r, row in enumerate([["Region", "Q1", "Q2"], ["North", "120", "135"], ["South", "98", "110"]]):
        for k, cell in enumerate(row):
            c.drawString(56 + k * 90, ty - r * 14, cell)
    c.showPage()

    # ---- page 2
    header_footer(2)
    c.setFont("Times-Roman", 10)
    for i in range(12):
        c.drawString(56, h - 90 - i * 13, "Left column text continues here for a while.")
        c.drawString(w / 2 + 10, h - 90 - i * 13, "Right column prose sits beside the left one.")
    scan = Image.new("L", (900, 260), 255)
    d = ImageDraw.Draw(scan)
    d.text((30, 40), "SCANNED NOTE", fill=0, font=_font(48))
    d.text((30, 130), "Approved by finance", fill=0, font=_font(40))
    buf = io.BytesIO()
    scan.save(buf, "PNG")
    buf.seek(0)
    c.drawImage(ImageReader(buf), 56, 300, width=360, height=104)
    c.drawString(56, 270, "Digital text below the scanned region stays editable.")
    c.showPage()

    # ---- page 3
    c.setPageSize(landscape(A4))
    header_footer(3)
    c.setFont("Helvetica", 12)
    c.drawString(56, 400, "A landscape page.")
    c.showPage()
    c.save()
    return path


@pytest.fixture(scope="session")
def fidelity_pdf(tmp_path_factory) -> Path:
    return make_fidelity_pdf(tmp_path_factory.mktemp("fidelity") / "fidelity.pdf")
