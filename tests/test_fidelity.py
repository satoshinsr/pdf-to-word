"""Visual-fidelity regression tests for the layout (pdfplumber) and OCR backends.

All PDFs are generated on the fly (see conftest.make_fidelity_pdf).
"""

from __future__ import annotations

import io
import json
import re
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from pdf_to_word import backends, cli
from pdf_to_word.converter import convert_pdf
from pdf_to_word.docxwriter import clean_font_name
from pdf_to_word.figures import ink_figures, vector_figures
from pdf_to_word.ocr import OCROptions
from pdf_to_word.plumber import PlumberOptions, colour_hex, convert_plumber

from .conftest import FIDELITY_BULLETS, block_backend, make_fidelity_pdf, requires_ocr, requires_poppler

EMU_PER_PT = 12700
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


# --------------------------------------------------------------------------- helpers
def _convert(pdf: Path, out: Path, ocr: bool = False, **opts) -> tuple[dict, Document]:
    stats = convert_plumber(pdf, out, ocr_options=OCROptions() if ocr else None, options=PlumberOptions(**opts))
    return stats, Document(str(out))


def _anchors(doc: Document) -> list:
    return doc.element.body.findall(".//wp:anchor", NS)


def _anchor_geom(anchor) -> dict:
    pos_h = anchor.find("wp:positionH", NS)
    pos_v = anchor.find("wp:positionV", NS)
    ext = anchor.find("wp:extent", NS)
    return {
        "x": int(pos_h.find("wp:posOffset", NS).text) / EMU_PER_PT,
        "y": int(pos_v.find("wp:posOffset", NS).text) / EMU_PER_PT,
        "cx": int(ext.get("cx")) / EMU_PER_PT,
        "cy": int(ext.get("cy")) / EMU_PER_PT,
        "rel_h": pos_h.get("relativeFrom"),
        "behind": anchor.get("behindDoc"),
    }


def _all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        parts += [c.text for r in t.rows for c in r.cells]
    return "\n".join(parts)


@pytest.fixture(scope="module")
def layout_doc(tmp_path_factory, fidelity_pdf):
    out = tmp_path_factory.mktemp("layout") / "fidelity.docx"
    return _convert(fidelity_pdf, out)


# --------------------------------------------------------------------------- geometry
def test_page_size_orientation_and_margins(layout_doc):
    _stats, doc = layout_doc
    secs = [s for s in doc.sections if s.start_type is not None]
    # one "new page" section per PDF page (continuous sections are only for column bands)
    pages = [s for s in doc.sections if s.start_type != 0]  # 0 == CONTINUOUS
    assert len(pages) == 3
    a4 = (Pt(595.28), Pt(841.89))
    for s in pages[:2]:
        assert abs(s.page_width - a4[0]) < Pt(1) and abs(s.page_height - a4[1]) < Pt(1)
        assert s.orientation == 0  # portrait
    land = pages[2]
    assert abs(land.page_width - a4[1]) < Pt(1) and abs(land.page_height - a4[0]) < Pt(1)
    assert land.orientation == 1  # landscape
    # left margin follows the content (text starts at x=56pt), not Word's 1-inch default
    assert abs(pages[0].left_margin.pt - 56) < 3
    assert secs


def test_running_header_and_footer_with_page_field(layout_doc):
    _stats, doc = layout_doc
    body = "\n".join(p.text for p in doc.paragraphs)
    assert "ACME Ltd - Internal report" not in body
    assert not re.search(r"^Page \d$", body, re.M)
    header = doc.sections[0].header
    assert "ACME Ltd - Internal report" in "\n".join(p.text for p in header.paragraphs)
    footer_xml = doc.sections[0].footer._element.xml
    assert "PAGE" in footer_xml and "fldChar" in footer_xml


def test_heading_font_size_and_colour(layout_doc):
    _stats, doc = layout_doc
    heading = next(p for p in doc.paragraphs if p.text == "Quarterly Review")
    assert heading.style.name.startswith("Heading")
    run = heading.runs[0]
    assert run.font.name == "Arial"
    assert abs(run.font.size.pt - 20) < 0.6
    assert str(run.font.color.rgb) == "1F4E79"
    body = next(p for p in doc.paragraphs if p.text.startswith("This report summarises"))
    assert body.runs[0].font.name == "Times New Roman"
    assert abs(body.runs[0].font.size.pt - 11) < 0.6


def test_bullets_become_list_paragraphs_without_glyphs(layout_doc):
    _stats, doc = layout_doc
    bullets = [p for p in doc.paragraphs if p.style.name == "List Bullet"]
    assert [p.text for p in bullets] == FIDELITY_BULLETS
    assert not any("\u2022" in p.text or "(cid:" in p.text for p in doc.paragraphs)


def test_borderless_table_is_a_real_table(layout_doc):
    _stats, doc = layout_doc
    rows = [[c.text for c in r.cells] for r in doc.tables[0].rows]
    assert rows == [["Region", "Q1", "Q2"], ["North", "120", "135"], ["South", "98", "110"]]


def test_two_columns_written_as_word_columns(layout_doc):
    _stats, doc = layout_doc
    xml = doc.element.body.xml
    assert re.search(r'<w:cols [^>]*w:num="2"', xml)
    assert 'w:type="column"' in xml  # explicit column break before the right column
    texts = [p.text for p in doc.paragraphs]
    left = next(i for i, t in enumerate(texts) if t.startswith("Left column"))
    right = next(i for i, t in enumerate(texts) if t.startswith("Right column"))
    assert left < right  # whole left column reads before the right one


# --------------------------------------------------------------------------- images and figures
def test_raster_photo_is_anchored_at_source_position(layout_doc):
    _stats, doc = layout_doc
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    photo = [g for g in geoms if abs(g["cx"] - 300) < 2 and abs(g["cy"] - 150) < 2]
    assert len(photo) == 1, geoms
    g = photo[0]
    assert g["rel_h"] == "page" and abs(g["x"] - 56) < 1.5
    # aspect ratio preserved exactly (2:1)
    assert abs(g["cx"] / g["cy"] - 2.0) < 0.02


def test_raw_jpeg_is_embedded_without_recompression(layout_doc, fidelity_pdf):
    import pdfplumber

    _stats, doc = layout_doc
    with pdfplumber.open(str(fidelity_pdf)) as pdf:
        src = pdf.pages[0].images[0]["stream"].get_data()  # filters other than DCTDecode undone
    assert src[:2] == b"\xff\xd8"
    blobs = [rel.target_part.blob for rel in doc.part.rels.values() if "image" in rel.reltype]
    assert src in blobs


def test_vector_chart_is_one_picture_and_labels_not_duplicated(layout_doc):
    stats, doc = layout_doc
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    chart = [g for g in geoms if 370 <= g["x"] <= 385 and g["cx"] > 150]
    assert len(chart) == 1, geoms
    text = _all_text(doc)
    assert "Sales by region" not in text
    # the table still has "North"/"South" as text, but no stray chart label line remains
    assert not any(p.text.strip() in {"North South West", "North", "West"} for p in doc.paragraphs)
    assert stats["images"] >= 2


def test_scanned_region_kept_as_picture_when_ocr_disabled(layout_doc):
    stats, doc = layout_doc
    assert stats.get("ocr_regions", 0) == 0
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    assert any(abs(g["cx"] - 360) < 2 and abs(g["cy"] - 104) < 2 for g in geoms)
    assert "Digital text below the scanned region stays editable." in _all_text(doc)


@requires_ocr
@pytest.mark.integration
def test_mixed_page_region_ocr_keeps_digital_text(tmp_path, fidelity_pdf):
    stats, doc = _convert(fidelity_pdf, tmp_path / "ocr.docx", ocr=True)
    assert stats["ocr_regions"] == 1
    text = _all_text(doc)
    assert "SCANNED NOTE" in text and "Approved by finance" in text
    assert "Digital text below the scanned region stays editable." in text
    # the OCR'd region replaces its picture: no 360x104 image left
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    assert not any(abs(g["cx"] - 360) < 2 and abs(g["cy"] - 104) < 2 for g in geoms)
    # the rest of the page is still digital: two-column body text survives
    assert text.count("Left column text continues here") == 12


def test_images_disabled_keeps_all_text(tmp_path, fidelity_pdf):
    stats, doc = _convert(fidelity_pdf, tmp_path / "noimg.docx", images=False, figures=False)
    assert stats["images"] == 0
    text = _all_text(doc)
    assert "Sales by region" in text  # chart labels stay as text when no picture covers them


# --------------------------------------------------------------------------- backgrounds
def _background_pdf(path: Path, cover: float) -> Path:
    from PIL import Image
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    w, h = A4
    c = canvas.Canvas(str(path), pagesize=A4)
    bg = Image.new("RGB", (200, 200), (230, 240, 255))
    buf = io.BytesIO()
    bg.save(buf, "PNG")
    buf.seek(0)
    # a full-width panel from the top of the page covering ``cover`` of its area
    c.drawImage(ImageReader(buf), 0, h * (1 - cover), width=w, height=h * cover)
    c.setFont("Helvetica", 11)
    for i in range(20):
        c.drawString(40, h - 60 - i * 14, f"Overlay sentence number {i} sits on the tinted panel.")
    c.showPage()
    c.save()
    return path


def test_full_page_background_dropped_text_kept(tmp_path):
    pdf = _background_pdf(tmp_path / "bg.pdf", cover=0.95)
    stats, doc = _convert(pdf, tmp_path / "bg.docx")
    assert stats.get("backgrounds_dropped") == 1
    assert stats["images"] == 0
    assert _all_text(doc).count("Overlay sentence number") == 20


def test_partial_background_rendered_behind_editable_text(tmp_path):
    pdf = _background_pdf(tmp_path / "panel.pdf", cover=0.5)
    stats, doc = _convert(pdf, tmp_path / "panel.docx")
    assert _all_text(doc).count("Overlay sentence number") == 20  # no text lost to the picture
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    assert len(geoms) == 1 and geoms[0]["behind"] == "1"


# --------------------------------------------------------------------------- WDAC / renderer fallbacks
def test_wdac_pymupdf_blocked_layout_still_keeps_images(tmp_path, monkeypatch, fidelity_pdf):
    block_backend(monkeypatch, "pymupdf")
    out = tmp_path / "wdac.docx"
    result = convert_pdf(fidelity_pdf, out, mode="auto", ocr_options=OCROptions())
    assert result.method == "pdfplumber"
    assert result.details["images"] >= 2
    doc = Document(str(out))
    assert len(_anchors(doc)) >= 2
    assert "Quarterly Review" in _all_text(doc)


@requires_poppler
def test_pypdfium2_blocked_falls_back_to_poppler(tmp_path, monkeypatch, fidelity_pdf):
    from pdf_to_word.render import PageRenderer

    block_backend(monkeypatch, "pypdfium2")
    with PageRenderer(fidelity_pdf) as r:
        assert r.engine == "poppler"
        assert not r.can_hide_text
    stats, doc = _convert(fidelity_pdf, tmp_path / "poppler.docx")
    assert stats["images"] >= 2
    assert backends.probe("pypdfium2").state == backends.BLOCKED


def test_no_renderer_skips_pictures_but_keeps_text(tmp_path, monkeypatch, fidelity_pdf):
    from pdf_to_word import deps

    block_backend(monkeypatch, "pypdfium2")
    monkeypatch.setattr(deps, "find_poppler_dir", lambda *a, **k: (None, False))
    stats, doc = _convert(fidelity_pdf, tmp_path / "norender.docx")
    text = _all_text(doc)
    assert stats.get("pictures_skipped", 0) >= 1
    assert "Quarterly Review" in text
    assert "Digital text below the scanned region stays editable." in text
    # without a picture, the chart labels must survive as text rather than vanish
    assert "Sales by region" in text


def test_wdac_safe_disable_env_routes_to_layout(tmp_path, monkeypatch, fidelity_pdf):
    monkeypatch.setenv("PDF_TO_WORD_DISABLE_BACKENDS", "pymupdf")
    out = tmp_path / "safe.docx"
    result = convert_pdf(fidelity_pdf, out, mode="auto", ocr_options=OCROptions())
    assert result.method == "pdfplumber"
    assert backends.probe("pymupdf").state == backends.DISABLED


# --------------------------------------------------------------------------- CLI contract
def test_cli_json_includes_details(tmp_path, capsys, fidelity_pdf):
    out = tmp_path / "cli.docx"
    code = cli.main([str(fidelity_pdf), "-o", str(out), "--mode", "layout", "--json"])
    assert code == 0
    payload = json.loads(capsys.readouterr().out.strip().splitlines()[-1])
    assert payload["status"] == "ok" and payload["method"] == "pdfplumber"
    assert payload["details"]["images"] >= 2 and payload["details"]["tables"] == 1


def test_native_mode_does_not_region_ocr(tmp_path, monkeypatch, fidelity_pdf):
    block_backend(monkeypatch, "pymupdf")  # force pdfplumber inside native mode
    out = tmp_path / "native.docx"
    result = convert_pdf(fidelity_pdf, out, mode="native", ocr_options=OCROptions())
    assert result.method == "pdfplumber"
    assert result.details.get("ocr_regions", 0) == 0


# --------------------------------------------------------------------------- unit helpers
@pytest.mark.parametrize(
    "name, family",
    [
        ("ABCDEF+Helvetica-Bold", "Arial"),
        ("Times-Roman", "Times New Roman"),
        ("Courier-Oblique", "Courier New"),
        ("BCDEFG+Calibri,Bold", "Calibri"),
        ("ArialMT", "Arial"),
        ("SegoeUI-Semibold", "Segoe UI"),
        (None, None),
    ],
)
def test_clean_font_name(name, family):
    assert clean_font_name(name) == family


@pytest.mark.parametrize(
    "value, hexval",
    [
        ((0,), None),  # black stays automatic
        ((0.5,), "808080"),
        ((0.1216, 0.3059, 0.4745), "1F4E79"),
        ((0, 1, 1, 0), "FF0000"),
        ("pattern", None),
        (None, None),
    ],
)
def test_colour_hex(value, hexval):
    assert colour_hex(value) == hexval


def _rect(x0, top, x1, bottom, kind="rect"):
    return {"x0": x0, "top": top, "x1": x1, "bottom": bottom, "object_type": kind}


def test_vector_figures_groups_chart_and_ignores_underline():
    chart = [_rect(100, 100, 260, 101, "line"), _rect(100, 0 + 100, 101, 230, "line")]
    chart += [_rect(110 + i * 40, 150, 140 + i * 40, 230) for i in range(3)]
    underline = [_rect(300, 400, 420, 401, "line")]
    figs = vector_figures(chart + underline, word_boxes=[], page_w=595, page_h=842)
    assert len(figs) == 1
    x0, top, x1, bottom = figs[0]
    assert x0 <= 100.5 and x1 >= 259 and top <= 100.5 and bottom >= 229


def test_vector_figures_skip_table_rulings_and_text_boxes():
    grid = [_rect(50, 50 + i * 20, 300, 50 + i * 20, "line") for i in range(5)]
    assert vector_figures(grid, [], 595, 842, exclude=[(50, 50, 300, 130)]) == []
    shaded = [_rect(50, 300, 300, 340), _rect(50, 300, 300, 301, "line"), _rect(50, 339, 300, 340, "line")]
    words = [(55, 305, 295, 335)]
    assert vector_figures(shaded, words, 595, 842) == []


def test_vector_figures_skip_page_background():
    assert vector_figures([_rect(0, 0, 595, 842)] * 3, [], 595, 842) == []


def test_ink_figures_finds_photo_not_text():
    from PIL import Image, ImageDraw

    img = Image.new("L", (1000, 1000), 255)
    d = ImageDraw.Draw(img)
    d.rectangle([500, 500, 800, 800], fill=60)  # 1.5in x 1.5in "photo" at 200dpi
    d.rectangle([100, 100, 400, 130], fill=0)  # a "text line", covered by a word box
    figs = ink_figures(img, [(95, 95, 405, 135)], dpi=200)
    assert len(figs) == 1
    x0, y0, x1, y1 = figs[0]
    assert x0 <= 500 and y0 <= 500 and x1 >= 800 and y1 >= 800


# --------------------------------------------------------------------------- OCR backend
@requires_ocr
@pytest.mark.integration
def test_ocr_backend_keeps_page_size_and_photo(tmp_path):
    from PIL import Image, ImageDraw

    from .conftest import _font

    img = Image.new("RGB", (1654, 2339), "white")  # A4 at 200 dpi
    d = ImageDraw.Draw(img)
    d.text((150, 150), "Scanned Heading", fill="black", font=_font(64))
    d.text((150, 300), "Body text on a scanned page stays editable.", fill="black", font=_font(36))
    for x in range(400):
        d.line([(600 + x, 700), (600 + x, 1000)], fill=(x % 255, 80, 160))
    pdf = tmp_path / "scan.pdf"
    img.save(str(pdf), "PDF", resolution=200.0)
    out = tmp_path / "scan.docx"
    result = convert_pdf(pdf, out, mode="ocr", ocr_options=OCROptions(dpi=200))
    assert result.method == "ocr"
    doc = Document(str(out))
    s = doc.sections[0]
    assert abs(s.page_width.pt - 595.4) < 3 and abs(s.page_height.pt - 842) < 3
    text = _all_text(doc)
    assert "Scanned Heading" in text and "stays editable" in text
    geoms = [_anchor_geom(a) for a in _anchors(doc)]
    assert any(abs(g["cx"] - 144) < 12 and abs(g["cy"] - 108) < 12 for g in geoms), geoms
