"""Layout reconstruction shared by the pdfplumber and OCR backends."""

from pathlib import Path

import pytest

from pdf_to_word.layout import Paragraph, TableBlock, Word, layout_page, write_docx
from pdf_to_word.ocr import data_to_words, ocr_page_elements, remove_rules, OCROptions

from .conftest import RICH_TABLE, make_rich_pdf, make_two_column_pdf, requires_ocr


def _line(text, x0, top, size=10.0, bold=False, group=None, char_w=5.0):
    """Lay out words of ``text`` left to right starting at x0."""
    words, x = [], x0
    for t in text.split():
        w = len(t) * char_w
        words.append(Word(t, x, x + w, top, top + size, size, bold, group))
        x += w + char_w
    return words


def _texts(elements):
    return [e.text if isinstance(e, Paragraph) else e.rows for e in elements]


def test_wrapped_lines_join_into_one_paragraph_with_dehyphenation():
    words = _line("The committee met on Monday and agreed the new bud-", 50, 100)
    words += _line("get for the coming year without any further changes.", 50, 112)
    words += _line("A new paragraph starts after a blank line.", 50, 140)
    els = layout_page(words, 600)
    assert _texts(els) == [
        "The committee met on Monday and agreed the new budget for the coming year without any further changes.",
        "A new paragraph starts after a blank line.",
    ]


def test_heading_levels_from_font_size_and_bold():
    words = _line("Big Title", 50, 50, size=20)
    words += _line("Section heading", 50, 90, size=14)
    words += _line("Bold label", 50, 120, bold=True)
    words += _line("Body text that runs along the line as normal prose does.", 50, 140)
    els = layout_page(words, 600)
    assert [(e.text, e.heading) for e in els] == [
        ("Big Title", 1),
        ("Section heading", 2),
        ("Bold label", 3),
        ("Body text that runs along the line as normal prose does.", 0),
    ]


def test_bullets_become_list_paragraphs_without_the_glyph():
    words = _line("- first item", 50, 100) + _line("\u2022 second item", 50, 112) + _line("(cid:127) third", 50, 124)
    els = layout_page(words, 600)
    assert _texts(els) == ["first item", "second item", "third"]
    assert all(e.list_style == "bullet" for e in els)


def test_two_columns_read_left_then_right():
    words = []
    for i in range(6):
        words += _line(f"left column line {i} with enough words", 40, 100 + i * 12, char_w=4)
        words += _line(f"right column line {i} with enough words", 330, 100 + i * 12, char_w=4)
    els = layout_page(words, 600)
    assert len(els) == 2
    assert els[0].text.startswith("left column line 0") and "line 5" in els[0].text
    assert els[1].text.startswith("right column line 0")


def test_aligned_short_cells_become_table_but_prose_does_not():
    words = []
    for r, row in enumerate(RICH_TABLE):
        for c, cell in enumerate(row):
            words += _line(cell, 60 + c * 120, 200 + r * 14)
    words += _line("A closing sentence that is long enough to be prose and not a cell.", 60, 300)
    els = layout_page(words, 600)
    tables = [e for e in els if isinstance(e, TableBlock)]
    assert len(tables) == 1 and tables[0].rows == RICH_TABLE
    assert isinstance(els[-1], Paragraph)


def test_data_to_words_uses_line_height_and_drops_specks():
    data = {
        "text": ["", "Hello", "world", "|", "Next"],
        "conf": ["-1", "96", "91.5", "12", "88"],
        "left": [0, 10, 70, 300, 10],
        "top": [0, 10, 12, 10, 60],
        "width": [0, 50, 55, 3, 40],
        "height": [0, 30, 22, 40, 25],
        "block_num": [1, 1, 1, 1, 1],
        "par_num": [1, 1, 1, 1, 2],
        "line_num": [1, 1, 1, 1, 1],
    }
    words = data_to_words(data)
    assert [w.text for w in words] == ["Hello", "world", "Next"]
    assert words[0].size == words[1].size == 30  # line height, not glyph height
    assert words[2].group == (1, 2)


def test_remove_rules_whitens_grid_but_keeps_text():
    from PIL import Image, ImageDraw

    img = Image.new("L", (900, 600), 255)
    d = ImageDraw.Draw(img)
    d.line([(50, 100), (850, 100)], fill=0, width=3)  # horizontal rule
    d.line([(400, 50), (400, 550)], fill=0, width=3)  # vertical rule
    d.rectangle([100, 300, 112, 330], fill=0)  # a glyph-sized blob
    out = remove_rules(img, dpi=300)
    assert out.getpixel((300, 100)) == 255 and out.getpixel((400, 400)) == 255
    assert out.getpixel((105, 315)) == 0


def test_write_docx_tables_headings(tmp_path):
    out = tmp_path / "x.docx"
    stats = write_docx(
        [[Paragraph("Title", heading=1), TableBlock([["a", "b"], ["c", None]], 0, 1, 0, 1), Paragraph("End")]],
        out,
    )
    assert stats == {"paragraphs": 1, "headings": 1, "tables": 1, "images": 0}
    from docx import Document

    doc = Document(str(out))
    assert doc.paragraphs[0].style.name == "Heading 1"
    # None marks a cell spanned by its left neighbour: written as a real merge.
    assert [[c.text for c in r.cells] for r in doc.tables[0].rows] == [["a", "b"], ["c", "c"]]
    assert 'w:gridSpan w:val="2"' in doc.tables[0].rows[1]._tr.xml


def _scan(pdf: Path, dpi=200):
    from pdf2image import convert_from_path

    return convert_from_path(str(pdf), dpi=dpi)[0]


@requires_ocr
@pytest.mark.integration
def test_real_ocr_layout_table_heading(tmp_path):
    img = _scan(make_rich_pdf(tmp_path / "rich.pdf"), dpi=300)
    els = ocr_page_elements(img, OCROptions(dpi=300))
    headings = [e.text for e in els if isinstance(e, Paragraph) and e.heading]
    assert "Annual Operations Summary" in headings
    tables = [e for e in els if isinstance(e, TableBlock)]
    assert len(tables) == 1
    rows = tables[0].rows
    assert len(rows) == 4 and len(rows[0]) == 3
    assert rows[1][0] == "North" and rows[3][2] == "150"


@requires_ocr
@pytest.mark.integration
def test_real_ocr_two_columns_in_reading_order(tmp_path):
    img = _scan(make_two_column_pdf(tmp_path / "cols.pdf"), dpi=300)
    els = [e for e in ocr_page_elements(img, OCROptions(dpi=300)) if isinstance(e, Paragraph)]
    assert len(els) == 2
    assert els[0].text.startswith("LEFTCOLUMN") and els[1].text.startswith("RIGHTCOLUMN")
    assert "Beta" not in els[0].text
