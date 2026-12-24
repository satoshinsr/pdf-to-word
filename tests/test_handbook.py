"""Regression tests for handbook-style unit specifications.

Modelled on the page layout of awarding-body unit handbooks, with invented content: a label/value block ruled between rows only,
one-column Learning outcome / Assessment criteria boxes drawn as thin filled rectangles,
and footers that wrap differently on odd and even pages. The PDF is generated on the fly.
"""

from __future__ import annotations

import json
import random
import re
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table

from pdf_to_word import cli
from pdf_to_word.converter import convert_pdf
from pdf_to_word.layout import PAGE_FIELD, Word, find_running_lines, sort_by_rows, words_to_fragments
from pdf_to_word.plumber import PlumberOptions, convert_plumber

from .conftest import block_backend

H = 842.0
AIM = [
    "The aim of this made-up unit is to practise",
    "cabling, labelling and record keeping in",
    "equipment rooms that do not really exist.",
]
META = [("UAN:", ["X/000/0000"]), ("Level:", ["3"]), ("Credit value:", ["10"]), ("GLH:", ["60"]), ("Aim:", AIM)]
# (outcome lines, criteria); each item is (label, wrapped lines)
LO = [
    (("1.", ["Understand how the sample equipment room is laid out and", "which cables it uses"]),
     [("1.1", ["explain the difference between patch cables and the fixed", "cables that run between two sample cabinets"]),
      ("1.2", ["describe what each coloured label stands for."])]),
    (("2.", ["Know how to plan and record a cable run in the room"]),
     [("2.1", ["describe two ways to measure a cable run between sample", "cabinets"]),
      ("2.2", ["describe how a finished run is written into the cable log."])]),
    (("3.", ["Be able to label a patch panel"]),
     [("3.1", ["label every port on a sample patch panel"]), ("3.2", ["check the labels against the log."])]),
    (("4.", ["Understand how faults are found on a cable run"]),
     [("4.1", ["explain what a cable tester measures"]), ("4.2", ["describe the order of the checks."])]),
]
TITLE = "Example Awarding Body Level 2/3 Award"


def _item_text(item) -> str:
    return f"{item[0]}\t{' '.join(item[1])}"


def _expected_box(lo) -> list[list[str]]:
    outcome, criteria = lo
    return [
        ["Learning outcome"],
        ["The learner will:\n" + _item_text(outcome)],
        ["Assessment criteria"],
        ["\n".join(["The learner can:", *map(_item_text, criteria)])],
    ]


class _Pen:
    """Draws with top-down coordinates and fills thin rectangles, as Word's PDF export does."""

    def __init__(self, c):
        self.c = c

    def text(self, x, top, s, bold=False, size=11):
        self.c.setFillGray(0)
        self.c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        self.c.drawString(x, H - top - 0.8 * size, s)

    def fill(self, x0, top, x1, bottom, grey=0.5):
        self.c.setFillGray(grey)
        self.c.rect(x0, H - bottom, x1 - x0, bottom - top, stroke=0, fill=1)

    def metadata(self, top):
        for i, (label, value) in enumerate(META):
            self.text(170, top + 3, label, bold=True)
            for k, line in enumerate(value):
                self.text(299, top + 3 + k * 12.4, line, bold=i == 0)
            bottom = top + 4.3 + 12.4 * len(value)
            self.fill(290.8, top, 296.8, bottom, grey=1)  # the invisible gutter
            if i < len(META) - 1:
                self.fill(164.8, bottom, 290.8, bottom + 0.5, grey=0)
                self.fill(290.8, bottom, 296.8, bottom + 0.5, grey=1)
                self.fill(296.8, bottom, 511.7, bottom + 0.5, grey=0)
            top = bottom + 0.5

    def box(self, top, lo):
        outcome, criteria = lo
        for heading, intro, items in (
            ("Learning outcome", "The learner will:", [outcome]),
            ("Assessment criteria", "The learner can:", criteria),
        ):
            self._rule(top)
            self.text(170, top + 3.4, heading, bold=True)
            self._sides(top, top + 17)
            top += 17
            self._rule(top)
            y = top + 3.4
            self.text(170, y, intro)
            for label, lines in items:
                y += 14.4
                indent = 195.8 if "." in label[:-1] else 187.2
                self.text(170, y, label)
                for k, line in enumerate(lines):
                    y += 12.4 if k else 0
                    self.text(indent, y, line)
            self._sides(top, y + 14)
            top = y + 14
        self._rule(top)
        return top

    def _rule(self, y):
        self.fill(165, y, 512, y + 0.5)

    def _sides(self, top, bottom):
        self.fill(164.5, top, 165, bottom + 0.5)
        self.fill(512, top, 512.5, bottom + 0.5)


def make_handbook_pdf(path: Path) -> Path:
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=(595, H))
    pen = _Pen(c)
    pen.text(170, 36, "Unit 101", bold=True, size=16)
    pen.text(283.6, 36, "Structured cabling in the", bold=True, size=16)
    pen.text(283.6, 54.5, "sample equipment room", bold=True, size=16)
    pen.metadata(158)
    pen.box(pen.box(348, LO[0]) + 31, LO[1])
    pen.text(92, 773, "139", size=9)
    pen.text(170, 773, f"{TITLE}/ Certificate/Diplomas in Systems (0000-", size=9)
    pen.text(170, 783, "12/13) - Level 3 & 4 Unit Handbook", size=9)
    c.showPage()
    pen.box(pen.box(48, LO[2]) + 31, LO[3])
    pen.text(149, 783, f"{TITLE} / Certificate / Diplomas in Systems (0000-12/13)", size=9)
    pen.text(151, 795, "- Level 3 & 4 Unit Handbook", size=9)
    pen.text(493, 795, "140", size=9)
    c.showPage()
    c.save()
    return path


def _rows(table: Table) -> list[list[str]]:
    return [[c.text for c in r.cells] for r in table.rows]


def _body(doc) -> list:
    """Body content in document order: paragraph text, or table rows."""
    blocks = [_rows(b) if isinstance(b, Table) else b.text for b in doc.iter_inner_content()]
    return [b for b in blocks if b]


@pytest.fixture(scope="module")
def handbook(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("handbook")
    pdf = make_handbook_pdf(tmp / "unit.pdf")
    stats = convert_plumber(pdf, tmp / "unit.docx")
    return pdf, stats, Document(str(tmp / "unit.docx"))


# --------------------------------------------------------------------------- the whole document
def test_body_is_tables_in_reading_order_with_nothing_else(handbook):
    _pdf, _stats, doc = handbook
    meta = [[label, " ".join(value)] for label, value in META]
    assert _body(doc) == [
        "Unit 101",
        "Structured cabling in the sample equipment room",
        meta,
        *[_expected_box(lo) for lo in LO],
    ]


def test_no_box_is_cropped_to_a_picture(handbook):
    _pdf, stats, doc = handbook
    assert stats["tables"] == 5 and stats["images"] == 0
    assert not doc.element.body.findall(".//" + qn("w:drawing"))


def test_metadata_has_continuous_rules_between_rows_only(handbook):
    _pdf, _stats, doc = handbook
    borders = doc.tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    shown = {b.tag.split("}")[1] for b in borders if b.get(qn("w:val")) == "single"}
    assert shown == {"insideH"}
    widths = [c.width.pt for c in doc.tables[0].rows[0].cells]
    assert widths == pytest.approx([132, 214.9], abs=1)


def test_cells_keep_bold_and_hanging_indent(handbook):
    _pdf, _stats, doc = handbook
    box = doc.tables[1]
    assert box.cell(0, 0).paragraphs[0].runs[0].bold
    intro, item = box.cell(3, 0).paragraphs[:2]
    assert not intro.runs[0].bold
    assert item.paragraph_format.first_line_indent.pt == pytest.approx(-25.8, abs=0.5)


def test_tables_are_separated_and_document_ends_with_a_paragraph(handbook):
    _pdf, _stats, doc = handbook
    tags = [el.tag for el in doc.element.body if el.tag != qn("w:sectPr")]
    assert not any(a == b == qn("w:tbl") for a, b in zip(tags, tags[1:]))
    assert tags[-1] == qn("w:p")


def test_footers_mirror_and_number_from_139(handbook):
    _pdf, _stats, doc = handbook
    section = doc.sections[0]
    assert doc.settings.odd_and_even_pages_header_footer
    odd = [p.text for p in section.footer.paragraphs]
    even = [p.text for p in section.even_page_footer.paragraphs]
    assert odd[0].split("\t")[1].startswith(TITLE) and "Unit Handbook" in odd[1]
    assert even[0].startswith(TITLE) and re.fullmatch(r"- Level 3 & 4 Unit Handbook\t\d+", even[1])
    for part in (section.footer, section.even_page_footer):
        assert part._element.xml.count(" PAGE ") == 1
    starts = [s._sectPr.find(qn("w:pgNumType")) for s in doc.sections]
    assert starts[0].get(qn("w:start")) == "139"
    assert all(s is None for s in starts[1:])  # later sections carry on counting
    assert section.header.is_linked_to_previous  # nothing was mistaken for a header


def test_conversion_is_deterministic(handbook, tmp_path):
    pdf, _stats, _doc = handbook
    xml = []
    for name in ("a", "b"):
        convert_plumber(pdf, tmp_path / f"{name}.docx")
        xml.append(Document(str(tmp_path / f"{name}.docx")).element.body.xml)
    assert xml[0] == xml[1]


# --------------------------------------------------------------------------- contracts
def test_cli_json_overwrite_protection_and_wdac(tmp_path, capsys, monkeypatch):
    block_backend(monkeypatch, "pymupdf")
    pdf, out = make_handbook_pdf(tmp_path / "unit.pdf"), tmp_path / "out.docx"
    args = [str(pdf), "-o", str(out), "--mode", "layout", "--json"]
    assert cli.main(args) == 0
    payload = json.loads(capsys.readouterr().out.strip().splitlines()[-1])
    assert payload["method"] == "pdfplumber"
    assert payload["details"]["tables"] == 5 and payload["details"]["images"] == 0
    before = out.read_bytes()
    assert cli.main(args) == cli.EXIT_EXISTS
    assert out.read_bytes() == before
    assert convert_pdf(pdf, out, mode="auto", overwrite=True).details["tables"] == 5


# --------------------------------------------------------------------------- things that must not become tables
def _draw(path: Path, paint) -> tuple[dict, Document]:
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=(595, H))
    paint(_Pen(c))
    c.showPage()
    c.save()
    out = path.with_suffix(".docx")
    return convert_plumber(path, out, options=PlumberOptions(region_ocr=False)), Document(str(out))


def test_flowchart_stays_a_figure(tmp_path):
    def paint(pen):
        for i, label in enumerate(("Start", "Check", "Finish")):
            pen.c.rect(150, H - 200 - i * 90, 280, 50)
            pen.text(270, 170 + i * 90, label)
            if i:
                pen.c.line(290, H - 200 - i * 90 + 50, 290, H - 200 - (i - 1) * 90)

    stats, doc = _draw(tmp_path / "flow.pdf", paint)
    assert stats["tables"] == 0 and stats["images"] == 1


def test_lone_call_out_box_becomes_a_one_cell_table(tmp_path):
    def paint(pen):
        pen.c.rect(80, H - 160, 400, 60)
        pen.text(90, 110, "Note: wear eye protection at all times in the")
        pen.text(90, 123, "workshop.")
        pen.text(80, 300, "Body text after the box.")

    stats, doc = _draw(tmp_path / "note.pdf", paint)
    assert stats["tables"] == 1 and stats["images"] == 0
    assert "Note: wear eye protection" in doc.tables[0].cell(0, 0).text


def test_white_rules_on_shaded_cells_still_make_a_table(tmp_path):
    def paint(pen):
        pen.fill(80, 100, 400, 160, grey=0.8)
        for y in (100, 120, 140, 160):
            pen.fill(80, y - 0.5, 400, y + 0.5, grey=1)
        for x in (80, 240, 400):
            pen.fill(x - 0.5, 100, x + 0.5, 160, grey=1)
        for r in range(3):
            pen.text(90, 103 + r * 20, f"Name {r}")
            pen.text(250, 103 + r * 20, f"Value {r}")

    _stats, doc = _draw(tmp_path / "shade.pdf", paint)
    assert _rows(doc.tables[0]) == [[f"Name {r}", f"Value {r}"] for r in range(3)]


# --------------------------------------------------------------------------- running lines and order
def _line(text, x0, top, size=10.0):
    words, x = [], x0
    for t in text.split():
        words.append(Word(t, x, x + 5 * len(t), top, top + size, size))
        x += 5 * len(t) + 4
    return words


def _running(pages):
    return find_running_lines([words_to_fragments(p, 600) for p in pages], [800.0] * len(pages), [600.0] * len(pages))


def test_fixed_numbers_in_a_footer_are_not_page_numbers():
    pages = [_line(f"Body {w}", 50, 300) + _line("Level 3 Handbook", 50, 770) for w in ("a", "b", "c")]
    found = _running(pages)
    assert [f.text for f in found.footer] == ["Level 3 Handbook"]
    assert found.first_number == 1 and found.footer_even is None


def test_page_number_inside_a_line_keeps_its_offset():
    pages = [_line("Body", 50, 300) + _line(f"Level 3 Handbook page {n}", 50, 770) for n in (41, 42, 43)]
    found = _running(pages)
    assert [f.text for f in found.footer] == [f"Level 3 Handbook page {PAGE_FIELD}"]
    assert found.first_number == 41


def test_alternating_odd_and_even_headers_are_both_found():
    pages = [_line("Book title" if i % 2 else "Chapter name", 50, 20) + _line("Body", 50, 300) for i in range(5)]
    found = _running(pages)
    assert [f.text for f in found.header] == ["Chapter name"]
    assert [f.text for f in found.header_even] == ["Book title"]
    assert all([f.text for f in p] == ["Body"] for p in found.pages)


def test_unrelated_edge_lines_and_single_pages_stay_in_the_body():
    assert not _running([_line("Title", 50, 20) + _line("Body", 50, 300)]).header
    found = _running([_line(t, 50, 20) + _line("Body", 50, 300) for t in ("Alpha", "Beta")])
    assert not found.header and [f.text for f in found.pages[0]] == ["Alpha", "Body"]


def test_row_order_ignores_jitter_and_input_order():
    words = _line("left", 50, 100.4) + _line("right", 300, 100.0) + _line("next", 50, 113)
    frags = words_to_fragments(words, 600)
    for seed in range(6):
        shuffled = frags[:]
        random.Random(seed).shuffle(shuffled)
        assert [f.text for f in sort_by_rows(shuffled)] == ["left", "right", "next"]
