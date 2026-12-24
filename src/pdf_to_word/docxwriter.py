"""Render PageLayout objects into a .docx that matches the PDF's geometry.

* one Word section per PDF page (size, orientation, margins), continuous sections
  for two-column bands with explicit column widths and a column break
* paragraphs with exact spacing before, line pitch, alignment, indents, list style,
  and runs carrying font family, size, bold/italic and colour
* pictures anchored at their exact page position (square wrap; backgrounds behind
  text), in paint order
* tables with column widths, merged cells, grid or borderless style
* running headers/footers, with page numbers as PAGE fields, the PDF's first page
  number, and separate even-page versions for mirrored layouts

Plain element lists (no geometry) are still accepted and written as flowing text
with page breaks, as before.
"""

from __future__ import annotations

import io
import logging
import re
from pathlib import Path
from typing import Optional, Sequence

from .layout import PAGE_FIELD, Band, ImageBlock, PageLayout, Paragraph, Run, TableBlock

log = logging.getLogger(__name__)

EMU_PER_PT = 12700
MAX_SPACING_PT = 1580.0  # Word's limit for space before/after
CELL_MARGIN_PT = 5.4  # Word's default left/right cell padding


def write_document(
    pages: Sequence,
    docx_path: Path,
    title: Optional[str] = None,
    comment: str = "Converted from PDF by pdf-to-word",
    empty_page_note: Optional[str] = None,
) -> dict:
    from docx import Document
    from docx.shared import Pt

    document = Document()
    document.styles["Normal"].font.size = Pt(11)
    pf = document.styles["Normal"].paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if title:
        document.core_properties.title = title
    document.core_properties.comments = comment

    stats = {"paragraphs": 0, "headings": 0, "tables": 0, "images": 0}
    writer = _Writer(document, stats)
    if pages and all(isinstance(p, PageLayout) for p in pages):
        for idx, page in enumerate(pages):
            writer.page(page, first=idx == 0)
        writer.running(pages)
        writer.close()
    else:
        for idx, elements in enumerate(pages):
            elements = elements.elements if isinstance(elements, PageLayout) else elements
            if idx > 0:
                document.add_page_break()
            if not elements:
                if empty_page_note:
                    document.add_paragraph(empty_page_note.format(n=idx + 1))
                continue
            for el in elements:
                writer.element(el, None, 0.0)
    document.save(str(docx_path))
    return stats


class _Writer:
    def __init__(self, document, stats: dict):
        self.doc = document
        self.stats = stats
        self.z = 0
        self.unit = 1.0
        self.size_factor = 1.0
        self.page_layout: Optional[PageLayout] = None

    # ------------------------------------------------------------------ pages
    def page(self, page: PageLayout, first: bool) -> None:
        from docx.enum.section import WD_SECTION

        self.page_layout = page
        self.unit = page.unit_pt
        self.size_factor = getattr(page, "size_factor", 1.0)
        anchor_para = None
        bands = page.bands or [Band()]
        for b_idx, band in enumerate(bands):
            if first and b_idx == 0:
                section = self.doc.sections[0]
            else:
                section = self.doc.add_section(WD_SECTION.NEW_PAGE if b_idx == 0 else WD_SECTION.CONTINUOUS)
                _shrink_section_break(self.doc)
            self._geometry(section, page)
            if band.columns == 2:
                widths = self._set_columns(section, page, band)
                left_x = page.margins[0]
                right_x = left_x + widths[0] + widths[1]
                for el in band.left:
                    p = self.element(el, left_x, page.margins[0])
                    anchor_para = anchor_para or p
                for i, el in enumerate(band.right):
                    p = self.element(el, right_x, page.margins[0], column_break=i == 0)
                    anchor_para = anchor_para or p
            else:
                _set_cols(section, 1)
                for el in band.elements:
                    p = self.element(el, page.margins[0], page.margins[0])
                    anchor_para = anchor_para or p
        if anchor_para is None:
            anchor_para = self._spacer(0.0)
        for img in sorted(page.images, key=lambda i: i.z):
            self.image(anchor_para, img)

    def _geometry(self, section, page: PageLayout) -> None:
        from docx.enum.section import WD_ORIENT
        from docx.shared import Pt

        u = self.unit
        section.orientation = WD_ORIENT.LANDSCAPE if page.width > page.height else WD_ORIENT.PORTRAIT
        section.page_width = Pt(page.width * u)
        section.page_height = Pt(page.height * u)
        left, top, right, bottom = page.margins
        section.left_margin = Pt(left * u)
        section.right_margin = Pt(right * u)
        section.top_margin = Pt(top * u)
        section.bottom_margin = Pt(bottom * u)
        if page.header:
            section.header_distance = Pt(max(9.0, min(p.top for p in page.header) * u))
        if page.footer:
            section.footer_distance = Pt(max(9.0, (page.height - max(p.bottom for p in page.footer)) * u))

    def _set_columns(self, section, page: PageLayout, band: Band) -> tuple:
        u = self.unit
        text_w = page.width - page.margins[0] - page.margins[2]
        left_w = max(band.col_left[1] - page.margins[0], text_w * 0.2)
        gap = max(band.col_right[0] - band.col_left[1], 6.0 / u)
        right_w = text_w - left_w - gap
        if right_w < text_w * 0.2:  # inconsistent geometry: fall back to equal columns
            gap = max(min(gap, text_w * 0.1), 6.0 / u)
            left_w = right_w = (text_w - gap) / 2
        _set_cols(section, 2, [left_w * u, right_w * u], gap * u)
        return (left_w, gap, right_w)

    # ------------------------------------------------------------------ elements
    def element(self, el, col_x: Optional[float], margin_left: float, column_break: bool = False):
        if isinstance(el, TableBlock):
            p = None
            if col_x is not None or column_break:
                # this paragraph also keeps Word from fusing two neighbouring tables
                p = self._spacer(el.space_before * self.unit, column_break=column_break)
            self.table(el, col_x)
            return p
        return self.paragraph(el, col_x, column_break=column_break)

    def paragraph(self, el: Paragraph, col_x: Optional[float], column_break: bool = False):
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
        from docx.shared import Pt

        u = self.unit
        if el.heading:
            p = self.doc.add_paragraph(style=f"Heading {el.heading}")
            self.stats["headings"] += 1
        else:
            style = "List Bullet" if el.list_style == "bullet" else None
            try:
                p = self.doc.add_paragraph(style=style)
            except KeyError:
                p = self.doc.add_paragraph()
            self.stats["paragraphs"] += 1
        if column_break:
            p.add_run().add_break(WD_BREAK.COLUMN)

        geometric = col_x is not None
        fmt = p.paragraph_format
        if geometric or el.heading:
            fmt.space_after = Pt(0)
            fmt.space_before = Pt(min(MAX_SPACING_PT, max(0.0, el.space_before * u)))
            fmt.keep_with_next = False
        if geometric:
            align = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT,
                     "justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "left": WD_ALIGN_PARAGRAPH.LEFT}.get(el.align or "left")
            fmt.alignment = align
            if el.align in (None, "left", "justify") or el.list_style:
                x_rest = el.x_rest if el.x_rest is not None else el.x0
                x_first = el.x_first if el.x_first is not None else el.x0
                fmt.left_indent = Pt(max(0.0, (x_rest - col_x) * u))
                fmt.first_line_indent = Pt((x_first - x_rest) * u)
            else:
                fmt.left_indent = Pt(0)
                fmt.first_line_indent = Pt(0)
            size_pt = (el.size or 0) * u * self.size_factor
            if el.line_pitch and size_pt:
                pitch_pt = el.line_pitch * u
                fmt.line_spacing = Pt(pitch_pt)
                fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY if pitch_pt >= 1.05 * size_pt else WD_LINE_SPACING.AT_LEAST

        runs = el.runs or [Run(el.text, size=el.size, bold=el.bold)]
        for r in runs:
            self._run(p, r, default_bold=el.bold and not el.heading)
        return p

    def _run(self, p, r: Run, default_bold: bool = False) -> None:
        parts = r.text.split(PAGE_FIELD)
        for i, part in enumerate(parts):
            if i > 0:
                _add_page_field(p, r, self)
            if part:
                run = p.add_run(part)
                self._style_run(run, r, default_bold)

    def _style_run(self, run, r: Run, default_bold: bool = False) -> None:
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor

        if r.bold or default_bold:
            run.bold = True
        if r.italic:
            run.italic = True
        if r.size and self.page_layout is not None:
            pt = round(r.size * self.unit * self.size_factor * 2) / 2
            if 4 <= pt <= 400:
                run.font.size = Pt(pt)
        if r.font:
            run.font.name = r.font
            rpr = run._element.get_or_add_rPr()
            fonts = rpr.find(qn("w:rFonts"))
            if fonts is not None:
                fonts.set(qn("w:cs"), r.font)
                fonts.set(qn("w:eastAsia"), r.font)
        if r.color:
            try:
                run.font.color.rgb = RGBColor.from_string(r.color.upper())
            except ValueError:
                pass

    def _spacer(self, space_before_pt: float, column_break: bool = False):
        """A near-zero-height paragraph that carries spacing, anchors or a column break."""
        from docx.enum.text import WD_BREAK, WD_LINE_SPACING
        from docx.shared import Pt

        p = self.doc.add_paragraph()
        fmt = p.paragraph_format
        fmt.space_before = Pt(min(MAX_SPACING_PT, max(0.0, space_before_pt)))
        fmt.space_after = Pt(0)
        fmt.line_spacing = Pt(1)
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        run = p.add_run()
        run.font.size = Pt(1)
        if column_break:
            run.add_break(WD_BREAK.COLUMN)
        return p

    def table(self, el: TableBlock, col_x: Optional[float]) -> None:
        from docx.enum.table import WD_ROW_HEIGHT_RULE
        from docx.shared import Pt

        rows = [list(r) for r in el.rows if r]
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        rows = [r + [""] * (ncols - len(r)) for r in rows]
        table = self.doc.add_table(rows=len(rows), cols=ncols)
        if el.borders:
            try:
                table.style = "Table Grid"
            except (KeyError, ValueError):
                pass
            if el.rules == "rows" or el.rule_color:
                _table_borders(table, el.rules, el.rule_color)
        for i, r in enumerate(rows):
            for j, value in enumerate(r):
                if value is None:
                    continue
                cell = table.cell(i, j)
                paras = el.cells[i][j] if el.cells and i < len(el.cells) and j < len(el.cells[i]) else None
                if paras and col_x is not None:
                    self._cell(cell, paras)
                    continue
                cell.text = str(value).strip()
                for para in cell.paragraphs:
                    para.paragraph_format.space_after = Pt(0)
                    for run in para.runs:
                        if el.size and col_x is not None:
                            run.font.size = Pt(round(el.size * self.unit * self.size_factor * 2) / 2)
                        if el.font:
                            run.font.name = el.font
        # merged cells: None continues the cell on its left
        for i, r in enumerate(rows):
            start = None
            for j, value in enumerate(r):
                if value is None and start is not None:
                    table.cell(i, start).merge(table.cell(i, j))
                elif value is not None:
                    start = j
        if el.col_widths and col_x is not None:
            table.autofit = False
            widths = list(el.col_widths) + [el.col_widths[-1]] * (ncols - len(el.col_widths))
            for j in range(ncols):
                w = Pt(max(12.0, widths[j] * self.unit))
                for i in range(len(rows)):
                    try:
                        table.cell(i, j).width = w
                    except IndexError:
                        pass
            if el.row_heights and len(el.row_heights) == len(rows):
                for row, height in zip(table.rows, el.row_heights):
                    row.height = Pt(max(1.0, height * self.unit))
                    row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            if el.x0 > col_x:
                _table_indent(table, (el.x0 - col_x) * self.unit)
        if col_x is None:
            self.doc.add_paragraph()  # keep following text out of the table (flow mode)
        self.stats["tables"] += 1

    def _cell(self, cell, paras: Sequence[Paragraph]) -> None:
        """Formatted cell content: one Word paragraph per logical paragraph."""
        from docx.enum.text import WD_LINE_SPACING
        from docx.shared import Pt

        u = self.unit
        for k, el in enumerate(paras):
            p = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
            fmt = p.paragraph_format
            fmt.space_before = Pt(min(MAX_SPACING_PT, el.space_before * u))
            fmt.space_after = Pt(0)
            x_first, x_rest = (el.x_first or 0.0) * u, (el.x_rest or 0.0) * u
            fmt.left_indent = Pt(max(-CELL_MARGIN_PT, x_rest - CELL_MARGIN_PT))
            fmt.first_line_indent = Pt(x_first - x_rest)
            size_pt = (el.size or 0) * u * self.size_factor
            if el.line_pitch and size_pt:
                pitch_pt = el.line_pitch * u
                fmt.line_spacing = Pt(pitch_pt)
                fmt.line_spacing_rule = (
                    WD_LINE_SPACING.EXACTLY if pitch_pt >= 1.05 * size_pt else WD_LINE_SPACING.AT_LEAST
                )
            for r in el.runs:
                self._run(p, r)

    # ------------------------------------------------------------------ images
    def image(self, paragraph, img: ImageBlock) -> None:
        u = self.unit
        cx = int(max(1.0, (img.x1 - img.x0) * u) * EMU_PER_PT)
        cy = int(max(1.0, (img.bottom - img.top) * u) * EMU_PER_PT)
        x = int(max(0.0, img.x0 * u) * EMU_PER_PT)
        y = int(max(0.0, img.top * u) * EMU_PER_PT)
        self.z += 1
        try:
            _anchor_picture(paragraph, img.data, x, y, cx, cy, self.z, behind=img.behind_text)
        except Exception as exc:  # an unreadable image must not fail the document
            log.warning("Skipped an image that python-docx could not embed: %s", exc)
            return
        self.stats["images"] += 1

    # ------------------------------------------------------------------ header / footer
    def running(self, pages: Sequence[PageLayout]) -> None:
        first = next((p for p in pages if p.header or p.footer), None)
        if first is None:
            return
        section = self.doc.sections[0]  # later sections are linked to it
        self.unit = first.unit_pt
        self.size_factor = getattr(first, "size_factor", 1.0)
        self.page_layout = first
        odd = 0 if first.first_number % 2 else 1  # index of the first odd-numbered page
        parts = [(first.header, section.header, odd), (first.footer, section.footer, odd)]
        if first.header_even is not None or first.footer_even is not None:
            self.doc.settings.odd_and_even_pages_header_footer = True
            parts += [
                (first.header_even, section.even_page_header, 1 - odd),
                (first.footer_even, section.even_page_footer, 1 - odd),
            ]
        for paras, part, index in parts:
            if not paras:
                continue
            margin = pages[min(index, len(pages) - 1)].margins[0]
            part.is_linked_to_previous = False
            target = part.paragraphs[0]
            for i, para in enumerate(paras):
                p = target if i == 0 else part.add_paragraph(style=target.style)
                _fill_running(p, para, self, margin, pages[min(index, len(pages) - 1)].margins[2])
        if first.first_number != 1:
            _page_number_start(section, first.first_number)

    def close(self) -> None:
        """Word needs a paragraph after a table that ends the document."""
        from docx.oxml.ns import qn

        blocks = [c for c in self.doc.element.body if c.tag != qn("w:sectPr")]
        if blocks and blocks[-1].tag == qn("w:tbl"):
            self._spacer(0.0)


# ---------------------------------------------------------------------- XML helpers
def _set_cols(section, num: int, widths_pt: Optional[list] = None, gap_pt: float = 18.0) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    for child in list(cols):
        cols.remove(child)
    for attr in ("w:num", "w:space", "w:equalWidth"):
        if cols.get(qn(attr)) is not None:
            del cols.attrib[qn(attr)]
    if num <= 1:
        cols.set(qn("w:space"), "720")
        return
    cols.set(qn("w:num"), str(num))
    cols.set(qn("w:space"), str(int(gap_pt * 20)))
    if widths_pt:
        cols.set(qn("w:equalWidth"), "0")
        for k, w in enumerate(widths_pt):
            col = OxmlElement("w:col")
            col.set(qn("w:w"), str(int(w * 20)))
            if k < len(widths_pt) - 1:
                col.set(qn("w:space"), str(int(gap_pt * 20)))
            cols.append(col)


def _shrink_section_break(document) -> None:
    """python-docx puts each section break in an empty paragraph; make it ~1pt tall."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    body = document.element.body
    paras = body.findall(qn("w:p"))
    if not paras:
        return
    p = paras[-1]
    ppr = p.find(qn("w:pPr"))
    if ppr is None or ppr.find(qn("w:sectPr")) is None:
        return
    spacing = ppr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        ppr.insert(0, spacing)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.insert(ppr.index(ppr.find(qn("w:sectPr"))), rpr)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "2")
    rpr.append(sz)


def _page_number_start(section, number: int) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    sect_pr = section._sectPr
    el = OxmlElement("w:pgNumType")
    el.set(qn("w:start"), str(number))
    cols = sect_pr.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(el)  # schema order: pgNumType comes before cols
    else:
        sect_pr.append(el)


def _insert_tbl_pr(table, el, before: Sequence[str]) -> None:
    """Add a table property at the place the schema wants it: ahead of the ``before`` elements."""
    from docx.oxml.ns import qn

    tbl_pr = table._tbl.tblPr
    tags = {qn(name) for name in before}
    after = next((c for c in tbl_pr if c.tag in tags), None)
    if after is not None:
        after.addprevious(el)
    else:
        tbl_pr.append(el)


def _table_borders(table, rules: str, color: Optional[str]) -> None:
    """Direct borders over the table style: a full grid, or lines between rows only."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        if rules != "rows" or side == "insideH":
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color or "auto")
        else:
            el.set(qn("w:val"), "nil")
        borders.append(el)
    _insert_tbl_pr(table, borders, ("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"))


def _table_indent(table, indent_pt: float) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tbl_pr = table._tbl.tblPr
    ind = tbl_pr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        _insert_tbl_pr(table, ind, ("w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"))
    ind.set(qn("w:w"), str(int(indent_pt * 20)))
    ind.set(qn("w:type"), "dxa")


def _add_page_field(paragraph, r: Run, writer: _Writer) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    def fld(kind: str):
        run = paragraph.add_run()
        writer._style_run(run, r)
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
        run._element.append(el)
        return run

    fld("begin")
    instr_run = paragraph.add_run()
    writer._style_run(instr_run, r)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    instr_run._element.append(instr)
    fld("separate")
    shown = paragraph.add_run("1")
    writer._style_run(shown, r)
    fld("end")


def _fill_running(p, para: Paragraph, writer: _Writer, margin: float, right_margin: float) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.shared import Pt

    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(
        para.align or "left", WD_ALIGN_PARAGRAPH.LEFT
    )
    if para.align in (None, "left"):
        # wrapped text lines up under the first part after the page number, and may use the page
        # margin: footers are often wider than the body, more so when Word substitutes the font
        hang = next((x for x, kind in para.tabs if kind == "left"), para.x0)
        p.paragraph_format.left_indent = Pt((hang - margin) * writer.unit)
        p.paragraph_format.first_line_indent = Pt((para.x0 - hang) * writer.unit)
        p.paragraph_format.right_indent = Pt(min(0.0, 18.0 - right_margin * writer.unit))
    if para.tabs:
        stops = p.paragraph_format.tab_stops
        for inherited in list(p.style.paragraph_format.tab_stops):  # centre/right stops of Word's Footer style
            stops.add_tab_stop(inherited.position, WD_TAB_ALIGNMENT.CLEAR)
        for x, kind in para.tabs:
            side = WD_TAB_ALIGNMENT.RIGHT if kind == "right" else WD_TAB_ALIGNMENT.LEFT
            stops.add_tab_stop(Pt((x - margin) * writer.unit), side)
    for r in para.runs or [Run(para.text, size=para.size)]:
        writer._run(p, r)


def _anchor_picture(paragraph, data: bytes, x: int, y: int, cx: int, cy: int, z: int, behind: bool) -> None:
    """Add a picture to ``paragraph`` as a floating shape at an absolute page position."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Emu

    run = paragraph.add_run()
    shape = run.add_picture(io.BytesIO(data), width=Emu(cx), height=Emu(cy))
    inline = shape._inline
    wrap = "<wp:wrapNone/>" if behind else '<wp:wrapSquare wrapText="bothSides"/>'
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic", "r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{251658240 + z}" behindDoc="{1 if behind else 0}" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}'
        f"<wp:cNvGraphicFramePr/></wp:anchor>"
    )
    anchor.find(qn("wp:cNvGraphicFramePr")).addprevious(inline.docPr)
    anchor.append(inline.graphic)
    inline.getparent().replace(inline, anchor)


_SUBSET = re.compile(r"^[A-Z]{6}\+")
_FONT_MAP = {
    "helvetica": "Arial",
    "arial": "Arial",
    "arialmt": "Arial",
    "times": "Times New Roman",
    "timesroman": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "timesnewromanps": "Times New Roman",
    "courier": "Courier New",
    "couriernew": "Courier New",
    "symbol": "Symbol",
    "zapfdingbats": "Wingdings",
}
_STYLE_WORDS = re.compile(
    r"(?i)[-_, ]?(bold|italic|oblique|regular|roman|medium|light|semibold|black|heavy|condensed|narrow|book|demi)+$"
)


def clean_font_name(name: Optional[str]) -> Optional[str]:
    """PDF base font name -> a family Word knows (subset prefix and style words removed)."""
    if not name:
        return None
    base = _SUBSET.sub("", name)
    family = re.split(r"[-,+]", base)[0]
    family = re.sub(r"(PSMT|MT|PS)$", "", family)
    prev = None
    while prev != family:
        prev = family
        family = _STYLE_WORDS.sub("", family)
    key = family.lower().replace(" ", "")
    if key in _FONT_MAP:
        return _FONT_MAP[key]
    if not family:
        return None
    return re.sub(r"(?<=[a-z])(?=[A-Z])", " ", family).strip()
