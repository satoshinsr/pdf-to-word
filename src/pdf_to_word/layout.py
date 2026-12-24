"""Engine-neutral page layout reconstruction.

Both the pdfplumber backend (digital PDFs) and the OCR backend (scans) turn a
page into positioned words. This module turns those into a page model that
``docxwriter`` renders:

    words -> visual lines -> fragments (split at wide gaps), with styled runs
          -> tables (ruled tables from the caller, or aligned short fragments)
          -> running headers/footers (repeated across pages)
          -> reading order and bands (single column, or a two-column band)
          -> paragraphs with alignment, indents, spacing, line pitch, lists, headings

Coordinates are in any unit (PDF points or image pixels) as long as one page is
consistent; ``unit_pt`` on the page converts them to points. ``size`` is the font
size, or for OCR the text line height.
"""

from __future__ import annotations

import re
import statistics
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Iterable, Optional, Sequence, Union

PAGE_FIELD = "\x00PAGE\x00"  # placeholder replaced by a Word PAGE field in headers/footers


# --------------------------------------------------------------------------- model
@dataclass
class Word:
    text: str
    x0: float
    x1: float
    top: float
    bottom: float
    size: float
    bold: bool = False
    group: Optional[tuple] = None  # e.g. Tesseract (block, paragraph)
    font: Optional[str] = None
    italic: bool = False
    color: Optional[str] = None  # "RRGGBB"; None = automatic (black)


@dataclass
class Run:
    text: str
    font: Optional[str] = None
    size: Optional[float] = None  # in page units
    bold: bool = False
    italic: bool = False
    color: Optional[str] = None

    def same_style(self, other: "Run") -> bool:
        return (self.font, self.bold, self.italic, self.color) == (other.font, other.bold, other.italic, other.color) and (
            self.size is None or other.size is None or abs(self.size - other.size) < 0.6
        )


@dataclass
class Fragment:
    """A run of words on one visual line, without a wide gap inside it."""

    text: str
    x0: float
    x1: float
    top: float
    bottom: float
    size: float
    bold: bool = False
    group: Optional[tuple] = None
    row: int = 0  # index of the visual line it came from
    column: str = "full"  # "left", "right" or "full", set by order_items
    runs: list[Run] = field(default_factory=list)
    first_x1: Optional[float] = None  # x1 of the first word
    second_x: Optional[float] = None  # x0 of the second word (text start after a bullet glyph)


@dataclass
class TableBlock:
    rows: list[list[Optional[str]]]  # None = merged into the cell on its left
    x0: float
    x1: float
    top: float
    bottom: float
    column: str = "full"
    col_widths: Optional[list[float]] = None  # page units
    borders: bool = True
    font: Optional[str] = None
    size: Optional[float] = None
    space_before: float = 0.0
    # formatted cell content, same shape as ``rows``; paragraph x positions are relative to the cell
    cells: Optional[list[list[Optional[list["Paragraph"]]]]] = None
    row_heights: Optional[list[float]] = None  # page units
    rules: str = "grid"  # with borders: "grid", or "rows" for lines between rows only
    rule_color: Optional[str] = None  # "RRGGBB"; None = automatic


@dataclass
class ImageBlock:
    """A picture placed at an exact page position (anchored, not in the text flow)."""

    x0: float
    top: float
    x1: float
    bottom: float
    data: bytes
    kind: str = "image"  # "image", "figure" or "background"
    z: int = 0

    @property
    def behind_text(self) -> bool:
        return self.kind == "background"


@dataclass
class Paragraph:
    text: str
    heading: int = 0  # 0 = body text, 1..3 = heading level
    bold: bool = False
    runs: list[Run] = field(default_factory=list)
    align: Optional[str] = None  # "left", "center", "right", "justify"
    left_indent: float = 0.0  # page units, relative to the column's left edge
    first_indent: float = 0.0
    space_before: float = 0.0
    line_pitch: Optional[float] = None
    list_style: Optional[str] = None  # "bullet"
    size: Optional[float] = None
    x0: float = 0.0
    x1: float = 0.0
    top: float = 0.0
    bottom: float = 0.0
    column: str = "full"
    x_first: Optional[float] = None  # absolute x of the first line's start
    x_rest: Optional[float] = None  # absolute x where wrapped lines (or list text) start
    tabs: list[tuple[float, str]] = field(default_factory=list)  # (x, "left" or "right") tab stops


Element = Union[Paragraph, TableBlock]


@dataclass
class Band:
    """A horizontal slice of a page: one column, or two Word columns."""

    columns: int = 1
    elements: list = field(default_factory=list)  # single column
    left: list = field(default_factory=list)  # two columns
    right: list = field(default_factory=list)
    col_left: tuple = (0.0, 0.0)  # (x0, x1) of the left column
    col_right: tuple = (0.0, 0.0)

    def all_elements(self) -> list:
        return self.elements if self.columns == 1 else [*self.left, *self.right]


@dataclass
class PageLayout:
    width: float
    height: float
    unit_pt: float = 1.0
    bands: list[Band] = field(default_factory=list)
    images: list[ImageBlock] = field(default_factory=list)
    margins: tuple = (72.0, 72.0, 72.0, 72.0)  # left, top, right, bottom (page units)
    header: list[Paragraph] = field(default_factory=list)
    footer: list[Paragraph] = field(default_factory=list)
    header_even: Optional[list[Paragraph]] = None  # None = even pages use ``header``
    footer_even: Optional[list[Paragraph]] = None
    first_number: int = 1  # page number printed on the document's first page
    size_factor: float = 1.0  # size units -> font size (OCR line height is ~1.2 x font size)

    @property
    def elements(self) -> list:
        return [e for b in self.bands for e in b.all_elements()]


_GLYPHS = "\u2022\u25aa\u25cf\u25e6\u2043\u2219\u00b7\u25a0\u25a1\u2023\uf0b7\uf0a7*\\-\u2013\u2014"
# "(cid:NN)" is how pdfminer reports a glyph with no Unicode mapping, typically a bullet.
_BULLET_GLYPH = re.compile(rf"^\s*([{_GLYPHS}]|\(cid:\d+\))\s+")
_BULLET = re.compile(rf"^\s*([{_GLYPHS}]|\(cid:\d+\)|\(?\d{{1,3}}[.)]|\(?[a-zA-Z][.)])\s+")
_LONE_GLYPH = re.compile(rf"^([{_GLYPHS}]|\(cid:\d+\))$")
_SENTENCE_END = re.compile(r"[.!?:;\"'\u201d)]\s*$")


# --------------------------------------------------------------------------- lines
def words_to_fragments(words: Sequence[Word], page_width: float, gap_factor: float = 1.2) -> list[Fragment]:
    """Cluster words into visual lines, then split each line at gaps wider than ``gap_factor`` x size."""
    fragments: list[Fragment] = []
    for row, line in enumerate(cluster_lines(words)):
        size = statistics.median(w.size for w in line) or 1.0
        min_gap = max(gap_factor * size, 0.012 * page_width)
        current = [line[0]]
        for w in line[1:]:
            lone_bullet = len(current) == 1 and _LONE_GLYPH.match(current[0].text)
            if w.x0 - current[-1].x1 > min_gap and not lone_bullet:
                fragments.append(_make_fragment(current, row))
                current = [w]
            else:
                current.append(w)
        fragments.append(_make_fragment(current, row))
    return fragments


def cluster_lines(words: Sequence[Word]) -> list[list[Word]]:
    """Group words into visual lines, top to bottom, each sorted left to right."""
    ordered = sorted(words, key=lambda w: (w.top, w.x0))
    lines: list[list[Word]] = []
    for w in ordered:
        mid = (w.top + w.bottom) / 2
        for line in reversed(lines[-3:]):
            top = min(x.top for x in line)
            bottom = max(x.bottom for x in line)
            if top <= mid <= bottom:
                line.append(w)
                break
        else:
            lines.append([w])

    lines.sort(key=lambda ln: min(x.top for x in ln))
    for line in lines:
        line.sort(key=lambda w: w.x0)
    return lines


def _make_fragment(words: list[Word], row: int) -> Fragment:
    groups = [w.group for w in words if w.group is not None]
    group = max(set(groups), key=groups.count) if groups else None
    runs: list[Run] = []
    for w in words:
        r = Run(w.text, w.font, w.size, w.bold, w.italic, w.color)
        if runs and runs[-1].same_style(r):
            runs[-1].text += " " + w.text
        else:
            if runs:
                runs[-1].text += " "
            runs.append(r)
    return Fragment(
        text=" ".join(w.text for w in words).strip(),
        x0=min(w.x0 for w in words),
        x1=max(w.x1 for w in words),
        top=min(w.top for w in words),
        bottom=max(w.bottom for w in words),
        size=statistics.median(w.size for w in words),
        bold=all(w.bold for w in words),
        group=group,
        row=row,
        runs=runs,
        first_x1=words[0].x1,
        second_x=words[1].x0 if len(words) > 1 else None,
    )


# --------------------------------------------------------------------------- tables
_ITEM_LABEL = re.compile(
    rf"^(?:[{_GLYPHS}]|\(cid:\d+\)|\(?\d{{1,3}}(?:\.\d{{1,3}})*[.)]?|\(?[a-zA-Z][.)]|\(?[ivx]{{1,5}}[.)])$"
)


def cell_paragraphs(words: Sequence[Word], x0: float, x1: float, top: float, pad: float = 5.0) -> list[Paragraph]:
    """Reflow one table cell: wrapped lines are joined, list items and real breaks kept.

    Numbered or bulleted items ("1.1  explain ...") get a hanging indent with a tab
    after the label. Horizontal positions are relative to the cell's left edge ``x0``.
    """
    groups: list[list[Fragment]] = []
    for f in words_to_fragments(words, 0.0, gap_factor=float("inf")):
        prev = groups[-1][-1] if groups else None
        if prev is not None:
            size = max(prev.size, f.size)
            room = (x1 - pad) - prev.x1  # space left on the previous line
            first_word = (f.first_x1 or f.x1) - f.x0
            starts_new = (
                _has_label(f)
                or _BULLET.match(f.text)
                or f.top - prev.bottom > 0.6 * size
                or abs(prev.size - f.size) > 0.15 * size
                or prev.bold != f.bold
                or room > first_word + 0.5 * size  # the next word would have fitted: a deliberate break
            )
            if not starts_new:
                groups[-1].append(f)
                continue
        groups.append([f])

    steps = [b.top - a.top for g in groups for a, b in zip(g, g[1:]) if b.top > a.top]
    out: list[Paragraph] = []
    prev_bottom = top
    for g in groups:
        first = g[0]
        p = Paragraph("", bold=all(f.bold for f in g), align="left", size=statistics.median(f.size for f in g))
        for f in g:
            p.text = _join(p.text, f.text) if p.text else f.text
            _join_runs(p.runs, f.runs)
        p.x0, p.x1 = min(f.x0 for f in g) - x0, max(f.x1 for f in g) - x0
        p.top, p.bottom = first.top, g[-1].bottom
        p.x_first = first.x0 - x0
        p.x_rest = (min(f.x0 for f in g[1:]) if len(g) > 1 else first.x0) - x0
        if _has_label(first):
            p.x_rest = first.second_x - x0
            label = first.text.split(" ", 1)[0]
            shown = "\u2022" if label.startswith("(cid:") else label
            p.text = shown + "\t" + p.text[len(label):].lstrip()
            p.runs[0].text = shown + "\t" + p.runs[0].text[len(label):].lstrip()
        p.line_pitch = statistics.median(steps) if steps else 1.12 * p.size
        p.space_before = max(0.0, first.top - prev_bottom - max(0.0, p.line_pitch - p.size))
        prev_bottom = p.bottom
        out.append(p)
    return out


def _has_label(f: Fragment) -> bool:
    """The line starts with a list label set apart by more than a normal word space."""
    if f.second_x is None or f.first_x1 is None or f.second_x - f.first_x1 < 0.45 * f.size:
        return False
    return bool(_ITEM_LABEL.match(f.text.split(" ", 1)[0]))


def detect_tables(
    fragments: list[Fragment],
    max_cell_chars: int = 40,
    min_rows: int = 2,
    page_width: Optional[float] = None,
) -> tuple[list[TableBlock], list[Fragment]]:
    """Find runs of consecutive visual lines made of several short, aligned fragments.

    These become borderless Word tables. Two-column prose is not mistaken for a
    table because its fragments are long. Returns (tables, fragments not used).
    """
    rows: dict[int, list[Fragment]] = {}
    for f in fragments:
        rows.setdefault(f.row, []).append(f)
    row_ids = sorted(rows)

    def candidate(r: int) -> bool:
        frs = sorted(rows[r], key=lambda f: f.x0)
        return len(frs) >= 2 and max(len(f.text) for f in frs) <= max_cell_chars and not _BULLET_GLYPH.match(frs[0].text)

    runs: list[list[int]] = []
    current: list[int] = []
    for r in row_ids:
        if candidate(r) and current:
            prev = rows[current[-1]]
            gap = min(f.top for f in rows[r]) - max(f.bottom for f in prev)
            size = statistics.median(f.size for f in prev)
            if gap <= 2.5 * size:
                current.append(r)
                continue
        if current:
            runs.append(current)
        current = [r] if candidate(r) else []
    if current:
        runs.append(current)

    tables: list[TableBlock] = []
    used: set[int] = set()
    for run in runs:
        if len(run) < min_rows:
            continue
        cells = [f for r in run for f in rows[r]]
        if len(run) < 3 and max(len(rows[r]) for r in run) < 3:
            continue  # two rows of two cells is too weak a signal
        if statistics.median(len(f.text.split()) for f in cells) > 5:
            continue  # cells full of sentences: that is prose in columns
        if (
            page_width
            and all(len(rows[r]) == 2 for r in run)
            and statistics.median(f.x1 - f.x0 for f in cells) > 0.3 * page_width
        ):
            continue  # two wide fragments per line: a two-column page, not a table
        columns = _cluster_columns(cells)
        if len(columns) < 2:
            continue
        grid = []
        for r in run:
            line = [""] * len(columns)
            for f in sorted(rows[r], key=lambda f: f.x0):
                idx = _nearest_column(columns, f)
                line[idx] = (line[idx] + " " + f.text).strip()
            grid.append(line)
        filled = sum(1 for line in grid for c in line if c)
        if filled < 0.6 * len(grid) * len(columns):
            continue
        lefts = [c[0] for c in columns]
        right_edge = max(f.x1 for f in cells)
        widths = [(lefts[i + 1] if i + 1 < len(lefts) else right_edge) - lefts[i] for i in range(len(lefts))]
        fonts = [r.font for f in cells for r in f.runs if r.font]
        tables.append(
            TableBlock(
                rows=grid,
                x0=min(f.x0 for f in cells),
                x1=right_edge,
                top=min(f.top for f in cells),
                bottom=max(f.bottom for f in cells),
                col_widths=widths,
                borders=False,
                font=max(set(fonts), key=fonts.count) if fonts else None,
                size=statistics.median(f.size for f in cells),
            )
        )
        used.update(id(f) for f in cells)
    return tables, [f for f in fragments if id(f) not in used]


def _cluster_columns(cells: list[Fragment]) -> list[tuple[float, float]]:
    """Group cells into columns by horizontal overlap; returns (x0, x1) per column, left to right."""
    cols: list[list[float]] = []
    for f in sorted(cells, key=lambda f: f.x0):
        for col in cols:
            if f.x0 <= col[1] and f.x1 >= col[0]:
                col[0], col[1] = min(col[0], f.x0), max(col[1], f.x1)
                break
        else:
            cols.append([f.x0, f.x1])
    cols.sort()
    merged: list[list[float]] = []
    for c in cols:
        if merged and c[0] <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], c[1])
        else:
            merged.append(list(c))
    return [(a, b) for a, b in merged]


def _nearest_column(columns: list[tuple[float, float]], f: Fragment) -> int:
    def dist(c: tuple[float, float]) -> float:
        if f.x0 <= c[1] and f.x1 >= c[0]:
            return 0.0
        return min(abs(f.x0 - c[1]), abs(c[0] - f.x1))

    return min(range(len(columns)), key=lambda i: dist(columns[i]))


# --------------------------------------------------------------------------- running headers / footers
@dataclass
class RunningLines:
    """Header/footer lines lifted out of the body by ``find_running_lines``."""

    pages: list[list[Fragment]]  # body fragments per page, running lines removed
    header: list[Fragment] = field(default_factory=list)
    footer: list[Fragment] = field(default_factory=list)
    # set when even pages are laid out differently (mirrored books); None = same as odd pages
    header_even: Optional[list[Fragment]] = None
    footer_even: Optional[list[Fragment]] = None
    first_number: int = 1  # number printed on the first page (139 for a handbook extract)

    def apply(self, layouts: Sequence["PageLayout"]) -> None:
        """Attach the header/footer paragraphs to every page."""
        for page in layouts:
            page.header = running_paragraphs(self.header, page.width)
            page.footer = running_paragraphs(self.footer, page.width)
            if self.header_even is not None:
                page.header_even = running_paragraphs(self.header_even, page.width)
            if self.footer_even is not None:
                page.footer_even = running_paragraphs(self.footer_even, page.width)
            page.first_number = self.first_number


_PAGE_NUMBER = re.compile(
    r"^[\[(\-\u2013\u2014|\s]*(?:page\s+|p\.?\s*)?(\d{1,5})(?:\s*(?:of|/)\s*\d{1,5})?[\])\-\u2013\u2014|\s]*$", re.I
)


def _normalise_running(text: str) -> str:
    """Compare key: case, digits' values, spacing and punctuation do not matter."""
    digits = re.sub(r"\d+", "#", text.lower())
    return "".join(c for c in digits if c.isalnum() or c == "#") or re.sub(r"\s+", "", digits)


def _zone(f: Fragment, height: float, band: float) -> Optional[str]:
    if f.bottom <= height * band:
        return "header"
    if f.top >= height * (1 - band):
        return "footer"
    return None


def _isolated(f: Fragment, frags: list[Fragment], zone: str, factor: float = 1.5) -> bool:
    """A header sits clearly apart from the body below it (a footer from the body above)."""
    if zone == "header":
        below = [o.top for o in frags if o is not f and o.row != f.row and o.top > f.bottom]
        return not below or min(below) - f.bottom >= factor * f.size
    above = [o.bottom for o in frags if o is not f and o.row != f.row and o.bottom < f.top]
    return not above or f.top - max(above) >= factor * f.size


def _edge_block(frags: list[Fragment], height: float, band: float, zone: str, factor: float = 1.5) -> list[Fragment]:
    """The group of lines nearest the page edge, when it is set apart from the body.

    Wrapped footers are one block here, so their lines are judged together.
    """
    rows: dict[int, list[Fragment]] = {}
    for f in frags:
        rows.setdefault(f.row, []).append(f)
    ordered = sorted(rows.values(), key=lambda fs: min(f.top for f in fs), reverse=zone == "footer")
    block: list[Fragment] = []
    for i, line in enumerate(ordered):
        if any(_zone(f, height, band) != zone for f in line):
            return []  # ran into the body without a clear gap
        block.extend(line)
        if i + 1 == len(ordered):
            return block
        inner = ordered[i + 1]
        if zone == "header":
            gap = min(f.top for f in inner) - max(f.bottom for f in line)
        else:
            gap = min(f.top for f in line) - max(f.bottom for f in inner)
        if gap >= factor * statistics.median(f.size for f in line):
            return block
    return block


def find_running_lines(
    pages: list[list[Fragment]],
    heights: list[float],
    widths: list[float],
    band: float = 0.1,
    min_share: float = 0.5,
) -> RunningLines:
    """Find headers/footers repeated on most pages (or most odd/even pages) and lift them out.

    Three signals, each needing at least two pages: a line that repeats, a block of
    edge lines that repeats as a whole (footers that wrap differently per page), and
    a lone number that counts up with the pages. Digit values, spacing and punctuation
    are ignored when comparing. A one-page document is never touched, so a title near
    the top of a single page is not mistaken for a header.
    """
    if len(pages) < 2:
        return RunningLines(pages)
    n = len(pages)
    seen: dict[tuple, dict[int, list[Fragment]]] = {}  # key -> page index -> fragments
    numbers: dict[tuple, dict[int, Fragment]] = {}  # (zone, offset) -> page index -> fragment
    for i, (frags, h) in enumerate(zip(pages, heights)):
        for zone in ("header", "footer"):
            block = _edge_block(frags, h, band, zone)
            in_block = {id(f) for f in block}
            for f in frags:
                if _zone(f, h, band) != zone or not (id(f) in in_block or _isolated(f, frags, zone)):
                    continue
                m = _PAGE_NUMBER.match(f.text)
                if m:
                    numbers.setdefault((zone, int(m.group(1)) - i), {}).setdefault(i, f)
                else:
                    seen.setdefault(("line", zone, _normalise_running(f.text)), {}).setdefault(i, []).append(f)
            rest = [f for f in block if not _PAGE_NUMBER.match(f.text)]
            if rest:
                rest.sort(key=lambda f: (f.row, f.x0))
                key = _normalise_running(" ".join(f.text for f in rest))
                seen.setdefault(("block", zone, key), {})[i] = rest

    def repeated(on: Iterable[int]) -> bool:
        on = list(on)
        if len(on) < 2:
            return False
        if len(on) >= max(2, int(n * min_share + 0.5)):
            return True
        parity = {i % 2 for i in on}  # e.g. book title on even pages, chapter on odd ones
        return len(parity) == 1 and len(on) >= 0.75 * len(range(parity.pop(), n, 2))

    running: list[set[int]] = [set() for _ in pages]  # ids of running fragments per page
    for where in seen.values():
        if repeated(where):
            for i, found in where.items():
                running[i].update(id(f) for f in found)
    offsets: list[int] = []
    counters: dict[int, int] = {}  # id(fragment) -> which integer in its text is the page number
    for (_, offset), where in sorted(numbers.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        if repeated(where):
            offsets.append(offset)
            for i, f in where.items():
                running[i].add(id(f))
                counters[id(f)] = 0
    if not any(running):
        return RunningLines(pages)

    # A page number inside a longer line ("Handbook 12"): the integer that counts with the pages.
    for key, where in seen.items():
        if key[0] != "line" or not repeated(where):
            continue
        ints = {i: [int(v) for v in re.findall(r"\d+", fs[0].text)] for i, fs in where.items()}
        for pos in range(min(len(v) for v in ints.values())):
            diffs = {v[pos] - i for i, v in ints.items()}
            if len(diffs) == 1:
                offsets.append(diffs.pop())
                counters.update({id(f): pos for fs in where.values() for f in fs})
                break

    def pick(zone: str, indexes: Iterable[int]) -> tuple[int, list[Fragment]]:
        """The fullest example of this zone (the earliest one when tied)."""
        best: tuple[int, list[Fragment]] = (0, [])
        for i in indexes:
            found = [f for f in pages[i] if id(f) in running[i] and _zone(f, heights[i], band) == zone]
            if len(found) > len(best[1]):
                best = (i, found)
        return best

    first_number = offsets[0] if offsets and offsets[0] >= 0 else 1
    odd_start = 0 if first_number % 2 else 1  # index of the first page with an odd number
    chosen: dict[str, tuple[list[Fragment], list[Fragment]]] = {}
    mirrored = False
    for zone in ("header", "footer"):
        oi, odd = pick(zone, range(odd_start, n, 2))
        ei, even = pick(zone, range(1 - odd_start, n, 2))
        if odd and even and not _same_running(odd, widths[oi], even, widths[ei]):
            mirrored = True
        elif ei < oi or not odd:
            odd = even or odd
        else:
            even = odd
        chosen[zone] = (
            [_with_page_field(f, counters.get(id(f))) for f in odd],
            [_with_page_field(f, counters.get(id(f))) for f in (even or odd)],
        )
    return RunningLines(
        pages=[[f for f in frags if id(f) not in ids] for frags, ids in zip(pages, running)],
        header=chosen["header"][0],
        footer=chosen["footer"][0],
        header_even=chosen["header"][1] if mirrored else None,
        footer_even=chosen["footer"][1] if mirrored else None,
        first_number=first_number,
    )


def _same_running(a: list[Fragment], a_width: float, b: list[Fragment], b_width: float) -> bool:
    """Same lines in the same place (measured from the left edge, right edge or centre)."""
    if len(a) != len(b):
        return False
    tol = 0.04 * a_width
    for f, g in zip(sorted(a, key=lambda f: (f.row, f.x0)), sorted(b, key=lambda f: (f.row, f.x0))):
        if _normalise_running(f.text) != _normalise_running(g.text):
            return False
        shifts = (
            f.x0 - g.x0,
            (a_width - f.x1) - (b_width - g.x1),
            (f.x0 + f.x1 - a_width) / 2 - (g.x0 + g.x1 - b_width) / 2,
        )
        if min(abs(s) for s in shifts) > tol:
            return False
    return True


def _with_page_field(f: Fragment, which: Optional[int]) -> Fragment:
    """Copy of ``f`` with its ``which``-th integer replaced by ``PAGE_FIELD`` (None = no change)."""
    if which is None:
        return f

    def swap_in(texts: list[str]) -> list[str]:
        count = -1

        def swap(m: "re.Match") -> str:
            nonlocal count
            count += 1
            return PAGE_FIELD if count == which else m.group(0)

        return [re.sub(r"\d+", swap, t) for t in texts]

    runs = [replace(r, text=t) for r, t in zip(f.runs, swap_in([r.text for r in f.runs]))]
    return replace(f, text=swap_in([f.text])[0], runs=runs)


def running_paragraphs(frags: list[Fragment], width: float) -> list[Paragraph]:
    """Header/footer fragments to paragraphs, one per visual line.

    A line with several parts (page number left, title right) stays one paragraph;
    its parts are joined by tabs, with ``tabs`` holding their page positions.
    """
    by_row: dict[int, list[Fragment]] = {}
    for f in frags:
        by_row.setdefault(f.row, []).append(f)
    out: list[Paragraph] = []
    for row in sorted(by_row):
        line = sorted(by_row[row], key=lambda f: f.x0)
        first = line[0]
        runs: list[Run] = []
        tabs: list[tuple[float, str]] = []
        for k, f in enumerate(line):
            if k:
                runs.append(Run("\t", size=f.size))
                tabs.append((f.x1, "right") if f.x0 > width / 2 else (f.x0, "left"))
            runs.extend(replace(r) for r in (f.runs or [Run(f.text, size=f.size)]))
        if tabs or first.x1 - first.x0 > 0.5 * width:
            align = "left"  # a wide line looks centred by accident: keep its position instead
        elif abs((first.x0 + first.x1) / 2 - width / 2) < 0.08 * width:
            align = "center"
        else:
            align = "right" if first.x0 > width / 2 else "left"
        out.append(
            Paragraph(
                "\t".join(f.text for f in line),
                runs=runs,
                align=align,
                size=first.size,
                x0=first.x0,
                x1=line[-1].x1,
                top=min(f.top for f in line),
                bottom=max(f.bottom for f in line),
                tabs=tabs,
            )
        )
    return out


# --------------------------------------------------------------------------- reading order
def sort_by_rows(items: Iterable) -> list:
    """Top to bottom, then left to right for items that start on the same visual line.

    Tops on one line differ by fractions of a point (bold next to regular text), so a
    plain (top, x0) sort could read a line right to left. The result depends only on
    the geometry, never on the order the items came in.
    """

    def across(row: list) -> list:
        return sorted(row, key=lambda i: (i.x0, i.top, i.x1, i.bottom))

    out: list = []
    row: list = []
    for it in sorted(items, key=lambda i: (i.top, i.x0, i.bottom, i.x1)):
        if row and it.top - row[0].top > 0.5 * min(it.bottom - it.top, row[0].bottom - row[0].top):
            out.extend(across(row))
            row = []
        row.append(it)
    return out + across(row)


def order_items(items: Sequence, page_width: float) -> list:
    """Sort into reading order, detecting a two-column layout (sets ``.column``).

    Items entirely in the left or right half are column items; anything wider is
    full width and separates bands. Within a band the left column is read before
    the right. Without a clear two-column pattern, items are read top to bottom.
    """
    items = list(items)
    if not items:
        return []
    mid = page_width / 2
    slack = 0.04 * page_width
    for it in items:
        if it.x1 <= mid + slack:
            it.column = "left"
        elif it.x0 >= mid - slack:
            it.column = "right"
        else:
            it.column = "full"
    n_left = sum(1 for it in items if it.column == "left")
    n_right = sum(1 for it in items if it.column == "right")
    n_full = len(items) - n_left - n_right
    two_columns = n_left >= 3 and n_right >= 3 and n_full < 0.5 * len(items)
    by_top = sort_by_rows(items)
    if not two_columns:
        for it in items:
            it.column = "full"
        return by_top

    ordered: list = []
    band: list = []

    def flush() -> None:
        ordered.extend(sort_by_rows(i for i in band if i.column == "left"))
        ordered.extend(sort_by_rows(i for i in band if i.column == "right"))
        band.clear()

    for it in by_top:
        if it.column == "full":
            flush()
            ordered.append(it)
        else:
            band.append(it)
    flush()
    return ordered


# --------------------------------------------------------------------------- paragraphs
def body_size(fragments: Iterable[Fragment]) -> float:
    """Most common text size, weighted by characters."""
    weights: dict[float, int] = {}
    for f in fragments:
        key = round(f.size * 2) / 2
        weights[key] = weights.get(key, 0) + len(f.text)
    if not weights:
        return 1.0
    return max(weights, key=weights.get)


def heading_size_levels(fragments: Iterable[Fragment], body: float, heading_ratio: float) -> list[float]:
    return sorted({round(f.size * 2) / 2 for f in fragments if f.size >= body * heading_ratio}, reverse=True)


def _join(a: str, b: str) -> str:
    if a.endswith("-") and len(a) > 1 and a[-2].isalpha() and b[:1].islower():
        return a[:-1] + b
    return f"{a} {b}"


def _join_runs(runs: list[Run], new: list[Run]) -> None:
    if not new:
        return
    if runs:
        last = runs[-1].text
        if last.endswith("-") and len(last) > 1 and last[-2].isalpha() and new[0].text[:1].islower():
            runs[-1].text = last[:-1]
        elif not last.endswith(" "):
            runs[-1].text += " "
    for r in new:
        r = Run(r.text, r.font, r.size, r.bold, r.italic, r.color)
        if runs and runs[-1].same_style(r):
            runs[-1].text += r.text
        else:
            runs.append(r)


def build_elements(
    items: Sequence[Union[Fragment, TableBlock]],
    heading_ratio: float = 1.2,
    bold_headings: bool = True,
    body: Optional[float] = None,
    size_tolerance: float = 0.15,
    heading_sizes: Optional[list[float]] = None,
) -> list[Element]:
    """Merge ordered fragments into paragraphs and headings; pass tables through."""
    frags = [it for it in items if isinstance(it, Fragment)]
    body = body or body_size(frags)
    if heading_sizes is None:
        heading_sizes = heading_size_levels(frags, body, heading_ratio)

    right_edge: dict[str, float] = {}
    left_edge: dict[str, float] = {}
    for f in frags:
        right_edge[f.column] = max(right_edge.get(f.column, f.x1), f.x1)
        left_edge[f.column] = min(left_edge.get(f.column, f.x0), f.x0)

    def heading_level(f: Fragment) -> int:
        key = round(f.size * 2) / 2
        if key in heading_sizes and len(f.text) <= 200:
            return min(heading_sizes.index(key) + 1, 3)
        if (
            bold_headings
            and f.bold
            and len(f.text) <= 90
            and not _SENTENCE_END.search(f.text)
            and not _BULLET.match(f.text)
        ):
            return min(len(heading_sizes) + 1, 3)
        return 0

    out: list[Element] = []
    groups: list[tuple[Paragraph, list[Fragment]]] = []
    cur: Optional[Paragraph] = None
    lines: list[Fragment] = []

    for it in items:
        if isinstance(it, TableBlock):
            out.append(it)
            cur = None
            continue
        f = it
        level = heading_level(f)
        if cur is not None and cur.heading == level and _continues(lines[-1], f, right_edge, left_edge, size_tolerance):
            cur.text = _join(cur.text, f.text)
            cur.bold = cur.bold and f.bold
            _join_runs(cur.runs, f.runs)
            lines.append(f)
        else:
            cur = Paragraph(f.text, heading=level, bold=f.bold, runs=[], column=f.column)
            _join_runs(cur.runs, f.runs)
            lines = [f]
            out.append(cur)
            groups.append((cur, lines))

    for para, plines in groups:
        _finish_paragraph(para, plines, left_edge, right_edge)
    return out


def _finish_paragraph(p: Paragraph, lines: list[Fragment], left_edge: dict, right_edge: dict) -> None:
    p.x0 = min(f.x0 for f in lines)
    p.x1 = max(f.x1 for f in lines)
    p.top = min(f.top for f in lines)
    p.bottom = max(f.bottom for f in lines)
    p.size = statistics.median(f.size for f in lines)
    if len(lines) > 1:
        steps = [b.top - a.top for a, b in zip(lines, lines[1:]) if b.top > a.top]
        p.line_pitch = statistics.median(steps) if steps else None
    col_l = left_edge.get(p.column, p.x0)
    col_r = right_edge.get(p.column, p.x1)
    width = max(col_r - col_l, 1.0)
    first, rest = lines[0], lines[1:]
    p.x_first = first.x0
    p.x_rest = min(f.x0 for f in rest) if rest else first.x0
    tol = max(0.02 * width, 0.6 * p.size)
    if rest:
        rest_x0 = min(f.x0 for f in rest)
        lefts_aligned = all(abs(f.x0 - rest_x0) <= tol for f in rest)
        rights_aligned = all(abs(f.x1 - col_r) <= tol for f in lines[:-1])
        centred = all(abs((f.x0 + f.x1) / 2 - (col_l + col_r) / 2) <= tol for f in lines) and any(
            f.x0 - col_l > 2 * tol for f in lines
        )
        if centred and not (lefts_aligned and rights_aligned):
            p.align = "center"
        elif rights_aligned and lefts_aligned and not p.heading:  # a wrapped title is not justified text
            p.align = "justify"
        elif all(abs(f.x1 - col_r) <= tol for f in lines) and not lefts_aligned:
            p.align = "right"
        else:
            p.align = "left"
        if p.align in ("left", "justify"):
            p.left_indent = max(0.0, rest_x0 - col_l)
            p.first_indent = first.x0 - rest_x0
    else:
        centre = (first.x0 + first.x1) / 2
        if abs(centre - (col_l + col_r) / 2) <= tol and first.x0 - col_l > 0.08 * width:
            p.align = "center"
        elif abs(first.x1 - col_r) <= tol and first.x0 - col_l > 0.3 * width:
            p.align = "right"
        else:
            p.align = "left"
            p.left_indent = max(0.0, first.x0 - col_l)

    m = _BULLET_GLYPH.match(p.text)
    if m and not p.heading:
        p.list_style = "bullet"
        p.text = p.text[len(m.group(0)):]
        if p.runs:
            p.runs[0].text = re.sub(r"^\s*" + re.escape(m.group(1)) + r"\s*", "", p.runs[0].text, count=1)
            if not p.runs[0].text:
                p.runs.pop(0)
        p.first_indent = 0.0
        if not rest and first.second_x is not None:
            p.x_rest = first.second_x  # list text starts after the glyph


def _continues(
    prev: Fragment,
    f: Fragment,
    right_edge: dict[str, float],
    left_edge: dict[str, float],
    size_tolerance: float = 0.15,
) -> bool:
    if prev.column != f.column:
        return False
    if prev.group is not None and f.group is not None and prev.group != f.group:
        return False
    size = max(prev.size, f.size)
    gap = f.top - prev.bottom
    if gap < -0.3 * size or gap > 0.75 * size:
        return False
    if abs(prev.size - f.size) > size_tolerance * size:
        return False
    if _BULLET.match(f.text):
        return False
    col_width = right_edge.get(prev.column, prev.x1) - left_edge.get(prev.column, prev.x0)
    if col_width > 0 and (right_edge[prev.column] - prev.x1) > 0.2 * col_width and _SENTENCE_END.search(prev.text):
        return False
    if f.x0 - prev.x0 > 1.5 * size and not _BULLET.match(prev.text):
        return False
    return True


# --------------------------------------------------------------------------- pages
def build_page(
    fragments: list[Fragment],
    width: float,
    height: float,
    unit_pt: float = 1.0,
    tables: Optional[list[TableBlock]] = None,
    images: Optional[list[ImageBlock]] = None,
    detect_text_tables: bool = True,
    heading_ratio: float = 1.2,
    bold_headings: bool = True,
    size_tolerance: float = 0.15,
    body: Optional[float] = None,
    heading_sizes: Optional[list[float]] = None,
    margins: Optional[tuple] = None,
) -> PageLayout:
    """Turn one page's fragments, tables and images into a PageLayout."""
    found: list[TableBlock] = list(tables or [])
    if detect_text_tables:
        more, fragments = detect_tables(fragments, page_width=width)
        found.extend(more)
    body = body or body_size(fragments)
    ordered = order_items([*fragments, *found], width)
    elements = build_elements(
        ordered,
        heading_ratio=heading_ratio,
        bold_headings=bold_headings,
        body=body,
        size_tolerance=size_tolerance,
        heading_sizes=heading_sizes,
    )
    page = PageLayout(width=width, height=height, unit_pt=unit_pt, images=list(images or []))
    page.margins = margins or content_margins(elements, page.images, width, height, unit_pt)
    page.bands = _make_bands(elements)
    _apply_spacing(page, body)
    return page


def content_margins(elements: Sequence, images: Sequence[ImageBlock], width: float, height: float, unit_pt: float) -> tuple:
    """Margins that fit the page content, clamped to 0.25..2 inches."""
    boxes = [(e.x0, e.top, e.x1, e.bottom) for e in elements] + [(i.x0, i.top, i.x1, i.bottom) for i in images]
    lo, hi, default = 18.0 / unit_pt, 144.0 / unit_pt, 72.0 / unit_pt
    if not boxes:
        return (default, default, default, default)

    def clamp(v: float) -> float:
        return max(lo, min(hi, v))

    return (
        clamp(min(b[0] for b in boxes)),
        clamp(min(b[1] for b in boxes)),
        clamp(width - max(b[2] for b in boxes)),
        clamp(height - max(b[3] for b in boxes)),
    )


def _make_bands(elements: list) -> list[Band]:
    bands: list[Band] = []
    for el in elements:
        col = getattr(el, "column", "full")
        if col == "full":
            if not bands or bands[-1].columns != 1:
                bands.append(Band(columns=1))
            bands[-1].elements.append(el)
        else:
            if not bands or bands[-1].columns != 2:
                bands.append(Band(columns=2))
            (bands[-1].left if col == "left" else bands[-1].right).append(el)
    for b in bands:
        if b.columns == 2:
            if not b.left or not b.right:
                b.columns, b.elements, b.left, b.right = 1, [*b.left, *b.right], [], []
                continue
            b.col_left = (min(e.x0 for e in b.left), max(e.x1 for e in b.left))
            b.col_right = (min(e.x0 for e in b.right), max(e.x1 for e in b.right))
    return bands or [Band(columns=1)]


def _apply_spacing(page: PageLayout, body: float) -> None:
    """Space before each element so the vertical layout matches the PDF.

    Word adds a line's extra leading above its text in an "at least" line, so the
    gap is reduced by (pitch - size) to land the glyphs where the PDF had them.
    """
    ratios = [e.line_pitch / e.size for e in page.elements if isinstance(e, Paragraph) and e.line_pitch and e.size]
    ratio = min(max(statistics.median(ratios) if ratios else 1.2, 1.0), 2.0)
    band_top = page.margins[1]
    for band in page.bands:
        columns = [band.elements] if band.columns == 1 else [band.left, band.right]
        band_bottom = band_top
        for col in columns:
            prev_bottom = band_top
            for e in col:
                if isinstance(e, Paragraph):
                    size = e.size or body
                    if not e.line_pitch:
                        e.line_pitch = size * ratio
                    e.space_before = max(0.0, e.top - prev_bottom - max(0.0, e.line_pitch - size))
                else:
                    e.space_before = max(0.0, e.top - prev_bottom)
                prev_bottom = e.bottom
                band_bottom = max(band_bottom, e.bottom)
        band_top = band_bottom


def layout_page(
    words: Sequence[Word],
    page_width: float,
    tables: Optional[list[TableBlock]] = None,
    detect_text_tables: bool = True,
    heading_ratio: float = 1.2,
    bold_headings: bool = True,
    size_tolerance: float = 0.15,
    gap_factor: float = 1.2,
) -> list[Element]:
    """Words of one page to ordered elements (no geometry; used by tests and flat callers)."""
    fragments = words_to_fragments(words, page_width, gap_factor=gap_factor)
    found: list[TableBlock] = list(tables or [])
    if detect_text_tables:
        more, fragments = detect_tables(fragments, page_width=page_width)
        found.extend(more)
    body = body_size(fragments)
    ordered = order_items([*fragments, *found], page_width)
    return build_elements(ordered, heading_ratio=heading_ratio, bold_headings=bold_headings, body=body, size_tolerance=size_tolerance)


def write_docx(
    pages,
    docx_path: Path,
    title: Optional[str] = None,
    comment: str = "Converted from PDF by pdf-to-word",
    empty_page_note: Optional[str] = None,
) -> dict:
    """Write pages (PageLayout objects, or plain element lists) to ``docx_path``."""
    from .docxwriter import write_document

    return write_document(pages, docx_path, title=title, comment=comment, empty_page_note=empty_page_note)
