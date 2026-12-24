"""Policy-safe layout backend for digital PDFs: pdfplumber (pure-Python pdfminer) + python-docx.

Used when pdf2docx/PyMuPDF cannot load (e.g. Windows Application Control blocks
PyMuPDF's _extra.pyd), for ``--mode layout``, and in auto mode for PDFs that mix
digital and scanned pages. Per page it keeps:

* page size, orientation and margins
* editable text with font family, size, bold/italic and colour; headings, lists,
  alignment, indents, paragraph spacing; two-column bands as Word columns
* ruled tables (column widths, merged cells), one-column text boxes, label/value blocks
  ruled between rows only, and borderless aligned tables
* raster images and vector figures as pictures anchored at their exact position;
  text drawn inside a kept picture is left in the picture, not duplicated
* scanned regions (images that are really text): OCR'd into editable text when
  OCR is available, with photos inside them kept as pictures
* running headers/footers (repeated on most pages) in Word headers/footers
"""

from __future__ import annotations

import logging
import statistics
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from .analysis import PasswordProtectedError, is_password_error
from .docxwriter import clean_font_name
from .figures import Box, area, centre_inside, encode, intersect, union, vector_figures
from .layout import (
    ImageBlock,
    TableBlock,
    Word,
    body_size,
    build_page,
    cell_paragraphs,
    cluster_lines,
    find_running_lines,
    heading_size_levels,
    words_to_fragments,
    write_docx,
)

log = logging.getLogger(__name__)

_BOLD_HINTS = ("bold", "black", "heavy", "semibold", "demi")
_ITALIC_HINTS = ("italic", "oblique")
FIGURE_DPI = 200
SCAN_DPI = 300
MIN_IMAGE_PT = 8.0
BACKGROUND_SHARE = 0.85  # an image covering this much of the page is a background or a scan


@dataclass
class PlumberOptions:
    images: bool = True
    figures: bool = True
    region_ocr: bool = True
    stats: dict = field(default_factory=dict)


def _is_bold(fontname: Optional[str]) -> bool:
    name = (fontname or "").lower()
    return any(h in name for h in _BOLD_HINTS)


def _is_italic(fontname: Optional[str]) -> bool:
    name = (fontname or "").lower()
    return any(h in name for h in _ITALIC_HINTS)


def colour_hex(value) -> Optional[str]:
    """pdfplumber colour (gray / RGB / CMYK tuple, 0..1) -> "RRGGBB"; None for black/unknown."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        value = (value,)
    try:
        comps = [float(v) for v in value]
    except (TypeError, ValueError):
        return None  # pattern colour
    if len(comps) == 1:
        r = g = b = comps[0]
    elif len(comps) == 3:
        r, g, b = comps
    elif len(comps) == 4:
        c, m, y, k = comps
        r, g, b = (1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k)
    else:
        return None
    rgb = [max(0, min(255, int(round(v * 255)))) for v in (r, g, b)]
    if max(rgb) < 40:
        return None  # black: leave as automatic colour
    return "{:02X}{:02X}{:02X}".format(*rgb)


def _is_white(value) -> bool:
    rgb = colour_hex(value)
    return rgb is not None and min(int(rgb[i : i + 2], 16) for i in (0, 2, 4)) >= 250


def _box(o: dict) -> Box:
    return (o["x0"], o["top"], o["x1"], o["bottom"])


def _painted_white(o: dict) -> bool:
    """Every part of this drawing that is painted is white."""
    if o.get("object_type") == "line":
        return _is_white(o.get("stroking_color"))
    fill, stroke = o.get("fill"), o.get("stroke")
    return (
        bool(fill or stroke)
        and (not fill or _is_white(o.get("non_stroking_color")))
        and (not stroke or _is_white(o.get("stroking_color")))
    )


def _without_invisible(page):
    """The page without white drawings on white paper.

    Word pads the gap between table cells with white rectangles. Taken as rules they
    produce phantom tables. White rules on a shaded cell or a picture do show, so they stay.
    """
    white = [o for o in [*page.rects, *page.lines, *page.curves] if _painted_white(o)]
    if not white:
        return page
    shades = [
        _box(o)
        for o in [*page.rects, *page.curves]
        if o.get("fill")
        and not _is_white(o.get("non_stroking_color"))
        and min(o["x1"] - o["x0"], o["bottom"] - o["top"]) > 3
    ] + [_box(i) for i in page.images]

    def key(o: dict) -> tuple:
        return (o["object_type"], *_box(o))

    hidden = {key(o) for o in white if not any(intersect(_grown(_box(o), 0.5), s) for s in shades)}
    if not hidden:
        return page
    drawn = ("rect", "line", "curve")
    return page.filter(lambda o: o.get("object_type") not in drawn or key(o) not in hidden or not _painted_white(o))


def _grown(b: Box, by: float) -> Box:
    return (b[0] - by, b[1] - by, b[2] + by, b[3] + by)


def _ruled_tables(page) -> list:
    """Boxed regions that should become Word tables, including one-column text boxes."""
    try:
        from pdfplumber.table import Table

        finder = page.debug_tablefinder()
        in_table = {cell for t in finder.tables for cell in t.cells}
        # pdfplumber drops one-cell tables; a framed note is one
        tables = [*finder.tables, *(Table(page, [c]) for c in finder.cells if c not in in_table)]
    except Exception as exc:  # table finder is heuristic; never fail the page because of it
        log.debug("table detection failed on page %s: %s", page.page_number, exc)
        return []
    good = []
    for t in tables:
        rows = t.extract()
        ncols = max((len(r) for r in rows), default=0)
        if (len(rows) >= 2 and ncols >= 2) or (ncols == 1 and _is_text_box(page, t, rows)):
            good.append((t, rows))
    return good


def _is_text_box(page, t, rows) -> bool:
    """A one-column frame that holds text (learning-outcome box, call-out), not a chart or diagram."""
    W, H = float(page.width), float(page.height)
    x0, top, x1, bottom = t.bbox
    filled = [r for r in rows if r[0] and r[0].strip()]
    if x1 - x0 < 0.25 * W or not filled or len(filled) < 0.5 * len(rows):
        return False

    def belongs(o: dict) -> bool:
        """Part of the box: a side, a rule across it, a full-width shade, a corner, an underline."""
        b = _box(o)
        if b[0] < x0 - 2 or b[2] > x1 + 2 or b[1] < top - 2 or b[3] > bottom + 2:
            return False
        w, h = b[2] - b[0], b[3] - b[1]
        on_side = w <= 2 and (abs(b[0] - x0) <= 2 or abs(b[2] - x1) <= 2)
        return on_side or w >= 0.9 * (x1 - x0) or h <= 2

    near = _grown(t.bbox, 8)
    foreign = [
        o for o in [*page.rects, *page.lines, *page.curves] if intersect(_grown(_box(o), 0.25), near) and not belongs(o)
    ]
    if len(rows) == 1:  # a single box must stand alone and not be a page border
        return not foreign and x1 - x0 >= 0.4 * W and area(t.bbox) < 0.5 * W * H
    return len(foreign) < 3 and not any(o.get("object_type") == "curve" for o in foreign)


def _rule_colour(page, bbox: Box) -> Optional[str]:
    """Most common colour of the thin rules in a table."""
    colours = []
    for o in [*page.rects, *page.lines]:
        if min(o["x1"] - o["x0"], o["bottom"] - o["top"]) > 2 or not centre_inside(_box(o), bbox, pad=1.0):
            continue
        filled = o.get("object_type") == "rect" and o.get("fill")
        colours.append(colour_hex(o.get("non_stroking_color" if filled else "stroking_color")))
    return max(sorted(set(colours), key=str), key=colours.count) if colours else None


def _same_text(paras, text: Optional[str]) -> bool:
    def key(s: str) -> list:
        return sorted("".join(s.split()))

    return key("".join(r.text for p in paras for r in p.runs)) == key(text or "")


def _open_tables(page, words: list[Word], exclude: list) -> list[TableBlock]:
    """Tables drawn with horizontal rules only, broken between the columns.

    Typical for "label / value" blocks: each row is underlined once per column and
    there are no vertical lines, so a grid finder sees nothing. The text above the
    first rule and below the last one belongs to the table too.
    """
    levels: list[list[Box]] = []  # rules grouped by height on the page
    thin = [
        _box(o)
        for o in [*page.rects, *page.lines]
        if o["bottom"] - o["top"] <= 2 and o["x1"] - o["x0"] >= 15
        and not any(centre_inside(_box(o), e, pad=2.0) for e in exclude)
    ]
    for s in sorted(thin, key=lambda s: ((s[1] + s[3]) / 2, s[0])):
        if levels and (s[1] + s[3]) / 2 - (levels[-1][0][1] + levels[-1][0][3]) / 2 <= 1.5:
            levels[-1].append(s)
        else:
            levels.append([s])

    groups: list[tuple[list[float], list[tuple]]] = []  # (rule heights, column spans)
    for level in levels:
        spans: list[tuple] = []
        for s in sorted(level):
            if spans and s[0] - spans[-1][1] <= 1.0:
                spans[-1] = (spans[-1][0], max(spans[-1][1], s[2]))
            else:
                spans.append((s[0], s[2]))
        y = statistics.mean((s[1] + s[3]) / 2 for s in level)
        last = groups[-1][1] if groups else []
        if len(last) == len(spans) and all(
            abs(p[0] - q[0]) <= 3 and abs(p[1] - q[1]) <= 3 for p, q in zip(last, spans)
        ):
            groups[-1][0].append(y)
        else:
            groups.append(([y], spans))

    lines = cluster_lines(words)
    out = []
    for ys, spans in groups:
        table = _open_table(ys, spans, lines) if len(ys) >= 2 and len(spans) >= 2 else None
        if table is not None:
            table.rule_color = _rule_colour(page, (table.x0, table.top, table.x1, table.bottom))
            out.append(table)
    return out


def _open_table(ys: list[float], spans: list[tuple], lines: list[list[Word]]) -> Optional[TableBlock]:
    def column(w: Word) -> Optional[int]:
        return next((j for j, (a, b) in enumerate(spans) if w.x0 >= a - 3 and w.x1 <= b + 3), None)

    def fits(line: list[Word]) -> bool:
        return all(column(w) is not None for w in line)

    def columns_used(row: list[list[Word]]) -> int:
        return len({column(w) for line in row for w in line})

    def top(line: list[Word]) -> float:
        return min(w.top for w in line)

    def bottom(line: list[Word]) -> float:
        return max(w.bottom for w in line)

    def middle(line: list[Word]) -> float:
        return (top(line) + bottom(line)) / 2

    def follow(candidates, edge: float, upwards: bool) -> list[list[Word]]:
        """Lines next to an outer rule, up to the first visible break."""
        row: list[list[Word]] = []
        for ln in candidates:
            gap = edge - bottom(ln) if upwards else top(ln) - edge
            if not fits(ln) or gap > (0.6 if row else 1.2) * statistics.median(w.size for w in ln):
                break
            row.append(ln)
            edge = top(ln) if upwards else bottom(ln)
        return row

    body = [[ln for ln in lines if a < middle(ln) <= b] for a, b in zip(ys, ys[1:])]
    if any(not row or not all(fits(ln) for ln in row) for row in body):
        return None
    head = follow([ln for ln in reversed(lines) if middle(ln) <= ys[0]], ys[0], True)[::-1]
    tail = follow([ln for ln in lines if middle(ln) > ys[-1]], ys[-1], False)
    # a caption above or a note below fills one column only: it is not a row of the table
    if columns_used(head) < 2:
        head = []
    if columns_used(tail[:1]) < 2:
        tail = []

    rows = ([head] if head else []) + body + ([tail] if tail else [])
    ncols = len(spans)
    if len(rows) < 2 or sum(columns_used(r) for r in rows) < 0.6 * len(rows) * ncols:
        return None
    bounds = list(ys)
    if head:
        bounds.insert(0, top(head[0]) - 3)
    if tail:
        bounds.append(bottom(tail[-1]) + 2)
    lefts = [a for a, _ in spans]
    rights = [*lefts[1:], spans[-1][1]]
    cells = [
        [
            cell_paragraphs([w for ln in row for w in ln if column(w) == j], lefts[j], spans[j][1], bounds[i])
            for j in range(ncols)
        ]
        for i, row in enumerate(rows)
    ]
    used = [w for row in rows for ln in row for w in ln]
    fonts = [w.font for w in used if w.font]
    return TableBlock(
        rows=[["\n".join(p.text for p in cell) for cell in row] for row in cells],
        x0=lefts[0],
        x1=rights[-1],
        top=bounds[0],
        bottom=bounds[-1],
        col_widths=[b - a for a, b in zip(lefts, rights)],
        borders=True,
        rules="rows",
        font=max(sorted(set(fonts)), key=fonts.count) if fonts else None,
        size=statistics.median(w.size for w in used),
        cells=cells,
        row_heights=[b - a for a, b in zip(bounds, bounds[1:])],
    )


def _table_block(t, rows, chars, words: list[Word], rule_color: Optional[str] = None) -> TableBlock:
    x0, top, x1, bottom = t.bbox
    ncols = max(len(r) for r in rows)
    col_box: list[Optional[tuple]] = [None] * ncols
    for r in t.rows:
        for j, cell in enumerate(r.cells[:ncols]):
            if cell is not None and col_box[j] is None:
                col_box[j] = cell
    widths = []
    for j in range(ncols):
        if col_box[j] is not None:
            widths.append(col_box[j][2] - col_box[j][0])
        else:
            widths.append((x1 - x0) / ncols)
    inside = [c for c in chars if centre_inside((c["x0"], c["top"], c["x1"], c["bottom"]), t.bbox)]
    sizes = [c.get("size", 10.0) for c in inside]
    fonts = [clean_font_name(c.get("fontname")) for c in inside]
    fonts = [f for f in fonts if f]
    # pdfplumber returns None for cells covered by a merged neighbour
    grid = [[(None if c is None else c.strip()) for c in r] + [""] * (ncols - len(r)) for r in rows]
    for r in grid:
        if r and r[0] is None:
            r[0] = ""
    cells: list[list] = []
    for i, r in enumerate(grid):
        line: list = []
        boxes = t.rows[i].cells if i < len(t.rows) else []
        for j, text in enumerate(r):
            box = boxes[j] if j < len(boxes) else None
            paras = None
            if text and box is not None:
                held = [w for w in words if centre_inside((w.x0, w.top, w.x1, w.bottom), box)]
                paras = cell_paragraphs(held, box[0], box[2], box[1])
                if not _same_text(paras, text):
                    paras = None  # e.g. a word straddling two cells: keep the finder's own text
            line.append(paras)
        cells.append(line)
    heights = [r.bbox[3] - r.bbox[1] for r in t.rows]
    return TableBlock(
        rows=grid,
        cells=cells,
        row_heights=heights if len(heights) == len(grid) else None,
        rule_color=rule_color,
        x0=x0,
        x1=x1,
        top=top,
        bottom=bottom,
        col_widths=widths,
        borders=True,
        font=max(set(fonts), key=fonts.count) if fonts else None,
        size=statistics.median(sizes) if sizes else None,
    )


def _words(page, exclude_boxes: list) -> list[Word]:
    def outside(obj) -> bool:
        if obj.get("object_type") != "char":
            return True
        box = (obj["x0"], obj["top"], obj["x1"], obj["bottom"])
        return not any(centre_inside(box, b) for b in exclude_boxes)

    src = page.filter(outside) if exclude_boxes else page
    raw = src.extract_words(keep_blank_chars=False, use_text_flow=False, extra_attrs=["size", "fontname", "non_stroking_color"])
    out = []
    for w in raw:
        if not w.get("text", "").strip():
            continue
        fontname = w.get("fontname")
        out.append(
            Word(
                text=w["text"],
                x0=float(w["x0"]),
                x1=float(w["x1"]),
                top=float(w["top"]),
                bottom=float(w["bottom"]),
                size=float(w.get("size") or 10.0),
                bold=_is_bold(fontname),
                italic=_is_italic(fontname),
                font=clean_font_name(fontname),
                color=colour_hex(w.get("non_stroking_color")),
            )
        )
    return out


def _jpeg_bytes(img: dict) -> Optional[bytes]:
    """The original JPEG of an image XObject when it can be embedded as is."""
    stream = img.get("stream")
    if stream is None:
        return None
    try:
        filters = [f[0] for f in stream.get_filters()]
        names = [getattr(f, "name", str(f)) for f in filters]
        if not names or names[-1] != "DCTDecode":
            return None
        if stream.attrs.get("SMask") is not None or stream.attrs.get("Mask") is not None:
            return None
        cs = str(img.get("colorspace"))
        if "CMYK" in cs or "Indexed" in cs or "ICC" in cs and "N 4" in cs:
            return None  # CMYK JPEGs often display inverted outside Acrobat
        data = stream.get_data()
    except Exception:
        return None
    return data if data[:2] == b"\xff\xd8" else None


class _PageWork:
    """Everything extracted from one page before cross-page steps (headers/footers)."""

    def __init__(self, width: float, height: float):
        self.width = width
        self.height = height
        self.fragments: list = []
        self.tables: list[TableBlock] = []
        self.images: list[ImageBlock] = []


def _process_page(page, index: int, renderer, opts: PlumberOptions, ocr_ctx) -> _PageWork:
    W, H = float(page.width), float(page.height)
    work = _PageWork(W, H)
    page_area = W * H
    chars = page.chars

    # Text in frames and between rules is classified first; only what is left can be a figure.
    drawn = _without_invisible(page)
    ruled = _ruled_tables(drawn)
    page_words = _words(page, []) if drawn.rects or drawn.lines or ruled else []
    work.tables = [_table_block(t, rows, chars, page_words, _rule_colour(drawn, t.bbox)) for t, rows in ruled]
    grid_boxes = [t.bbox for t, _ in ruled]
    free = [w for w in page_words if not any(centre_inside((w.x0, w.top, w.x1, w.bottom), b) for b in grid_boxes)]
    work.tables += _open_tables(drawn, free, grid_boxes)
    table_boxes = [(t.x0, t.top, t.x1, t.bottom) for t in work.tables]

    all_words = _words(page, table_boxes)
    word_boxes = [(w.x0, w.top, w.x1, w.bottom) for w in all_words]

    # ---- pictures
    pictures: list[dict] = []  # {"box", "kind", "img"(dict|None), "hide_text"}
    if opts.images:
        for img in page.images:
            box = (max(0.0, img["x0"]), max(0.0, img["top"]), min(W, img["x1"]), min(H, img["bottom"]))
            if box[2] - box[0] < MIN_IMAGE_PT or box[3] - box[1] < MIN_IMAGE_PT:
                continue
            words_on = [b for b in word_boxes if centre_inside(b, box)]
            share = area(box) / page_area
            if share >= BACKGROUND_SHARE and len(words_on) >= 15:
                # A scan with an invisible text layer, or a full-page backdrop: the text is the content.
                opts.stats["backgrounds_dropped"] = opts.stats.get("backgrounds_dropped", 0) + 1
                continue
            if len(words_on) >= 15 or (words_on and share >= 0.3):
                pictures.append({"box": box, "kind": "background", "img": img, "hide_text": True})
            else:
                pictures.append({"box": box, "kind": "image", "img": img, "hide_text": False, "words": len(words_on)})
    if opts.figures:
        objects = [*drawn.rects, *drawn.lines, *drawn.curves]
        image_boxes = [p["box"] for p in pictures]
        for fb in vector_figures(objects, word_boxes, W, H, exclude=table_boxes):
            fb = _absorb_labels(fb, all_words)
            merged = False
            for p in pictures:
                if p["kind"] == "image" and intersect(p["box"], fb):
                    p["box"], p["kind"], p["img"] = union(p["box"], fb), "figure", None
                    merged = True
            if not merged and not any(intersect(fb, b) and area(intersect(fb, b)) > 0.8 * area(fb) for b in image_boxes):
                pictures.append({"box": fb, "kind": "figure", "img": None, "hide_text": False})

    # ---- selective OCR of scanned regions (images with no live text on them)
    ocr_words: list[Word] = []
    keep: list[dict] = []
    for p in pictures:
        if (
            p["kind"] == "image"
            and not p.get("words")
            and ocr_ctx is not None
            and area(p["box"]) >= 9000.0  # ~1.6 square inches
            and renderer is not None
            and renderer.engine is not None
        ):
            result = _ocr_region(page, index, p["box"], renderer, ocr_ctx, (W, H))
            if result is not None:
                words, sub_pictures = result
                ocr_words.extend(words)
                keep.extend(sub_pictures)
                opts.stats["ocr_regions"] = opts.stats.get("ocr_regions", 0) + 1
                continue
        keep.append(p)

    # ---- encode pictures first: one that cannot be produced must not swallow its text
    encoded: list[tuple[dict, bytes]] = []
    for p in sorted(keep, key=lambda p: (p["kind"] != "background", p["box"][1])):
        data = p.get("data") or _picture_bytes(p, index, renderer, (W, H))
        if data is None:
            opts.stats["pictures_skipped"] = opts.stats.get("pictures_skipped", 0) + 1
            continue
        encoded.append((p, data))
    for z, (p, data) in enumerate(encoded):
        x0, top, x1, bottom = p["box"]
        work.images.append(ImageBlock(x0, top, x1, bottom, data, kind=p["kind"], z=z))

    # ---- words drawn inside kept pictures stay in the picture (no duplicate text)
    cover = [p["box"] for p, _ in encoded if p["kind"] in ("image", "figure")]
    body_words = [w for w in all_words if not any(centre_inside((w.x0, w.top, w.x1, w.bottom), c) for c in cover)]
    work.fragments = words_to_fragments(body_words + ocr_words, W)
    return work


def _absorb_labels(box: Box, words: list[Word], reach: float = 14.0) -> Box:
    """Grow a figure box over short label lines just outside it (axis labels, captions in the art).

    A line is absorbed only when it lies entirely within ``reach`` of the figure, so body
    text running beside or under a figure stays editable.
    """
    lines: dict[int, list[Word]] = {}
    for w in words:
        lines.setdefault(int(round(w.top / 2.0)), []).append(w)
    for _ in range(2):
        grown = box
        ex = (box[0] - reach, box[1] - reach, box[2] + reach, box[3] + reach)
        for line in lines.values():
            near = [w for w in line if intersect((w.x0, w.top, w.x1, w.bottom), ex)]
            if not near:
                continue
            if len(near) != len(line):
                continue  # the line continues beyond the figure: it is body text
            if any(w.x0 < ex[0] or w.x1 > ex[2] for w in line):
                continue
            for w in line:
                grown = union(grown, (w.x0, w.top, w.x1, w.bottom))
        if grown == box:
            break
        box = grown
    return (box[0] - 1, box[1] - 1, box[2] + 1, box[3] + 1)


def _picture_bytes(p: dict, index: int, renderer, page_size) -> Optional[bytes]:
    img = p.get("img")
    if p["kind"] == "image" and img is not None and not p.get("words"):
        # untouched original JPEG; not when live text sits on it (the crop must carry that text)
        raw = _jpeg_bytes(img)
        if raw is not None and _not_clipped(img, page_size):
            return raw
    if renderer is None or renderer.engine is None:
        return None
    hide = p.get("hide_text", False)
    if hide and not renderer.can_hide_text:
        raw = _jpeg_bytes(img) if img is not None else None
        return raw  # cannot render without the text on top; skip rather than duplicate it
    dpi = FIGURE_DPI
    photo = False
    if img is not None:
        w_in = max((p["box"][2] - p["box"][0]) / 72.0, 0.01)
        native = (img.get("srcsize") or (0, 0))[0] / w_in
        dpi = int(min(300, max(150, native or FIGURE_DPI)))
        is_colour = (img.get("bits") or 8) >= 8 and "Gray" not in str(img.get("colorspace"))
        photo = is_colour or p["kind"] == "background"
    crop = renderer.crop(index, p["box"], page_size, dpi, hide_text=hide)
    if crop is None:
        return None
    return encode(crop, photo=photo and p["kind"] != "figure")


def _not_clipped(img: dict, page_size) -> bool:
    W, H = page_size
    return img["x0"] >= -0.5 and img["top"] >= -0.5 and img["x1"] <= W + 0.5 and img["bottom"] <= H + 0.5


def _ocr_region(page, index: int, box: Box, renderer, ocr_ctx, page_size):
    """OCR one image region. Returns (words in page points, picture dicts) or None if it is not text."""
    from dataclasses import replace

    from .ocr import OCR_SIZE_FACTOR, looks_like_text, scan_page_content

    opts, pytesseract = ocr_ctx
    crop = renderer.crop(index, box, page_size, SCAN_DPI)
    if crop is None:
        return None
    region_opts = replace(opts, dpi=SCAN_DPI)
    try:
        words, regions = scan_page_content(crop, region_opts, pytesseract)
    except Exception as exc:
        log.warning("OCR of an image region on page %d failed: %s", index + 1, exc)
        return None
    if not looks_like_text(words):
        return None
    sx = (box[2] - box[0]) / crop.width
    sy = (box[3] - box[1]) / crop.height
    mapped = [
        Word(
            text=w.text,
            x0=box[0] + w.x0 * sx,
            x1=box[0] + w.x1 * sx,
            top=box[1] + w.top * sy,
            bottom=box[1] + w.bottom * sy,
            size=max(4.0, w.size * sy * OCR_SIZE_FACTOR),
            group=("ocr",) + tuple(w.group or ()),
        )
        for w in words
    ]
    pictures = []
    for b, sub, photo in regions:
        pb = (box[0] + b[0] * sx, box[1] + b[1] * sy, box[0] + b[2] * sx, box[1] + b[3] * sy)
        pictures.append({"box": pb, "kind": "figure", "img": None, "data": encode(sub, photo)})
    return mapped, pictures


def convert_plumber(
    pdf_path: Path,
    docx_path: Path,
    password: Optional[str] = None,
    ocr_options=None,
    options: Optional[PlumberOptions] = None,
) -> dict:
    """Convert a digital (or mixed) PDF to .docx with pdfplumber + python-docx.

    Returns counts: paragraphs, headings, tables, images, plus ``ocr_regions`` and
    ``pictures_skipped`` when they happened.
    """
    import pdfplumber

    from .render import PageRenderer

    opts = options or PlumberOptions()
    opts.stats = {}
    ocr_ctx = _ocr_context(ocr_options, opts)
    poppler = getattr(ocr_options, "poppler_path", None)

    works: list[_PageWork] = []
    try:
        with pdfplumber.open(str(pdf_path), password=password or "") as pdf, PageRenderer(
            pdf_path, password, poppler
        ) if (opts.images or opts.figures) else _NullRenderer() as renderer:
            for index, page in enumerate(pdf.pages):
                works.append(_process_page(page, index, renderer, opts, ocr_ctx))
                page.flush_cache()  # keep memory flat on long documents
    except Exception as exc:
        if is_password_error(exc):
            raise PasswordProtectedError(f"{pdf_path} is password-protected; pass --password to open it") from exc
        raise

    frags = [w.fragments for w in works]
    running = find_running_lines(frags, [w.height for w in works], [w.width for w in works])
    frags = running.pages
    everything = [f for page in frags for f in page]
    body = body_size(everything)
    levels = heading_size_levels(everything, body, 1.2)
    pages = []
    for w, f in zip(works, frags):
        page = build_page(f, w.width, w.height, tables=w.tables, images=w.images, body=body, heading_sizes=levels)
        pages.append(page)
    running.apply(pages)
    stats = write_docx(pages, docx_path, title=pdf_path.stem, comment="Converted from PDF by pdf-to-word (pdfplumber layout backend)")
    stats.update(opts.stats)
    return stats


def _ocr_context(ocr_options, opts: PlumberOptions):
    """(OCROptions, pytesseract) when region OCR can run, else None (also when ocr_options is None)."""
    if not opts.region_ocr or ocr_options is None:
        return None
    from .ocr import OCRDependencyError, _setup_tesseract, check_ocr_available

    o = ocr_options
    try:
        check_ocr_available(o)
        return o, _setup_tesseract(o)
    except OCRDependencyError as exc:
        log.info("Scanned regions will stay as pictures (OCR unavailable: %s)", exc)
        opts.stats["ocr_unavailable"] = 1
        return None


class _NullRenderer:
    engine = None
    can_hide_text = False

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return None

    def crop(self, *a, **k):
        return None
