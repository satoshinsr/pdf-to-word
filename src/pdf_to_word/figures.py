"""Find picture and figure regions, and encode crops.

* ``vector_figures``: clusters of PDF vector drawings (charts, diagrams) that are
  not table rulings, page backgrounds or text decoration.
* ``ink_figures``: non-text ink in a scanned image (photos, logos, charts), found
  on a coarse grid after masking out recognised words. Pure Pillow.

Boxes are (x0, top, x1, bottom).
"""

from __future__ import annotations

import io
from collections import deque
from typing import Iterable, Optional, Sequence

Box = tuple


def area(b: Box) -> float:
    return max(0.0, b[2] - b[0]) * max(0.0, b[3] - b[1])


def intersect(a: Box, b: Box) -> Optional[Box]:
    x0, t, x1, bt = max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3])
    return (x0, t, x1, bt) if x1 > x0 and bt > t else None


def union(a: Box, b: Box) -> Box:
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def centre_inside(obj_box: Box, region: Box, pad: float = 0.0) -> bool:
    cx, cy = (obj_box[0] + obj_box[2]) / 2, (obj_box[1] + obj_box[3]) / 2
    return region[0] - pad <= cx <= region[2] + pad and region[1] - pad <= cy <= region[3] + pad


def cluster(boxes: Sequence[Box], tol: float) -> list[tuple[Box, list[int]]]:
    """Group boxes whose tol-expanded rectangles touch. Returns (bbox, member indexes)."""
    n = len(boxes)
    parent = list(range(n))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    order = sorted(range(n), key=lambda i: boxes[i][0])
    for a_pos, i in enumerate(order):
        bi = boxes[i]
        for j in order[a_pos + 1:]:
            bj = boxes[j]
            if bj[0] - tol > bi[2] + tol:
                break
            if bj[1] - tol <= bi[3] + tol and bi[1] - tol <= bj[3] + tol:
                ri, rj = find(i), find(j)
                if ri != rj:
                    parent[ri] = rj
    groups: dict[int, list[int]] = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)
    out = []
    for members in groups.values():
        bb = boxes[members[0]]
        for m in members[1:]:
            bb = union(bb, boxes[m])
        out.append((bb, members))
    return out


def merge_overlapping(boxes: list[Box]) -> list[Box]:
    boxes = list(boxes)
    changed = True
    while changed:
        changed = False
        out: list[Box] = []
        for b in boxes:
            for k, o in enumerate(out):
                if intersect(b, o):
                    out[k] = union(b, o)
                    changed = True
                    break
            else:
                out.append(b)
        boxes = out
    return boxes


def vector_figures(
    objects: Iterable[dict],
    word_boxes: Sequence[Box],
    page_w: float,
    page_h: float,
    exclude: Sequence[Box] = (),
    tol: float = 8.0,
    max_objects: int = 4000,
) -> list[Box]:
    """Regions of vector graphics worth keeping as a picture.

    Skips table rulings (inside ``exclude``), full-page backgrounds, and clusters
    that are mostly text (underlines, shaded text boxes): those stay editable.
    """
    page_area = page_w * page_h
    cands: list[Box] = []
    kinds: list[str] = []
    for o in objects:
        b = (max(0.0, o["x0"]), max(0.0, o["top"]), min(page_w, o["x1"]), min(page_h, o["bottom"]))
        if b[2] < b[0] or b[3] < b[1]:
            continue
        if area(b) >= 0.85 * page_area:
            continue  # page background / frame
        if any(centre_inside(b, ex, pad=2.0) for ex in exclude):
            continue
        # degenerate lines have zero area; give them a hairline thickness
        if b[2] - b[0] < 0.5:
            b = (b[0] - 0.5, b[1], b[2] + 0.5, b[3])
        if b[3] - b[1] < 0.5:
            b = (b[0], b[1] - 0.5, b[2], b[3] + 0.5)
        cands.append(b)
        kinds.append(o.get("object_type", ""))
        if len(cands) > max_objects:
            return []  # pathological page (e.g. vectorised text): leave it alone
    figures: list[Box] = []
    for bb, members in cluster(cands, tol):
        w, h = bb[2] - bb[0], bb[3] - bb[1]
        if w < 30 or h < 30:
            continue
        has_curve = any(kinds[m] == "curve" for m in members)
        if len(members) < 3 and not has_curve:
            continue  # a lone rule or a single box
        text_area = sum(area(intersect(wb, bb) or (0, 0, 0, 0)) for wb in word_boxes)
        if text_area > 0.35 * area(bb):
            continue  # decorated text, not a picture
        figures.append(bb)
    return merge_overlapping(figures)


def ink_figures(img, word_boxes: Sequence[Box], dpi: int, cell: int = 8, min_inches: float = 0.5) -> list[Box]:
    """Non-text ink regions of a scanned page image, in pixel coordinates."""
    from PIL import Image

    grey = img.convert("L")
    gw, gh = max(1, grey.width // cell), max(1, grey.height // cell)
    small = grey.resize((gw, gh), Image.BOX)
    px = small.load()
    dark = [[px[x, y] < 215 for x in range(gw)] for y in range(gh)]
    for b in word_boxes:
        x0, y0 = max(0, int(b[0] // cell) - 1), max(0, int(b[1] // cell) - 1)
        x1, y1 = min(gw - 1, int(b[2] // cell) + 1), min(gh - 1, int(b[3] // cell) + 1)
        for y in range(y0, y1 + 1):
            row = dark[y]
            for x in range(x0, x1 + 1):
                row[x] = False
    seen = [[False] * gw for _ in range(gh)]
    min_cells = max(2, int(min_inches * dpi / cell))
    out: list[Box] = []
    for y in range(gh):
        for x in range(gw):
            if not dark[y][x] or seen[y][x]:
                continue
            q = deque([(x, y)])
            seen[y][x] = True
            n, minx, miny, maxx, maxy = 0, x, y, x, y
            while q:
                cx, cy = q.popleft()
                n += 1
                minx, maxx, miny, maxy = min(minx, cx), max(maxx, cx), min(miny, cy), max(maxy, cy)
                for dy in (-1, 0, 1):
                    ny = cy + dy
                    if ny < 0 or ny >= gh:
                        continue
                    for dx in (-1, 0, 1):
                        nx = cx + dx
                        if 0 <= nx < gw and dark[ny][nx] and not seen[ny][nx]:
                            seen[ny][nx] = True
                            q.append((nx, ny))
            bw, bh = maxx - minx + 1, maxy - miny + 1
            if bw >= min_cells and bh >= min_cells and n >= 0.08 * bw * bh:
                out.append((minx * cell, miny * cell, (maxx + 1) * cell, (maxy + 1) * cell))
    return merge_overlapping(out)


def encode(img, photo: bool) -> bytes:
    """PNG for line art/figures, JPEG for photos (keeps the .docx small)."""
    buf = io.BytesIO()
    if photo:
        img.convert("RGB").save(buf, "JPEG", quality=90, optimize=True)
    else:
        img.save(buf, "PNG", optimize=True)
    return buf.getvalue()
