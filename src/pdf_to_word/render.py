"""Render PDF pages (or regions) to images for figure crops and region OCR.

Engines, best first:
  * pypdfium2 - fast, and can render a page *without its text objects*, so a crop of a
    picture that has live text on top of it does not duplicate that text.
  * Poppler (pdftoppm via pdf2image) - always draws text.

Both are native code that Windows Application Control may block; pypdfium2 goes
through the cached ``backends`` probe and Poppler failures are caught, so a blocked
renderer only means images/figures are skipped (with one warning), never a failed
conversion. Coordinates are PDF points with a top-left origin, as pdfplumber uses.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Optional

from . import backends

log = logging.getLogger(__name__)

BBox = tuple  # (x0, top, x1, bottom) in points


class PageRenderer:
    def __init__(self, pdf_path: Path, password: Optional[str] = None, poppler_path: Optional[str] = None):
        self.pdf_path = Path(pdf_path)
        self.password = password or None
        self.poppler_path = poppler_path
        self._doc = None
        self._doc_notext = None
        self._cache: dict[tuple, object] = {}
        self._poppler_failed = False
        self.engine = self._pick_engine()

    # ---- engine selection
    def _pick_engine(self) -> Optional[str]:
        if backends.available("pypdfium2"):
            try:
                import pypdfium2 as pdfium

                self._doc = pdfium.PdfDocument(str(self.pdf_path), password=self.password)
                return "pypdfium2"
            except Exception as exc:
                if backends.is_native_load_failure(exc):
                    backends.mark_failed("pypdfium2", exc)
                else:
                    log.debug("pypdfium2 could not open %s: %s", self.pdf_path, exc)
        try:
            from .deps import find_poppler_dir

            if find_poppler_dir(self.poppler_path)[1]:
                return "poppler"
        except Exception:  # pragma: no cover
            pass
        log.warning("No page renderer available (pypdfium2 or Poppler); images and figures will be skipped")
        return None

    @property
    def can_hide_text(self) -> bool:
        return self.engine == "pypdfium2"

    def close(self) -> None:
        for doc in (self._doc, self._doc_notext):
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
        self._doc = self._doc_notext = None
        self._cache.clear()

    def __enter__(self) -> "PageRenderer":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    # ---- rendering
    def render_page(self, index: int, dpi: int, hide_text: bool = False):
        """Whole page (mediabox) as an RGB PIL image, or None if no renderer works."""
        if self.engine is None:
            return None
        if hide_text and not self.can_hide_text:
            return None
        key = (index, int(dpi), bool(hide_text))
        if key in self._cache:
            return self._cache[key]
        if len(self._cache) > 6:  # keep memory bounded on long documents
            self._cache.clear()
        try:
            img = self._render_pdfium(index, dpi, hide_text) if self.engine == "pypdfium2" else self._render_poppler(index, dpi)
        except Exception as exc:
            if backends.is_native_load_failure(exc) and self.engine == "pypdfium2":
                backends.mark_failed("pypdfium2", exc)
            log.warning("Rendering page %d failed: %s", index + 1, exc)
            img = None
        self._cache[key] = img
        return img

    def _render_pdfium(self, index: int, dpi: int, hide_text: bool):
        import pypdfium2 as pdfium
        import pypdfium2.raw as pdfium_c

        doc = self._doc
        if hide_text:
            if self._doc_notext is None:
                self._doc_notext = pdfium.PdfDocument(str(self.pdf_path), password=self.password)
            doc = self._doc_notext
        page = doc[index]
        try:
            if hide_text:
                for obj in list(page.get_objects(filter=[pdfium_c.FPDF_PAGEOBJ_TEXT], max_depth=1)):
                    page.remove_obj(obj)
                page.gen_content()
            media = page.get_mediabox()
            if page.get_cropbox() != media:
                page.set_cropbox(*media)  # match pdfplumber's mediabox coordinates
            bitmap = page.render(scale=dpi / 72.0, may_draw_forms=True)
            return bitmap.to_pil().convert("RGB")
        finally:
            page.close()

    def _render_poppler(self, index: int, dpi: int):
        if self._poppler_failed:
            return None
        from pdf2image import convert_from_path

        from .deps import find_poppler_dir

        poppler_dir, _ = find_poppler_dir(self.poppler_path)
        try:
            images = convert_from_path(
                str(self.pdf_path),
                dpi=dpi,
                first_page=index + 1,
                last_page=index + 1,
                userpw=self.password,
                poppler_path=poppler_dir,
                use_cropbox=False,
            )
        except Exception:
            self._poppler_failed = True
            raise
        return images[0].convert("RGB") if images else None

    def crop(self, index: int, bbox: BBox, page_size: tuple, dpi: int, hide_text: bool = False):
        """Crop ``bbox`` (points, top-left origin) from page ``index`` rendered at ``dpi``."""
        img = self.render_page(index, dpi, hide_text)
        if img is None:
            return None
        pw, ph = page_size
        sx, sy = img.width / pw, img.height / ph
        x0, top, x1, bottom = bbox
        box = (
            max(0, int(round(x0 * sx))),
            max(0, int(round(top * sy))),
            min(img.width, int(round(x1 * sx))),
            min(img.height, int(round(bottom * sy))),
        )
        if box[2] - box[0] < 2 or box[3] - box[1] < 2:
            return None
        return img.crop(box)
