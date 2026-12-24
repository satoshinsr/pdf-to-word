# How it works

Everything goes through `converter.py`, whether you start from `cli.py`, `batch.py`, `watch.py` or `gui.py`. It decides which backend reads the PDF. For commands and options, see [USAGE.md](USAGE.md).

## Choosing a backend

There are three, tried in this order:

1. **pdf2docx** (built on PyMuPDF): best layout fidelity, keeps images.
2. **pdfplumber + python-docx** (pure-Python pdfminer, no PyMuPDF): the policy-safe backend for Windows PCs where Application Control blocks PyMuPDF, and the first choice in auto mode for mixed digital/scanned PDFs when OCR is installed. See [Layout fidelity](#layout-fidelity).
3. **OCR**: pdf2image (Poppler) renders each page, Tesseract's `image_to_data` gives word boxes, and the same layout engine groups them into paragraphs, headings, columns and tables. Thin table rules are erased first (pure Pillow) so cells read cleanly; solid shapes and photos are left alone and kept as cropped pictures. Page size follows the scan.

| Mode | What happens |
|------|--------------|
| `--mode auto` (default) | Checks the text layer (PyMuPDF, or pdfplumber if PyMuPDF can't load). Scanned/image-only PDFs (under half the pages with text) go to OCR. Digital PDFs go to pdf2docx, then pdfplumber if pdf2docx is blocked, fails, or keeps under 10% of the text. OCR is used for a digital PDF only as a last resort when neither digital backend can read it. |
| `--mode native` | Digital backends only (pdf2docx, else pdfplumber). Never runs OCR. |
| `--mode layout` | pdfplumber + python-docx only. Never loads PyMuPDF. |
| `--mode ocr` | OCR only. Add `--ocr-flat` for plain text without layout reconstruction. |

The `.docx` result reports which backend ran (`method`: `pdf2docx`, `pdfplumber` or `ocr`) and why any earlier one was skipped (`fallback_reason`).

What it will and won't do to your files:

- The source PDF is only opened for reading.
- Output is written to a hidden temp file in the destination folder, fsynced, then published atomically. A failed or interrupted conversion leaves nothing behind.
- An existing `.docx` is never replaced unless you pass `--overwrite`, including one that appears while the conversion is running.
- No hardcoded user paths. Binaries are found via CLI flag, then environment variable, then a bundled `vendor/` folder (frozen builds), then `PATH`, then standard system install locations.

Mixed PDFs (digital text plus scanned pages or scanned regions): in `auto` and `layout` mode, with OCR installed, the pdfplumber backend keeps the digital text editable and OCRs only the image regions that look like text; photos inside them stay pictures. Without OCR, those regions stay as pictures and the tool warns. `--mode native` never OCRs, so scans there stay as images.

## A blocked DLL is not a broken PDF

`backends.py` tries each native library once per run and remembers the answer. On a managed Windows PC the import can fail because policy refuses the DLL. That gets recorded as a policy block. Otherwise people would be told that a perfectly good file is corrupt. [WINDOWS_BUILD.md](WINDOWS_BUILD.md) has the details.

## Layout fidelity

The pdfplumber backend tries to look like the original while keeping the words editable. It never pastes in a picture of the whole page.

- **Page geometry:** one Word section per PDF page with the same size and orientation; margins come from where the content sits (clamped to 0.25 to 2 inches).
- **Text:** font family (subset prefixes removed; Helvetica maps to Arial, Times to Times New Roman, Courier to Courier New), size, colour, bold and italic per run. Headings get real Word heading styles; bullets become "List Bullet" paragraphs with the original indent; alignment, indents, line pitch and paragraph spacing are kept.
- **Running headers and footers** that repeat near the top or bottom of most pages go into the Word header/footer; page numbers become a live PAGE field that starts at the PDF's own number (e.g. 139). Wrapped footers are matched as a block, ignoring spacing and punctuation, and mirrored odd/even layouts get separate even-page footers. Needs at least two pages.
- **Columns:** two-column stretches become real Word columns (continuous section with matching widths and a column break), so text reflows like the original.
- **Tables:** ruled tables keep column widths, row heights and merged cells; one-column text boxes (e.g. Learning outcome / Assessment criteria) and label/value blocks with rules between rows only are tables too, checked before any figure crop. Wrapped cell lines are rejoined and numbered items keep a hanging indent. Aligned text without rules becomes a borderless table.
- **Images:** placed at their exact page position and size (anchored, aspect ratio preserved). Plain JPEGs are embedded byte-for-byte; others are rendered at their native resolution (150 to 300 dpi).
- **Vector figures** (charts, diagrams) are cropped into a single picture together with their labels, and those labels are not repeated as text. Underlines, table rules and shaded text boxes stay native.
- **Backgrounds:** a full-page backdrop under real text is dropped; a partial panel is rendered without its text and placed behind the editable text.
- **Renderer:** crops come from pypdfium2 (ships with pdfplumber). If Application Control blocks it, Poppler is used; with neither, pictures are skipped (`pictures_skipped` in the JSON details) and their text stays as text.

pdf2docx (the default for clean digital PDFs when PyMuPDF loads) has its own layout engine; use `--mode layout` to get the behaviour above on any PC.

## Tests

```bash
python -m pip install ".[test]"
python -m pytest
```

The tests make their own sample PDFs with reportlab and Pillow, so there are no PDF files in the repo.

- `test_wdac.py` simulates Application Control by making the PyMuPDF/pdfplumber importers raise the real WDAC `ImportError` (and a lazy block inside pdf2docx). It checks one import attempt and one log line per run, routing to pdfplumber, no "corrupt PDF" warnings, the disable env var, and doctor's report.
- `test_layout.py` covers paragraph joining, de-hyphenation, heading levels, bullets, two-column order, table detection, grid-line removal and Tesseract TSV parsing, plus real OCR of a scanned table and a two-column page.
- `test_batch.py` covers folders and patterns, output naming, partial failures, concurrent workers writing same-named files, a worker crash, refused processes, stopping, and the CLI's `--output-dir`, `--log`, `--json` and exit codes.
- `test_gui.py` covers the Windows default and override for PyMuPDF, the worker (success, no-clobber, bad input) and, when tkinter and a display are available (`xvfb-run -a python -m pytest` on Linux), drives the real window end to end, including a simulated Explorer drop on Windows.
- `test_handbook.py` builds a two-page made-up unit specification (metadata block, four LO/AC boxes, mirrored wrapped footers numbered 139/140) and checks native tables, cell text, footers, page numbering and reading order, plus cases that must stay figures or body text.
- `test_fidelity.py` builds a three-page PDF (header/footer, coloured heading, bullets, JPEG photo, labelled vector chart, borderless table, two columns, a scanned note on a digital page, a landscape page) and checks page size/orientation/margins, header/footer PAGE field, fonts and colours, list styles, table cells, Word columns, image position/size/aspect, byte-identical JPEG, no duplicated chart labels, region OCR, backgrounds, and the WDAC paths: PyMuPDF blocked, pypdfium2 blocked (Poppler fallback), no renderer at all.
- `test_converter.py` covers every routing path, overwrite protection, atomic writes, source immutability and password-protected PDFs on both analysers.
- Integration tests run the real engines and skip themselves when Poppler or Tesseract is missing.
