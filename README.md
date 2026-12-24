# pdf-to-word

Turns PDFs into Word documents you can edit, including scans. It keeps working on Windows PCs where Application Control blocks the usual PDF library.

[How it works](docs/HOW_IT_WORKS.md) · [Field guide](docs/FIELD_GUIDE.md) · [Build log](docs/BUILD_LOG.md) · [Licence](LICENSE)

```powershell
pdf-to-word report.pdf
pdf-to-word scans\ --recursive --output-dir word --workers 4
pdf-to-word --watch inbox
pdf-to-word doctor
```

## Demo

There is no screenshot yet. When there is, it goes in [`docs/assets/`](docs/assets/):

- `docs/assets/before-after.png`: a PDF page next to the Word file made from it
- `docs/assets/gui.png`: the `pdf-to-word-gui` window

Use a made-up document, and check that no user name or folder path is visible. To show the image, replace this section's text with `![PDF page and the Word result](docs/assets/before-after.png)`.

## Three ways to read a PDF

`--mode auto` picks one of these for each file:

| Backend | Used for |
| --- | --- |
| pdf2docx, built on PyMuPDF | Ordinary digital PDFs |
| pdfplumber with python-docx | Digital PDFs when PyMuPDF is blocked or fails, and pages that mix text with scanned regions |
| Poppler with Tesseract | Scans |

The second backend has its own layout code. It rebuilds headings, tables, columns, headers, footers and page numbers as real Word objects.

Your PDF is only ever opened for reading. The Word file is written to a temporary name and moved into place at the end, so a failed run leaves nothing half-finished. An existing `.docx` is kept unless you pass `--overwrite`.

There is also a small desktop window, `pdf-to-word-gui`, for people who do not use a terminal.

## Quickstart

You need Python 3.10 or newer.

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install .
```

Scans also need two programs. Everything else works without them.

```powershell
winget install UB-Mannheim.TesseractOCR
winget install oschwartz10612.Poppler
```

Run `pdf-to-word doctor` to see what was found and which backend this PC will use. Then convert something:

```powershell
pdf-to-word sample.pdf --json
```

The JSON names the `method` that was used, and gives a `fallback_reason` if an earlier choice was skipped.

## Tests

```powershell
python -m pip install ".[test]"
pytest
```

`pyproject.toml` puts `src` on the import path, so there is no `PYTHONPATH` to set. The `test` extra adds pytest and reportlab, which draws the sample PDFs during the run. The runtime packages come with it: pdf2docx, PyMuPDF, python-docx, pdfplumber, pypdfium2, pdf2image, pytesseract and Pillow.

The OCR tests run the real Tesseract and Poppler programs, and skip themselves if either is missing. With both installed on Windows 11, all 179 tests pass and none are skipped.

If several OCR tests run at once and seem to hang, set `OMP_THREAD_LIMIT=1`; Tesseract's threads can fight over a small number of cores.

## When Windows blocks PyMuPDF

Application Control (WDAC) can refuse to load PyMuPDF's compiled file, `pymupdf._extra`. The error reads `DLL load failed while importing _extra: An Application Control policy has blocked this file`. pdf2docx needs PyMuPDF, so it goes too.

You don't have to change anything. PDFs with real text fall back to pdfplumber, and scans go to OCR, which never used PyMuPDF. `pdf-to-word doctor` shows the block. To skip the load attempt altogether, set `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf`. The [field guide](docs/FIELD_GUIDE.md#when-pymupdf-is-blocked) has the details.

## Project layout

| Path | Contents |
| --- | --- |
| `src/pdf_to_word/converter.py` | Routing and fallback between backends |
| `src/pdf_to_word/backends.py` | Import checks and the policy-block classification |
| `src/pdf_to_word/native.py`, `plumber.py`, `ocr.py` | The three backends |
| `src/pdf_to_word/layout.py`, `docxwriter.py`, `figures.py` | Layout analysis and Word output |
| `src/pdf_to_word/batch.py`, `watch.py`, `gui.py` | Ways to run it |
| `packaging/` | PyInstaller specs, the Windows build script and the Inno Setup installer |
| `docs/` | [Usage](docs/USAGE.md), [how it works](docs/HOW_IT_WORKS.md), [Windows and packaging](docs/WINDOWS_BUILD.md), [build log](docs/BUILD_LOG.md) |

## Limitations

A PDF stores where the letters go. It doesn't store paragraphs, so everything here is a reconstruction, and dense or unusual pages will need tidying in Word.

The two digital backends won't give you the same file, because pdf2docx has its own layout engine. Use `--mode layout` if several PCs need to match. OCR makes mistakes too, and the tool can't tell you which words are wrong, so proofread scans.

With one worker, a PDF that crashes the library stops the whole batch. Use two or more if you don't trust the files. An unsigned packaged build may also be blocked, because a strict policy checks every DLL inside it.

Built and tested on Windows 11. The test suite passes there and in a Linux container. The packaging script and installer were not rechecked for this version. macOS is untested, although the code looks for the tools in their usual places there.

## Licence

[MIT](LICENSE) covers the source in this repository. The libraries keep their own terms: pdf2docx is GPL-3.0, PyMuPDF is AGPL-3.0 or commercial, Poppler is GPL and Tesseract is Apache-2.0. Check those before you hand out a packaged build. The `-WdacSafe` build leaves out pdf2docx and PyMuPDF, but still bundles Poppler if you give it the binaries.
