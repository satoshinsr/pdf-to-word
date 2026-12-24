# Field guide

A walk through the code for someone who needs to change it or work out why a file came out badly. [How it works](HOW_IT_WORKS.md) covers the layout rules, [USAGE.md](USAGE.md) lists every option, and [WINDOWS_BUILD.md](WINDOWS_BUILD.md) covers packaging.

File names without a folder are in `src/pdf_to_word/`.

## What it does

It turns a PDF into a Word file you can edit. That covers PDFs with real text, scans, and files that mix the two.

The harder problem is the PC it runs on. Managed Windows PCs can use Application Control, which may refuse to load PyMuPDF's DLL. pdf2docx depends on PyMuPDF, so the usual converter stops working even though nothing is wrong with the PDF. This tool notices that, says so, and uses a different backend.

## How it is built

Every way in ends at one function, `convert_pdf()` in `converter.py`.

| File | Job |
| --- | --- |
| `cli.py`, `gui.py`, `watch.py` | Command line, desktop window and folder watcher |
| `batch.py` | Finds the inputs, plans the outputs and runs the workers |
| `converter.py` | Picks a backend and falls back if it fails |
| `analysis.py` | Checks whether each page has real text |
| `backends.py` | Tries to load each library and records why it failed |
| `native.py` | Backend 1: pdf2docx |
| `plumber.py` | Backend 2: pdfplumber |
| `ocr.py` | Backend 3: Poppler and Tesseract |
| `layout.py`, `figures.py`, `docxwriter.py` | Work out paragraphs, tables and columns, then write the Word file |
| `fsutil.py` | Safe output files |

Backends 2 and 3 share `layout.py`. Both reduce a page to positioned words (`Word`), and `build_page()` groups them into paragraphs, headings and tables. pdf2docx has its own engine and does not use any of this.

### Choices that shape the code

**A blocked library is not a broken PDF.** `classify_exception()` reads the whole chain of errors and sorts it into blocked by policy, DLL failure, not installed or something else. Without that, a policy block would be reported as a corrupt file.

**Each library is tried once.** `probe()` remembers the result. Every refused load writes an event to the Windows Code Integrity log, so trying again for each file would fill it with the same entry. `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf` skips even the first attempt, and `apply_platform_defaults()` in `gui.py` sets that by default on Windows.

**Batches use processes, not threads.** PDFium and MuPDF are not thread-safe. Processes use more memory, but a PDF that crashes one takes down only that worker. `MAX_WORKERS` is 8.

**The folder watcher polls.** File system events behave differently on network shares and synced folders, so `Watcher.poll()` compares size and modified time instead. It is slower to notice a file and works the same everywhere.

**Drag and drop uses `ctypes`.** `windrop.py` calls Windows directly. The usual tkinter add-on ships another unsigned DLL, which the same policy might block.

## What happens when you run it

Take `pdf-to-word report.pdf`.

1. `main()` in `cli.py` reads the options and calls `_run_convert()`.
2. `expand_inputs()` turns files, folders and patterns into a list. `plan_outputs()` gives each one its own `.docx` path, so two files called `report.pdf` don't collide in one output folder.
3. `run_batch()` converts them here with one worker, or in a pool with more.
4. `convert_pdf()` checks that the file starts like a PDF, that the output is not the input, and that the output doesn't already exist.
5. `analyse_text_layer()` counts the pages that have text.
6. `_run_auto()` picks the order:
   - At least half of the pages are scans: straight to OCR.
   - A digital PDF: pdf2docx, then pdfplumber.
   - Mixed pages, with OCR installed: pdfplumber first, because it can OCR only the scanned parts.
7. `_run_digital()` tries each backend and counts the characters in the result. If a backend kept less than 10% of the original text (`MIN_NATIVE_TEXT_RATIO`), it moves on to the next.
8. The Word file is written to a temporary name beside the target. `atomic_output()` moves it into place only if everything worked.

The result is a `ConversionResult`. `method` says which backend was used, and `fallback_reason` says why an earlier one was not. Add `--json` to see both.

### When it goes wrong

| Exit code | Meaning |
| --- | --- |
| 0 | All files converted |
| 1 | At least one file failed |
| 2 | Bad options |
| 3 | Nothing failed, but at least one output already existed |
| 130 | Stopped with Ctrl+C. Finished files are kept |

Start with `pdf-to-word doctor`. It lists each library and program, and the policy hint if one is blocked.

- **"no usable text layer ... OCR fallback is unavailable"** means the PDF is a scan, and Tesseract or Poppler is missing.
- **Scanned pages stay as pictures.** Either OCR is missing, or `--mode native` was used, which never runs it. The tool prints a warning with the page numbers.
- **The same file looks different on two PCs.** One used pdf2docx and the other pdfplumber. Use `--mode layout` on both.
- **A password-protected PDF** needs `--password`, or the `PDF_TO_WORD_PASSWORD` variable.
- **The watcher skips a file.** `_process()` recognises content by its SHA-256, so a renamed copy is logged as `duplicate`. A file that failed is not tried again until its content changes or the watcher restarts.

## Running, testing and extending

```powershell
python -m pip install ".[test]"
pytest
```

Run it from the repository root. `pythonpath = ["src"]` in `pyproject.toml` lets the tests import the package without a `PYTHONPATH`.

The tests create their own PDFs, so none are stored here. Those that need Tesseract, Poppler, a display or Windows skip themselves when it is missing.

### What the tests need

| Package | Used for |
| --- | --- |
| reportlab | Draws the sample PDFs. Only the tests use it |
| pdf2docx, PyMuPDF | Backend 1 |
| pdfplumber, python-docx | Backend 2. python-docx also writes the OCR output |
| pdf2image, pytesseract, Pillow | Backend 3 |
| pypdfium2 | Draws page regions for pictures |

pip installs all of these. Tesseract and Poppler are separate programs:

```powershell
winget install UB-Mannheim.TesseractOCR
winget install oschwartz10612.Poppler
```

Put Poppler on `PATH`, because `requires_poppler` in `tests/conftest.py` looks nowhere else. Tesseract is found on `PATH`, in its usual install folder, or through `PDF_TO_WORD_TESSERACT_CMD`. A run without them still passes, but it has not tested OCR, so read the skip list that pytest prints at the end.

### When PyMuPDF is blocked

PyMuPDF loads a compiled file, `pymupdf._extra`. Under Application Control (WDAC), Windows can refuse it:

```text
DLL load failed while importing _extra: An Application Control policy has blocked this file.
```

`probe()` in `backends.py` catches that once, marks PyMuPDF and pdf2docx as blocked, and logs a warning. `_run_digital()` then uses pdfplumber. If the policy only stops the file later, in the middle of a conversion, `mark_failed()` records it and the same fallback follows. Scans go to Poppler and Tesseract, which don't use PyMuPDF.

To see how a blocked PC behaves without having one:

```powershell
$env:PDF_TO_WORD_DISABLE_BACKENDS = "pymupdf"
pdf-to-word report.pdf --json
```

`tests/test_wdac.py` goes further and raises the real error text that Windows gives.

**A layout fix** usually belongs in `layout.py`. It works on plain dataclasses, so you can test it without a PDF. See `tests/test_layout.py`. Check the scanned and digital paths, because both use it.

**A new backend** needs an importer in `IMPORTERS` in `backends.py`, a place in `DIGITAL` in `converter.py`, and an entry in `_engine()`. It should write to the path it is given and leave `PasswordProtectedError` to pass through.

**A new policy error message** goes in `_POLICY_PATTERNS`, with a case in `tests/test_wdac.py`.

Keep two rules. Never open the source PDF for writing, and always write output through `atomic_output()`. `tests/test_converter.py` checks both.

## Limits, and what has not been tested

- A PDF records where letters sit, not paragraphs or tables. Everything in `layout.py` is an informed guess, and dense pages will need tidying.
- OCR errors are not marked. Proofread anything that came from a scan.
- With one worker, a PDF that crashes the library stops the batch. Use `--workers 2` or more for files you don't trust.
- An unsigned packaged build may be blocked too, since a strict policy checks every DLL in it.
- On Windows 11 with Python 3.14, Tesseract and Poppler, all 179 tests passed. In a Linux container, 178 passed on Python 3.10 with one skipped, and 175 passed on 3.13 with four skipped.
- Application Control was simulated in those tests. This version has not been run on a PC with the policy switched on.
- The Windows build script, the installer, code signing and real drag and drop were not checked again. macOS is untested.
