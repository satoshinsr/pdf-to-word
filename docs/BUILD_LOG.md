# Build log

This reached version 1.4.0 without any Git history. What follows comes from the code and its comments.

## How it ended up this shape

The awkward part was Application Control. On a managed Windows PC it can refuse to load PyMuPDF's `_extra.pyd`, and pdf2docx needs PyMuPDF, so one policy takes out the best backend. `plumber.py` and `layout.py` are the answer to that. They rebuild the layout without touching PyMuPDF.

Each blocked load also writes an event to the Windows Code Integrity log. Retrying for every file would fill the log with the same error, so `backends.py` tries once and remembers the result. Set `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf` to skip even that first try.

Batch work uses processes because the PDF libraries aren't thread-safe. It takes more memory, but a damaged file only brings down its own worker.

Watch mode polls the folder. File events behave differently on network shares and synced folders. Polling notices a file a little later, but it works the same everywhere.

Drag and drop goes through `ctypes` in `windrop.py`. The usual tkinter add-on brings another unsigned DLL, and the PCs this was written for might block that too.

## Changed for the public version

- `tests/test_handbook.py` uses made-up unit content. The page geometry it checks hasn't changed.
- Python 3.10 is now the minimum. It used to say 3.9, which hasn't been tested.
- `tests/conftest.py` sends PyMuPDF's messages to stderr. PyMuPDF 1.28 held on to pytest's captured output, and eight tests failed falsely once that stream closed.
- The long README is now split across `docs/`.

## Checked in a Linux container

With Python 3.10, Tesseract and Poppler, 178 tests passed. One was skipped because it needs Windows. On Python 3.13 without tkinter it was 175 passed and four skipped.

A generated digital PDF went through pdf2docx, and a generated scan went through OCR. The tool refused to overwrite an existing file, as it should.

The Windows packaging script, the installer and the signing step were not run for this version.

## Checked on Windows 11

24 December 2026, Python 3.14.6, with Tesseract and Poppler installed and the newest version of each package: 179 tests passed and none were skipped. PyMuPDF loaded normally on that PC, so the policy block was still simulated. With `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf` set, a generated PDF was converted by pdfplumber instead of pdf2docx.

`pyproject.toml` now sets `pythonpath`, because plain `pytest` failed with `No module named 'pdf_to_word'` unless the package was installed.
