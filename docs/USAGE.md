# Usage

## Install

Requires Python 3.10+.

```bash
python -m pip install .            # from this folder
python -m pip install ".[test]"    # plus pytest + reportlab for the test suite
```

The Python packages (pdf2docx, PyMuPDF, pdfplumber, python-docx, pdf2image, pytesseract, Pillow) install automatically. **OCR also needs two system programs: Poppler and Tesseract.** Native conversion works without them.

### Windows

```powershell
py -m pip install .
winget install UB-Mannheim.TesseractOCR      # or the installer from github.com/UB-Mannheim/tesseract/wiki
winget install oschwartz10612.Poppler        # or download a zip from github.com/oschwartz10612/poppler-windows/releases
pdf-to-word doctor
```

Tesseract's default folder (`C:\Program Files\Tesseract-OCR`) is found even when it is not on `PATH`. If Poppler is unzipped somewhere else, either add its `Library\bin` folder to `PATH` or set it once:

```powershell
setx PDF_TO_WORD_POPPLER_PATH "D:\tools\poppler-24.08.0\Library\bin"
setx PDF_TO_WORD_TESSERACT_CMD "D:\tools\Tesseract-OCR\tesseract.exe"
```

For other languages, tick them in the Tesseract installer, then use e.g. `--lang deu` or `--lang eng+fra`.

### macOS

```bash
python3 -m pip install .
brew install poppler tesseract
brew install tesseract-lang        # optional: all other OCR languages
pdf-to-word doctor
```

Homebrew's `/opt/homebrew/bin` (Apple silicon) and `/usr/local/bin` (Intel) are searched even when an app launched from Finder has a minimal `PATH`.

### Linux

```bash
python3 -m pip install .            # inside a venv if your distro marks Python as externally managed
# Debian / Ubuntu
sudo apt install poppler-utils tesseract-ocr          # + tesseract-ocr-deu etc. for more languages
# Fedora
sudo dnf install poppler-utils tesseract
# Arch
sudo pacman -S poppler tesseract tesseract-data-eng
pdf-to-word doctor
```

## Commands

```text
pdf-to-word INPUT [MORE ...] [-o OUT | --output-dir DIR] [--recursive] [--workers N]
            [--mode auto|native|layout|ocr] [--overwrite] [--json] [--log FILE]
            [--lang eng] [--dpi 300] [--psm N] [--ocr-flat] [--password PW] [-v|-q]
pdf-to-word --watch DIR [--output-dir DIR] [--recursive] [--once]
            [--interval 2] [--stable-polls 3] [--log FILE] [conversion options]
pdf-to-word doctor [--json] [--lang eng] [--tesseract-cmd PATH] [--poppler-path DIR]
```

- `INPUT` is a PDF, a folder or a pattern such as `"scans/*.pdf"`; see [Batch conversion](#batch-conversion).
- `-o` takes a file path or a directory. With several inputs it must be a directory, the same as `--output-dir`.
- Encrypted PDFs: `--password`, or better `PDF_TO_WORD_PASSWORD` so it stays out of shell history.
- `--json` prints one result object per file, handy for scripts. `details` holds backend counts: `paragraphs`, `headings`, `tables`, `images`, and when they happen `ocr_regions`, `pictures_skipped`, `backgrounds_dropped`, `ocr_unavailable`.
- Also runs as `python -m pdf_to_word ...`.
- Environment variables: `PDF_TO_WORD_TESSERACT_CMD`, `PDF_TO_WORD_POPPLER_PATH`, `PDF_TO_WORD_PASSWORD`, `PDF_TO_WORD_DISABLE_BACKENDS` (comma-separated: `pymupdf`, `pdf2docx`, `pdfplumber`).

Exit codes: `0` everything converted, `1` at least one file failed (the others are still converted), `2` usage error, `3` nothing failed but at least one output already exists, `130` interrupted with Ctrl+C. `doctor` returns `0` when auto mode is fully ready (a digital backend plus OCR), `1` when only some modes work, `2` when none do.

### Batch conversion

```bash
pdf-to-word a.pdf b.pdf c.pdf                        # each .docx beside its PDF
pdf-to-word reports/ --recursive --output-dir word   # a folder tree, subfolders kept under word/
pdf-to-word "scans/*.pdf" --output-dir word --workers 4 --json --log batch.jsonl
```

- **One bad PDF never stops the rest.** Each file ends as `ok`, `exists` or `failed`, a summary line follows (`3 of 4 converted, 1 failed`), and the exit code says whether anything went wrong. A missing file, an empty folder and a pattern with no matches count as failures too.
- **Output names never clash.** If two inputs would give the same name in one folder (`jan/report.pdf` and `feb/report.pdf`), the second becomes `report (2).docx` and the tool says so. The same PDF given twice is converted once.
- **`--json`** prints one object per file on stdout as it finishes, with `status`, `source`, `output` and either the conversion details or `error`; the summary goes to stderr.
- **`--log FILE`** appends one JSON line per file in the same format as watch mode, then a `batch_summary` line with the totals.
- **`--workers N`** converts up to N files at once (default 1, at most 8 or the number of CPUs). Workers are separate processes because the PDF libraries are not thread-safe, so each needs its own memory: 2 to 4 is sensible for OCR. If a damaged PDF crashes its worker, only that file fails. With one worker there is no such isolation, as before. If the PC refuses to start worker processes, files are converted one at a time instead.
- With `--workers`, results are reported as they finish, so match them by `source` rather than by order. On a PC that blocks PyMuPDF each worker tries the DLL once; set `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf` to avoid the extra event-log entries.
- Ctrl+C keeps finished files and leaves no partial output.

### Watch-folder mode

```bash
pdf-to-word --watch ~/Scans --output-dir ~/Scans/word --recursive
```

- **Stability:** a PDF is converted only after its size and modification time stay unchanged for `--stable-polls` scans (default 3 × 2 s) and it can be opened for reading, so files still copying, downloading or syncing are left alone.
- **Deduplication:** every PDF is SHA-256 hashed. Identical content is converted once, whatever the file is called; copies are logged as `duplicate`.
- **Log:** `DIR/.pdf-to-word/conversions.jsonl` (or `--log FILE`), one JSON object per line with `ts`, `event` (`converted`, `duplicate`, `skipped_exists`, `failed`), `source`, `sha256`, `output`, `method`, `fallback_reason`, `pages`, `duration_s`, `warnings` / `error`. Dedup state is rebuilt from this log on restart. Delete the log to start fresh.
- A failing PDF is logged and skipped until its content changes; the watcher keeps running.
- Hidden files, `~$` lock files and the output folder are ignored. Polling rather than OS file events means the same behaviour on local disks, network shares and synced folders.
- `--once` converts what is there now and exits, for cron, launchd or Task Scheduler.

Run it in the background:

- **Linux (systemd user service):** `ExecStart=%h/.local/bin/pdf-to-word --watch %h/Scans -q` in `~/.config/systemd/user/pdf-to-word.service`, then `systemctl --user enable --now pdf-to-word`.
- **macOS (launchd):** a LaunchAgent plist with `ProgramArguments` `[/path/to/pdf-to-word, --watch, $HOME/Scans, -q]` and `KeepAlive` true, loaded with `launchctl load`.
- **Windows:** Task Scheduler, trigger "At log on", action `pdf-to-word.exe --watch "%USERPROFILE%\Scans" -q`.
