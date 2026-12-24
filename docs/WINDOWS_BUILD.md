# Windows, WDAC and packaging

## Windows 11 and Application Control (WDAC)

Managed Windows 11 PCs often run WDAC, Smart App Control or AppLocker. These can refuse to load unsigned Python extension DLLs, typically PyMuPDF's `_extra.pyd`:

```text
ImportError: DLL load failed while importing _extra: An Application Control policy has blocked this file.
```

pdf-to-word handles this with no setup:

- Each native backend is imported once per run. A block is classified (policy block, other DLL failure, not installed), logged once, and cached, so there is one warning instead of a traceback at every stage or for every file.
- A policy block is a fact about the PC, never reported as a corrupt PDF.
- Digital PDFs then go to the pdfplumber layout backend, not to flat OCR. OCR still handles scans.
- `pdf-to-word doctor` shows `[BLCK]` for blocked components and prints which backend auto mode will use on this PC.
- To stop even trying (each blocked attempt writes an event to the Code Integrity log), set `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf`. Doctor then shows `[OFF ]`.

pdfplumber depends on pdfminer.six, which imports `cryptography` (a compiled `_rust.pyd`). If a strict policy blocks that too, doctor shows it as blocked and auto mode falls back to OCR. In that case ask IT for a publisher or hash allow rule for the Python environment, or ship the signed PyInstaller build below.

### Moving to another Windows 11 PC: checklist

1. Install Python 3.10+ from python.org (tick "Add python.exe to PATH"), or use the packaged build and skip to step 4.
2. In the project folder:
   ```powershell
   py -m venv .venv
   .venv\Scripts\activate
   py -m pip install --upgrade pip
   py -m pip install .
   ```
3. OCR binaries, one of:
   - `winget install UB-Mannheim.TesseractOCR` and `winget install oschwartz10612.Poppler`, or
   - unzip them anywhere and set `PDF_TO_WORD_TESSERACT_CMD` (path to `tesseract.exe`) and `PDF_TO_WORD_POPPLER_PATH` (Poppler's `Library\bin`) with `setx`, or
   - for the packaged build, put them in `vendor\tesseract\` and `vendor\poppler\bin\` next to `pdf-to-word.exe`.
4. Run `pdf-to-word doctor`. Every line should be `OK`, or `BLCK`/`OFF` for PyMuPDF and pdf2docx with "digital PDFs -> pdfplumber".
5. If PyMuPDF is blocked, optionally `setx PDF_TO_WORD_DISABLE_BACKENDS pymupdf` to silence the event-log entries.
6. Test with one digital and one scanned PDF: `pdf-to-word sample.pdf --json` shows the `method` used.

No paths need editing: nothing in the code refers to a user folder.

## Windows 11 desktop app (no Python or terminal needed)

`PDF to Word.exe` is a small window for people who don't use the command line:

- build a queue with **Add PDFs…** (select several), **Add folder…**, or by dropping files and folders on the window
- each Word file is saved beside its PDF, or in the **Output folder** if you choose one (with a single PDF you can also type a full `.docx` path there)
- choose **auto**, **layout** or **ocr**, tick **Plain OCR text** or **Overwrite existing .docx** if wanted
- **Convert** works through the queue, showing each file's status (Queued, Converting, OCR page 3 of 10, Done, Skipped, Failed) and result; a failed file does not stop the others. **Stop after this file** leaves the rest queued, and **Convert** again picks up whatever is not done
- **Show output** opens the folder of the selected file, or of the latest one
- **Doctor** runs the dependency check in the window

Drag and drop uses Windows' own shell messages through `ctypes`, so no extra (unsigned) DLL is shipped; on macOS and Linux use the buttons. The app converts one file at a time; for parallel conversion use the CLI's `--workers`.

It uses the same converter as the CLI, so writes are still atomic and no-clobber and the source PDF is never modified. On Windows it sets `PDF_TO_WORD_DISABLE_BACKENDS=pymupdf` unless that variable is already set (even to an empty value), and the **Allow PyMuPDF / pdf2docx** tick box switches it for the session. From a Python install it also runs as `pdf-to-word-gui` (any OS with tkinter).

### Building it

On a Windows 11 build machine with Python 3.12 from python.org:

```powershell
# portable folder + zip; WDAC-safe (no PyMuPDF/pdf2docx/OpenCV/NumPy); OCR binaries bundled; installer
powershell -ExecutionPolicy Bypass -File packaging\build_win11.ps1 -WdacSafe -VendorDir C:\build\ocr-bin -Installer
```

| Switch | Effect |
|--------|--------|
| `-WdacSafe` | Leaves out PyMuPDF, pdf2docx, OpenCV and NumPy (about 170 MB instead of about 400 MB). Digital PDFs use pdfplumber. Leave it off to ship pdf2docx for PCs that allow it. |
| `-VendorDir DIR` | Copies `DIR\tesseract\` (with `tessdata\eng.traineddata`) and `DIR\poppler\bin\` into the app, so users install nothing. The build stops if `eng.traineddata`, `pdftoppm.exe` or `pdfinfo.exe` is missing. Add more `.traineddata` files for other languages. |
| `-SignThumbprint T` | Signs every `.exe`, `.dll` and `.pyd` that is not already validly signed, plus the installer. |
| `-Installer` | Compiles `packaging\installer.iss` with Inno Setup 6 (`winget install JRSoftware.InnoSetup`). |
| `-Clean` | Deletes the build venv and previous output first. |

The output is `dist\PDF to Word\` with `PDF to Word.exe` (windowed) and `pdf-to-word.exe` (console, for `doctor`, scripts and watch mode), `dist\PDF-to-Word-<version>-win64[-wdac-safe].zip`, and with `-Installer` `dist\PDF-to-Word-<version>-setup.exe`. The script runs the bundled `pdf-to-word.exe doctor` as a smoke test before packaging.

The installer installs to Program Files by default (a per-user install is offered), adds Start-menu shortcuts including "check setup" (runs doctor), an optional desktop icon, and an "Open with" entry for PDFs without changing the default PDF app.

### WDAC and Code Integrity caveats

- **Unsigned code:** WDAC checks every `.exe`, `.dll` and `.pyd` as it loads. A PyInstaller build is mostly unsigned third-party DLLs, so on enforced PCs it needs either a publisher rule for your signing certificate (sign with `-SignThumbprint`) or a hash/path rule from IT. Signing only the exe is not enough. UPX compression is disabled because it breaks signatures.
- **Install location:** many policies trust only admin-writable folders. The installer's Program Files default works with those; a per-user install under `%LOCALAPPDATA%` or a portable zip in Downloads may be blocked.
- **Smart App Control** (consumer Windows 11) blocks unsigned apps outright and has no per-app exception; signing with a reputable certificate is the only fix.
- **Event log:** blocked loads appear under *Applications and Services Logs > Microsoft > Windows > CodeIntegrity > Operational* (events 3077 enforced, 3076 audit). Send IT the file names from there. Running an audit-mode policy first shows everything the app loads.
- **Mark of the Web:** a zip downloaded from the internet marks every file; unblock it (`Unblock-File` or Properties > Unblock) before extracting, or use the installer.
- Bundled Tesseract and Poppler DLLs are third-party binaries too and need the same allow rule.

## Packaging a standalone app (PyInstaller)

A spec file is in `packaging/`. Build on each target OS (PyInstaller does not cross-compile):

```bash
python -m pip install ".[build]"
pyinstaller packaging/pdf-to-word.spec --noconfirm
# result: dist/pdf-to-word/pdf-to-word(.exe)
dist/pdf-to-word/pdf-to-word doctor
```

Notes:

- It is a one-folder build: faster start-up than `--onefile`, and the `vendor/` folder sits next to the executable. Expect roughly 350 to 450 MB, mostly OpenCV and PyMuPDF pulled in by pdf2docx.
- The spec also collects pdfminer's CMap data, which pdfplumber needs for non-Latin fonts.
- On WDAC-managed PCs, sign `pdf-to-word.exe` **and every `.pyd`/`.dll` in `_internal\`** with your code-signing certificate, then ask IT to allow that publisher. Signing only the exe is not enough because WDAC checks each DLL as it loads.
- python-docx is collected as plain `.py` files (`module_collection_mode`) because it loads its XML templates relative to its own source path; without that, OCR output fails in frozen builds.
- **Bundling OCR binaries** so users install nothing: before building, copy them into `packaging/vendor/`:
  - `packaging/vendor/tesseract/`: `tesseract(.exe)`, its DLLs, and `tessdata/` with the `.traineddata` files you need. Also set `TESSDATA_PREFIX` if you move tessdata elsewhere.
  - `packaging/vendor/poppler/bin/`: `pdftoppm(.exe)`, `pdfinfo(.exe)` and their DLLs.
  On Windows, copy the whole Tesseract install folder and Poppler's `Library\bin`. On macOS and Linux, Homebrew and distro binaries link to shared libraries elsewhere on the system, so bundling there needs those libraries too (`otool -L` / `ldd` show which). Most Mac and Linux users are better served by `brew install` / `apt install` plus the app.
- Check licences before redistributing: pdf2docx is GPL-3.0, PyMuPDF is AGPL-3.0 or commercial, Poppler is GPL, Tesseract is Apache-2.0. A frozen app that bundles them inherits those terms, whatever this project's own licence says.
- macOS: sign and notarise with `codesign` and `notarytool` or Gatekeeper will block the download. Windows: an unsigned exe triggers SmartScreen; sign it with `signtool` if you distribute it.
- Alternatives: `pipx install .` gives each user an isolated CLI without freezing; `briefcase` produces native installers (`.msi`, `.dmg`, `.deb`) from the same `src/` layout.
