# PyInstaller spec: Windows 11 desktop app (onedir) with a GUI exe and a console CLI exe.
#
#   pyinstaller packaging/pdf-to-word-win11.spec --noconfirm
#   (or run packaging/build_win11.ps1, which wraps this)
#
# Output: dist/PDF to Word/
#           PDF to Word.exe     windowed tkinter GUI (double-click)
#           pdf-to-word.exe     console CLI (doctor, scripts, watch mode)
#           _internal/...       Python runtime, libraries and vendor/ (optional OCR binaries)
# A vendor\ folder placed next to the .exe files after the build is found too.
#
# Environment switches (read at build time):
#   PDF2W_WDAC_SAFE=1   leave out PyMuPDF, pdf2docx, OpenCV and NumPy entirely. Use for PCs whose
#                       Application Control policy blocks PyMuPDF's _extra.pyd: nothing unsigned
#                       is shipped that would only be blocked, and the build shrinks by ~300 MB.
#                       Digital PDFs then use the pdfplumber layout backend.
#   PDF2W_APP_NAME      folder / GUI exe name (default "PDF to Word").
#
# Optional OCR bundle (copied to <app>/_internal/vendor and found automatically at run time):
#   packaging/vendor/tesseract/tesseract.exe (+ its DLLs) and tessdata/eng.traineddata
#   packaging/vendor/poppler/bin/pdftoppm.exe, pdfinfo.exe (+ their DLLs)
import os
import sys

from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs, collect_submodules

SPEC_DIR = os.path.dirname(os.path.abspath(SPEC))  # noqa: F821 (SPEC is injected by PyInstaller)
PROJECT = os.path.dirname(SPEC_DIR)
SRC = os.path.join(PROJECT, "src")
VENDOR = os.path.join(SPEC_DIR, "vendor")
WDAC_SAFE = os.environ.get("PDF2W_WDAC_SAFE", "").strip().lower() in ("1", "true", "yes", "on")
APP_NAME = os.environ.get("PDF2W_APP_NAME", "PDF to Word")
ICON = os.path.join(SPEC_DIR, "app.ico")
ICON = ICON if os.path.isfile(ICON) else None


def _check_vendor() -> None:
    tess_dir = os.path.join(VENDOR, "tesseract")
    exe = ".exe" if sys.platform.startswith("win") else ""
    if os.path.isdir(tess_dir):
        if not os.path.isfile(os.path.join(tess_dir, "tesseract" + exe)):
            raise SystemExit(f"vendor/tesseract exists but has no tesseract{exe}")
        if not os.path.isfile(os.path.join(tess_dir, "tessdata", "eng.traineddata")):
            raise SystemExit("vendor/tesseract/tessdata/eng.traineddata is missing (OCR needs it)")
    pop_dir = os.path.join(VENDOR, "poppler", "bin")
    if os.path.isdir(os.path.join(VENDOR, "poppler")):
        for tool in ("pdftoppm", "pdfinfo"):
            if not os.path.isfile(os.path.join(pop_dir, tool + exe)):
                raise SystemExit(f"vendor/poppler/bin/{tool}{exe} is missing")


_check_vendor()

datas = []
binaries = []
# python-docx: default.docx and XML templates (also collected as .py below, see module_collection_mode)
datas += collect_data_files("docx")
# pdfplumber -> pdfminer.six needs its CMap and font-metric data; pypdfium2 ships pdfium as a DLL
datas += collect_data_files("pdfminer")
datas += collect_data_files("pdfplumber")
datas += collect_data_files("pypdfium2")
datas += collect_data_files("pypdfium2_raw")
binaries += collect_dynamic_libs("pypdfium2_raw")
if os.path.isdir(VENDOR):
    datas.append((VENDOR, "vendor"))

hiddenimports = (
    collect_submodules("pdf_to_word")
    + collect_submodules("pdfminer")
    + ["pdfplumber", "pypdfium2", "pypdfium2_raw", "pytesseract", "pdf2image", "PIL.ImageDraw"]
)
excludes = ["matplotlib", "IPython", "pytest", "pandas", "scipy", "pymupdf4llm", "pymupdf.layout"]

if WDAC_SAFE:
    excludes += ["pymupdf", "fitz", "pdf2docx", "cv2", "numpy", "fire"]
else:
    datas += collect_data_files("pdf2docx")
    datas += collect_data_files("pymupdf")
    hiddenimports += collect_submodules("pdf2docx") + ["pymupdf", "fitz"]

common = dict(
    pathex=[SRC],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=excludes,
    # python-docx resolves its templates relative to its own source files, so it must
    # exist as real .py files on disk rather than inside the PYZ archive.
    module_collection_mode={"docx": "py"},
    noarchive=False,
)

a_gui = Analysis([os.path.join(SPEC_DIR, "gui_entry.py")], **common)  # noqa: F821
a_cli = Analysis([os.path.join(SPEC_DIR, "entry.py")], **common)  # noqa: F821

exe_gui = EXE(  # noqa: F821
    PYZ(a_gui.pure),  # noqa: F821
    a_gui.scripts,
    [],
    exclude_binaries=True,
    name=APP_NAME,
    console=False,  # windowed: no terminal
    icon=ICON,
    upx=False,  # UPX-packed DLLs break signatures and trip antivirus/WDAC
)
exe_cli = EXE(  # noqa: F821
    PYZ(a_cli.pure),  # noqa: F821
    a_cli.scripts,
    [],
    exclude_binaries=True,
    name="pdf-to-word",
    console=True,
    icon=ICON,
    upx=False,
)
coll = COLLECT(  # noqa: F821
    exe_gui,
    a_gui.binaries,
    a_gui.datas,
    exe_cli,
    a_cli.binaries,
    a_cli.datas,
    name=APP_NAME,
    upx=False,
)
