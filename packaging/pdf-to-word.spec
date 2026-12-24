# PyInstaller spec for pdf-to-word.  Build from the project root:
#     pyinstaller packaging/pdf-to-word.spec --noconfirm
#
# To ship OCR binaries inside the app, place them before building at:
#     packaging/vendor/tesseract/   (tesseract[.exe], its DLLs/libs and tessdata/)
#     packaging/vendor/poppler/bin/ (pdftoppm[.exe], pdfinfo[.exe] and their DLLs/libs)
# They are copied to <app>/vendor/... and found automatically at runtime.
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

SPEC_DIR = os.path.dirname(os.path.abspath(SPEC))  # noqa: F821 (SPEC is injected by PyInstaller)
PROJECT = os.path.dirname(SPEC_DIR)
VENDOR = os.path.join(SPEC_DIR, "vendor")

datas = []
datas += collect_data_files("pdf2docx")
datas += collect_data_files("docx")  # python-docx's default.docx template is required at runtime
datas += collect_data_files("pymupdf")
datas += collect_data_files("pdfminer")  # CMaps/fonts metrics used by pdfplumber
if os.path.isdir(VENDOR):
    datas.append((VENDOR, "vendor"))

hiddenimports = (
    collect_submodules("pdf2docx")
    + collect_submodules("pdf_to_word")
    + collect_submodules("pdfminer")
    + ["pymupdf", "fitz", "pdfplumber"]
)

a = Analysis(  # noqa: F821
    [os.path.join(SPEC_DIR, "entry.py")],
    pathex=[os.path.join(PROJECT, "src")],
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["tkinter", "matplotlib", "IPython", "pytest", "pandas", "scipy", "pymupdf4llm", "pymupdf.layout"],
    # python-docx locates its XML templates relative to its own source files,
    # so collect it as plain .py files on disk rather than inside the archive.
    module_collection_mode={"docx": "py"},
    noarchive=False,
)
pyz = PYZ(a.pure)  # noqa: F821

# One-folder build: starts faster than --onefile and keeps vendor/ next to the exe.
exe = EXE(  # noqa: F821
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="pdf-to-word",
    console=True,
    upx=False,
)
coll = COLLECT(exe, a.binaries, a.datas, name="pdf-to-word", upx=False)  # noqa: F821
