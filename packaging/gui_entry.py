"""PyInstaller entry point for the windowed GUI app."""

import multiprocessing
import sys

from pdf_to_word.gui import main

if __name__ == "__main__":
    multiprocessing.freeze_support()
    sys.exit(main())
