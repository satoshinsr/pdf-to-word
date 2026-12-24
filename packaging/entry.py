"""PyInstaller entry point (absolute import so the frozen app finds the package)."""

import multiprocessing
import sys

from pdf_to_word.cli import main

if __name__ == "__main__":
    multiprocessing.freeze_support()
    sys.exit(main())
