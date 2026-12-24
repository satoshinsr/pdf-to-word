"""Stand-in converters for batch tests. Worker processes import them by name."""

import os
import time
from pathlib import Path

from pdf_to_word.converter import ConversionError, ConversionResult
from pdf_to_word.fsutil import atomic_output


def fake_convert(source, output, progress=None, overwrite=False, **_options):
    """Writes the source name and worker pid; 'bad' fails, 'odd' raises, 'crash' kills the process."""
    name = Path(source).name
    if "bad" in name:
        raise ConversionError(f"Cannot convert {name}")
    if "odd" in name:
        raise KeyError(name)
    with atomic_output(output, overwrite=overwrite) as tmp:
        tmp.write_text(f"{source}|{os.getpid()}", encoding="utf-8")
        if progress:
            progress(1, 1)
        time.sleep(0.2)  # keep several temp files open at the same moment
        if "crash" in name:
            os._exit(7)
    return ConversionResult(source=str(source), output=str(output), mode="auto", method="fake")
