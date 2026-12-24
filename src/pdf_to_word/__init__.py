"""pdf-to-word: convert native-text and scanned PDFs into editable .docx files."""

__version__ = "1.4.0"

from .converter import ConversionError, ConversionResult, convert_pdf  # noqa: E402

__all__ = ["__version__", "convert_pdf", "ConversionResult", "ConversionError"]
