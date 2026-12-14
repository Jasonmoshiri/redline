"""redline: AI edits to Word files as honest tracked changes, and a checker that proves a redline honest."""
__version__ = "0.1.0"

from .apply import EditError, Result, apply_edits  # noqa: E402
from .ooxml import DocxError, Package  # noqa: E402
from .verify import Finding, Report, verify  # noqa: E402

__all__ = ["__version__", "Package", "DocxError", "apply_edits", "Result", "EditError", "verify", "Report", "Finding"]
