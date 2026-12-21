"""xlsx-split: Split multi-sheet Excel workbooks into standalone .xlsx files."""

from .sanitize import resolve_unique_path, sanitize_filename
from .splitter import SplitOptions, SplitResult, split_workbook

__version__ = "0.1.0"

__all__ = [
    "SplitOptions",
    "SplitResult",
    "__version__",
    "resolve_unique_path",
    "sanitize_filename",
    "split_workbook",
]
