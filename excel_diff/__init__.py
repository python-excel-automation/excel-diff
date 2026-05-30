"""Compare two CSV/Excel files and produce a highlighted diff workbook."""

from .differ import DiffResult, diff_files, diff_frames

__all__ = ["diff_frames", "diff_files", "DiffResult", "__version__"]
__version__ = "0.1.0"
