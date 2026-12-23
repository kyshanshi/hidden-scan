"""Find text in documents that people cannot see but AI models can read."""
from .report import Finding, Report
from .scan import scan_bytes, scan_path

__version__ = "0.1.0"
__all__ = ["Finding", "Report", "scan_bytes", "scan_path"]
