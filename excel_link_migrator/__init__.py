"""Excel & Power BI Link/Data-Source Inventory Scanner & Repoint Preview Utility."""

from .mapping import MappingRule, apply_rules_to_target, load_mapping_file
from .models import FileScanError, LinkFinding, ScanResult
from .repoint import (
    FileRepointSummary,
    ProPackageRequiredError,
    RepointChange,
    RepointResult,
    repoint_path,
)
from .scanner import scan_path

__all__ = [
    "FileRepointSummary",
    "FileScanError",
    "LinkFinding",
    "MappingRule",
    "ProPackageRequiredError",
    "RepointChange",
    "RepointResult",
    "ScanResult",
    "apply_rules_to_target",
    "load_mapping_file",
    "repoint_path",
    "scan_path",
]
__version__ = "0.3.0"
