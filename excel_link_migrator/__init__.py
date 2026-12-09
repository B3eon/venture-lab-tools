"""Excel & Power BI Link/Data-Source Inventory Scanner & Safe Repoint Utility."""

from .license import (
    LICENSE_ENV_VAR,
    LicenseError,
    LicenseStatus,
    generate_license_key,
    resolve_license,
    save_license,
    verify_license_key,
)
from .mapping import MappingRule, apply_rules_to_target, load_mapping_file
from .models import FileScanError, LinkFinding, ScanResult
from .repoint import FileRepointSummary, RepointChange, RepointResult, repoint_path
from .scanner import scan_path

__all__ = [
    "FileRepointSummary",
    "FileScanError",
    "LICENSE_ENV_VAR",
    "LicenseError",
    "LicenseStatus",
    "LinkFinding",
    "MappingRule",
    "RepointChange",
    "RepointResult",
    "ScanResult",
    "apply_rules_to_target",
    "generate_license_key",
    "load_mapping_file",
    "repoint_path",
    "resolve_license",
    "save_license",
    "scan_path",
    "verify_license_key",
]
__version__ = "0.2.0"
