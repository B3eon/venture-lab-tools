"""Data models and target classification helpers for excel-link-migrator."""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import asdict, dataclass, field
from typing import Any
from urllib.parse import unquote, urlparse

_UNC_RE = re.compile(r"^\\\\([^\\/\s]+)\\([^\\/\s]+)")
_WIN_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")


def classify_target(target: str) -> str:
    """Classify a discovered link/source target into a normalized type."""
    t = target.strip()
    lower = t.lower()
    if lower.startswith("file://"):
        return "file_uri"
    if _UNC_RE.match(t):
        return "unc_path"
    if _WIN_DRIVE_RE.match(t):
        return "windows_path"
    if lower.startswith(("http://", "https://")):
        parsed = urlparse(lower)
        if "sharepoint.com" in parsed.netloc or "/_layouts/" in parsed.path or "/sites/" in parsed.path:
            return "sharepoint_url"
        return "http_url"
    if "=" in t and any(k in lower for k in ("provider=", "data source=", "server=", "driver=", "dsn=")):
        return "connection_string"
    if lower.startswith("dde://"):
        return "dde_service"
    return "other"


def extract_target_root(target: str) -> str:
    """Extract server/share, drive, or host root for migration impact grouping."""
    t = target.strip()
    lower = t.lower()
    if lower.startswith("file://"):
        decoded = unquote(t[7:])
        stripped = decoded.lstrip("/")
        if stripped.startswith("\\\\") or stripped.startswith("//"):
            t = "\\\\" + stripped.lstrip("/\\").replace("/", "\\")
        elif _WIN_DRIVE_RE.match(stripped):
            t = stripped.replace("/", "\\")
        elif "/" in stripped and not decoded.startswith("/"):
            # e.g. file://server/share/file.xlsx
            t = "\\\\" + stripped.replace("/", "\\")
        else:
            parsed = urlparse(t)
            return f"file://{parsed.netloc or 'local'}"

    unc_match = _UNC_RE.match(t)
    if unc_match:
        return f"\\\\{unc_match.group(1)}\\{unc_match.group(2)}"

    if _WIN_DRIVE_RE.match(t):
        return f"{t[:2].upper()}\\"

    if lower.startswith(("http://", "https://")):
        parsed = urlparse(t)
        parts = [p for p in parsed.path.split("/") if p]
        if len(parts) >= 2 and parts[0].lower() in {"sites", "teams"}:
            return f"{parsed.scheme}://{parsed.netloc}/{parts[0]}/{parts[1]}"
        return f"{parsed.scheme}://{parsed.netloc}"

    if "=" in t:
        for key in ("Data Source=", "Server=", "Initial Catalog="):
            idx = lower.find(key.lower())
            if idx != -1:
                rest = t[idx + len(key) :]
                val = rest.split(";", 1)[0].strip()
                if val:
                    return f"{key[:-1]}={val}"

    return "(relative_or_other)"


@dataclass(frozen=True)
class LinkFinding:
    """Represents a single external link or data source discovered during scan."""

    file_path: str
    file_type: str
    part_path: str
    category: str
    target: str
    target_type: str
    detail: str = ""
    fixable_in_v1: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class FileScanError:
    """Records a non-fatal error encountered while inspecting a file."""

    file_path: str
    error: str

    def to_dict(self) -> dict[str, str]:
        return asdict(self)


@dataclass
class ScanResult:
    """Aggregated inventory report produced by scanning a file or directory tree."""

    root_path: str
    scanned_at_utc: str
    files_scanned: int = 0
    xlsx_count: int = 0
    xlsm_count: int = 0
    pbix_count: int = 0
    findings: list[LinkFinding] = field(default_factory=list)
    errors: list[FileScanError] = field(default_factory=list)

    @property
    def total_findings(self) -> int:
        return len(self.findings)

    @property
    def fixable_count(self) -> int:
        return sum(1 for f in self.findings if f.fixable_in_v1)

    @property
    def readonly_review_count(self) -> int:
        return sum(1 for f in self.findings if not f.fixable_in_v1)

    @property
    def unique_targets(self) -> list[str]:
        return sorted({f.target for f in self.findings})

    def top_roots(self, limit: int = 15) -> list[tuple[str, int]]:
        counts = Counter(extract_target_root(f.target) for f in self.findings)
        return counts.most_common(limit)

    def by_category(self) -> dict[str, int]:
        return dict(sorted(Counter(f.category for f in self.findings).items()))

    def by_file_type(self) -> dict[str, int]:
        return dict(sorted(Counter(f.file_type for f in self.findings).items()))

    def filter_by_prefix(self, prefix: str) -> "ScanResult":
        """Return a new ScanResult containing only findings matching prefix (case-insensitive)."""
        needle = prefix.strip().lower()
        filtered = [f for f in self.findings if needle in f.target.lower()]
        return ScanResult(
            root_path=self.root_path,
            scanned_at_utc=self.scanned_at_utc,
            files_scanned=self.files_scanned,
            xlsx_count=self.xlsx_count,
            xlsm_count=self.xlsm_count,
            pbix_count=self.pbix_count,
            findings=filtered,
            errors=list(self.errors),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "root_path": self.root_path,
            "scanned_at_utc": self.scanned_at_utc,
            "summary": {
                "files_scanned": self.files_scanned,
                "xlsx_count": self.xlsx_count,
                "xlsm_count": self.xlsm_count,
                "pbix_count": self.pbix_count,
                "total_findings": self.total_findings,
                "fixable_in_v1": self.fixable_count,
                "readonly_review": self.readonly_review_count,
                "unique_targets": len(self.unique_targets),
                "error_count": len(self.errors),
                "by_category": self.by_category(),
                "by_file_type": self.by_file_type(),
                "top_roots": [
                    {"root": root, "count": count} for root, count in self.top_roots()
                ],
            },
            "findings": [f.to_dict() for f in self.findings],
            "errors": [e.to_dict() for e in self.errors],
        }
