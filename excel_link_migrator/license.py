"""Offline Pro license key verification and local activation storage."""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

LICENSE_ENV_VAR = "ELM_LICENSE_KEY"
_KEY_PREFIX = "ELM1"
# Deterministic domain tag for offline key verification (zero-server Stage 1 CLI)
_DOMAIN_SALT = b"excel-link-migrator-pro-v1-offline-key"
_KEY_RE = re.compile(r"^ELM1-([A-Z0-9]{2,12})-([A-Z0-9]{4,12})-([A-F0-9]{12})$")


class LicenseError(PermissionError):
    """Raised when a Pro-gated action (--apply) lacks a valid license key."""


@dataclass(frozen=True)
class LicenseStatus:
    """Result of checking a Pro license key."""

    valid: bool
    key_masked: str = ""
    holder: str = ""
    serial: str = ""
    tier: str = "free"
    source: str = "none"
    reason: str = ""


def default_license_path() -> Path:
    """Return the default per-user path for storing an activated Pro license."""
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "excel-link-migrator" / "license.json"
    return Path.home() / ".config" / "excel-link-migrator" / "license.json"


def _compute_sig(holder_tag: str, serial: str) -> str:
    msg = f"{_KEY_PREFIX}:{holder_tag}:{serial}".encode("utf-8")
    digest = hmac.new(_DOMAIN_SALT, msg, hashlib.sha256).hexdigest().upper()
    return digest[:12]


def generate_license_key(holder_tag: str, serial: str) -> str:
    """Generate a valid offline Pro license key for a holder tag and serial."""
    tag = re.sub(r"[^A-Za-z0-9]", "", holder_tag).upper()[:12]
    ser = re.sub(r"[^A-Za-z0-9]", "", serial).upper()[:12]
    if len(tag) < 2:
        raise ValueError("holder_tag must contain at least 2 alphanumeric characters")
    if len(ser) < 4:
        raise ValueError("serial must contain at least 4 alphanumeric characters")
    sig = _compute_sig(tag, ser)
    return f"{_KEY_PREFIX}-{tag}-{ser}-{sig}"


def _mask_key(key: str) -> str:
    parts = key.strip().split("-")
    if len(parts) == 4:
        return f"{parts[0]}-{parts[1]}-****-{parts[3][:4]}********"
    return "****"


def verify_license_key(key: str, source: str = "inline") -> LicenseStatus:
    """Verify an offline Pro license key without making network requests."""
    cleaned = key.strip().upper()
    if not cleaned:
        return LicenseStatus(
            valid=False,
            source=source,
            reason="No Pro license key provided.",
        )

    match = _KEY_RE.match(cleaned)
    if not match:
        return LicenseStatus(
            valid=False,
            key_masked=_mask_key(cleaned),
            source=source,
            reason="Malformed license key format (expected ELM1-<TAG>-<SERIAL>-<SIG>).",
        )

    tag, serial, provided_sig = match.groups()
    expected_sig = _compute_sig(tag, serial)
    if not hmac.compare_digest(provided_sig, expected_sig):
        return LicenseStatus(
            valid=False,
            key_masked=_mask_key(cleaned),
            holder=tag,
            serial=serial,
            source=source,
            reason="License key checksum mismatch.",
        )

    return LicenseStatus(
        valid=True,
        key_masked=_mask_key(cleaned),
        holder=tag,
        serial=serial,
        tier="pro",
        source=source,
        reason="Valid Pro license key.",
    )


def save_license(key: str, config_path: Path | None = None) -> LicenseStatus:
    """Validate and persist a Pro license key to the local activation file."""
    status = verify_license_key(key, source="activation")
    if not status.valid:
        raise LicenseError(status.reason)

    target = config_path or default_license_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "schema_version": 1,
        "key": key.strip().upper(),
        "holder": status.holder,
        "serial": status.serial,
        "tier": "pro",
        "activated_at_utc": datetime.now(timezone.utc).isoformat(),
    }
    target.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return LicenseStatus(
        valid=True,
        key_masked=status.key_masked,
        holder=status.holder,
        serial=status.serial,
        tier="pro",
        source=str(target),
        reason="Pro license activated.",
    )


def resolve_license(
    explicit_key: str | None = None,
    config_path: Path | None = None,
) -> LicenseStatus:
    """Resolve Pro license status from explicit key, env var, or saved activation file."""
    if explicit_key and explicit_key.strip():
        return verify_license_key(explicit_key, source="cli")

    env_key = os.environ.get(LICENSE_ENV_VAR, "").strip()
    if env_key:
        return verify_license_key(env_key, source=f"env:{LICENSE_ENV_VAR}")

    lic_path = config_path or default_license_path()
    if lic_path.is_file():
        try:
            data = json.loads(lic_path.read_text(encoding="utf-8"))
            file_key = str(data.get("key") or "").strip()
            return verify_license_key(file_key, source=f"file:{lic_path}")
        except (OSError, json.JSONDecodeError) as exc:
            return LicenseStatus(
                valid=False,
                source=f"file:{lic_path}",
                reason=f"Could not read license file: {exc}",
            )

    return LicenseStatus(
        valid=False,
        source="none",
        reason=(
            "Pro license required to apply workbook changes. "
            f"Pass --license-key, set {LICENSE_ENV_VAR}, or run 'activate --key ...'."
        ),
    )
