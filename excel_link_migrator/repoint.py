"""Safe bulk .xlsx/.xlsm repoint engine with dry-run diff, .bak backups, and round-trip checks."""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Sequence
from xml.dom import minidom
from xml.etree import ElementTree as ET

from .license import LicenseError, resolve_license
from .mapping import MappingRule, apply_rules_to_target, sort_rules
from .scanner import (
    _EXTERNAL_LINK_REL_TYPES,
    _HYPERLINK_REL_TYPE,
    _iter_target_files,
    _read_member_bounded,
)

SUPPORTED_REPOINT_EXTENSIONS = (".xlsx", ".xlsm", ".pbix")
_XML_DECL_RE = re.compile(rb"^\s*<\?xml[^?]*\?>")


@dataclass(frozen=True)
class RepointChange:
    """Single target rewrite planned or applied inside an Excel XML part."""

    file_path: str
    file_type: str
    part_path: str
    category: str
    detail: str
    old_target: str
    new_target: str
    rule_old: str
    rule_new: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class FileRepointSummary:
    """Per-file outcome during a dry-run or applied repoint run."""

    file_path: str
    file_type: str
    status: str  # dry_run | updated | unchanged | skipped_pbix | error
    changes_count: int = 0
    backup_path: str = ""
    error: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class RepointResult:
    """Aggregated result of a bulk dry-run or applied repoint execution."""

    root_path: str
    executed_at_utc: str
    dry_run: bool
    files_inspected: int = 0
    files_modified: int = 0
    pbix_skipped_count: int = 0
    changes: list[RepointChange] = field(default_factory=list)
    file_summaries: list[FileRepointSummary] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def total_changes(self) -> int:
        return len(self.changes)

    def to_dict(self) -> dict[str, Any]:
        return {
            "root_path": self.root_path,
            "executed_at_utc": self.executed_at_utc,
            "dry_run": self.dry_run,
            "summary": {
                "files_inspected": self.files_inspected,
                "files_modified": self.files_modified,
                "pbix_skipped_count": self.pbix_skipped_count,
                "total_changes": self.total_changes,
                "error_count": len(self.errors),
            },
            "file_summaries": [fs.to_dict() for fs in self.file_summaries],
            "changes": [c.to_dict() for c in self.changes],
            "errors": list(self.errors),
        }


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _local_name(node: Any) -> str:
    name = getattr(node, "localName", None) or getattr(node, "tagName", "")
    if ":" in name:
        return name.rsplit(":", 1)[1]
    return name


def _serialize_dom_preserving_decl(dom: minidom.Document, original_bytes: bytes) -> bytes:
    serialized = dom.toxml(encoding="utf-8")
    orig_decl_match = _XML_DECL_RE.match(original_bytes)
    new_decl_match = _XML_DECL_RE.match(serialized)
    if orig_decl_match and new_decl_match and b"standalone=" in orig_decl_match.group(0):
        # Preserve original standalone="yes" header with UTF-8 encoding
        decl = orig_decl_match.group(0)
        serialized = decl + serialized[new_decl_match.end() :]
    # Round-trip XML well-formedness assertion before accepting rewrite
    ET.fromstring(serialized)
    return serialized


def _get_element_text(elem: minidom.Element) -> str:
    parts: list[str] = []
    for child in elem.childNodes:
        if child.nodeType in (child.TEXT_NODE, child.CDATA_SECTION_NODE):
            parts.append(child.data)
    return "".join(parts)


def _set_element_text(dom: minidom.Document, elem: minidom.Element, new_text: str) -> None:
    while elem.firstChild is not None:
        elem.removeChild(elem.firstChild)
    elem.appendChild(dom.createTextNode(new_text))


def _rewrite_rels_member(
    xml_bytes: bytes,
    member: str,
    display_path: str,
    file_type: str,
    rules: Sequence[MappingRule],
) -> tuple[bytes | None, list[RepointChange]]:
    dom = minidom.parseString(xml_bytes)
    changes: list[RepointChange] = []
    is_external_link_part = member.startswith("xl/externalLinks/_rels/")
    is_pivot_part = member.startswith("xl/pivotCache/_rels/")

    for elem in dom.documentElement.childNodes:
        if elem.nodeType != elem.ELEMENT_NODE or _local_name(elem) != "Relationship":
            continue
        target = (elem.getAttribute("Target") or "").strip()
        if not target or target.startswith("#") or target.lower().startswith("mailto:"):
            continue
        rel_type = elem.getAttribute("Type") or ""
        target_mode = (elem.getAttribute("TargetMode") or "").strip().lower()
        rel_id = elem.getAttribute("Id") or ""
        if target_mode != "external" and not is_external_link_part:
            continue

        if is_external_link_part:
            category = "external_link"
        elif is_pivot_part:
            category = "pivot_cache_link"
        elif rel_type in _EXTERNAL_LINK_REL_TYPES:
            category = "external_link"
        elif rel_type == _HYPERLINK_REL_TYPE:
            category = "hyperlink"
        else:
            category = "external_relationship"

        new_target, rule = apply_rules_to_target(target, rules, mode="path")
        if rule is not None and new_target != target:
            elem.setAttribute("Target", new_target)
            changes.append(
                RepointChange(
                    file_path=display_path,
                    file_type=file_type,
                    part_path=member,
                    category=category,
                    detail=f"rId={rel_id}",
                    old_target=target,
                    new_target=new_target,
                    rule_old=rule.old_prefix,
                    rule_new=rule.new_prefix,
                )
            )

    if not changes:
        return None, []
    return _serialize_dom_preserving_decl(dom, xml_bytes), changes


def _rewrite_connections_member(
    xml_bytes: bytes,
    member: str,
    display_path: str,
    file_type: str,
    rules: Sequence[MappingRule],
) -> tuple[bytes | None, list[RepointChange]]:
    dom = minidom.parseString(xml_bytes)
    changes: list[RepointChange] = []

    for conn in dom.documentElement.childNodes:
        if conn.nodeType != conn.ELEMENT_NODE or _local_name(conn) != "connection":
            continue
        conn_id = conn.getAttribute("id") or ""
        conn_name = conn.getAttribute("name") or ""
        odc_file = (conn.getAttribute("odcFile") or "").strip()
        if odc_file:
            new_val, rule = apply_rules_to_target(odc_file, rules, mode="path")
            if rule is not None and new_val != odc_file:
                conn.setAttribute("odcFile", new_val)
                changes.append(
                    RepointChange(
                        file_path=display_path,
                        file_type=file_type,
                        part_path=member,
                        category="connection",
                        detail=f"connection id={conn_id} name={conn_name} attr=odcFile",
                        old_target=odc_file,
                        new_target=new_val,
                        rule_old=rule.old_prefix,
                        rule_new=rule.new_prefix,
                    )
                )

        for child in conn.childNodes:
            if child.nodeType != child.ELEMENT_NODE:
                continue
            cname = _local_name(child)
            attr_mode: tuple[str, str] | None = None
            if cname == "dbPr":
                attr_mode = ("connection", "connection_string")
            elif cname == "webPr":
                attr_mode = ("url", "path")
            elif cname == "textPr":
                attr_mode = ("sourceFile", "path")
            if attr_mode is None:
                continue
            attr_name, mode = attr_mode
            val = (child.getAttribute(attr_name) or "").strip()
            if not val:
                continue
            new_val, rule = apply_rules_to_target(val, rules, mode=mode)
            if rule is not None and new_val != val:
                child.setAttribute(attr_name, new_val)
                changes.append(
                    RepointChange(
                        file_path=display_path,
                        file_type=file_type,
                        part_path=member,
                        category="connection",
                        detail=f"connection id={conn_id} name={conn_name} element={cname}",
                        old_target=val,
                        new_target=new_val,
                        rule_old=rule.old_prefix,
                        rule_new=rule.new_prefix,
                    )
                )

    if not changes:
        return None, []
    return _serialize_dom_preserving_decl(dom, xml_bytes), changes


def _rewrite_query_table_member(
    xml_bytes: bytes,
    member: str,
    display_path: str,
    file_type: str,
    rules: Sequence[MappingRule],
) -> tuple[bytes | None, list[RepointChange]]:
    dom = minidom.parseString(xml_bytes)
    changes: list[RepointChange] = []
    root = dom.documentElement
    qt_name = root.getAttribute("name") or ""
    conn_id = root.getAttribute("connectionId") or ""

    elements = [root] + [n for n in root.getElementsByTagName("*")]
    for elem in elements:
        for attr_name, mode in (("url", "path"), ("sourceFile", "path"), ("connection", "connection_string")):
            val = (elem.getAttribute(attr_name) or "").strip()
            if not val:
                continue
            new_val, rule = apply_rules_to_target(val, rules, mode=mode)
            if rule is not None and new_val != val:
                elem.setAttribute(attr_name, new_val)
                changes.append(
                    RepointChange(
                        file_path=display_path,
                        file_type=file_type,
                        part_path=member,
                        category="query_table",
                        detail=f"queryTable={qt_name} connectionId={conn_id} attr={attr_name}",
                        old_target=val,
                        new_target=new_val,
                        rule_old=rule.old_prefix,
                        rule_new=rule.new_prefix,
                    )
                )

    if not changes:
        return None, []
    return _serialize_dom_preserving_decl(dom, xml_bytes), changes


def _rewrite_workbook_or_sheet_member(
    xml_bytes: bytes,
    member: str,
    display_path: str,
    file_type: str,
    rules: Sequence[MappingRule],
) -> tuple[bytes | None, list[RepointChange]]:
    dom = minidom.parseString(xml_bytes)
    changes: list[RepointChange] = []
    root = dom.documentElement

    if member.lower() == "xl/workbook.xml":
        for elem in root.getElementsByTagName("*"):
            if _local_name(elem) != "definedName":
                continue
            text = _get_element_text(elem)
            if not text:
                continue
            new_text, rule = apply_rules_to_target(text, rules, mode="formula")
            if rule is not None and new_text != text:
                _set_element_text(dom, elem, new_text)
                name = elem.getAttribute("name") or ""
                changes.append(
                    RepointChange(
                        file_path=display_path,
                        file_type=file_type,
                        part_path=member,
                        category="defined_name_ref",
                        detail=f"definedName={name}",
                        old_target=text,
                        new_target=new_text,
                        rule_old=rule.old_prefix,
                        rule_new=rule.new_prefix,
                    )
                )
    else:
        for cell in root.getElementsByTagName("*"):
            if _local_name(cell) != "c":
                continue
            cell_ref = cell.getAttribute("r") or ""
            for child in cell.childNodes:
                if child.nodeType != child.ELEMENT_NODE or _local_name(child) != "f":
                    continue
                text = _get_element_text(child)
                if not text:
                    continue
                new_text, rule = apply_rules_to_target(text, rules, mode="formula")
                if rule is not None and new_text != text:
                    _set_element_text(dom, child, new_text)
                    changes.append(
                        RepointChange(
                            file_path=display_path,
                            file_type=file_type,
                            part_path=member,
                            category="formula_external_ref",
                            detail=f"cell={cell_ref}",
                            old_target=text,
                            new_target=new_text,
                            rule_old=rule.old_prefix,
                            rule_new=rule.new_prefix,
                        )
                    )

    if not changes:
        return None, []
    return _serialize_dom_preserving_decl(dom, xml_bytes), changes


def _plan_workbook_rewrites(
    path: Path,
    display_path: str,
    rules: Sequence[MappingRule],
    include_formulas: bool,
) -> tuple[dict[str, bytes], list[RepointChange]]:
    file_type = path.suffix.lower().lstrip(".")
    updated_members: dict[str, bytes] = {}
    all_changes: list[RepointChange] = []

    with zipfile.ZipFile(path, "r") as zf:
        for member in sorted(zf.namelist()):
            lower = member.lower()
            new_bytes: bytes | None = None
            changes: list[RepointChange] = []

            if lower.endswith(".rels") and (
                lower.startswith("xl/externallinks/_rels/")
                or lower.startswith("xl/worksheets/_rels/")
                or lower.startswith("xl/drawings/_rels/")
                or lower.startswith("xl/pivotcache/_rels/")
                or lower == "xl/_rels/workbook.xml.rels"
            ):
                raw = _read_member_bounded(zf, member)
                new_bytes, changes = _rewrite_rels_member(raw, member, display_path, file_type, rules)
            elif lower == "xl/connections.xml":
                raw = _read_member_bounded(zf, member)
                new_bytes, changes = _rewrite_connections_member(raw, member, display_path, file_type, rules)
            elif lower.startswith("xl/querytables/") and lower.endswith(".xml"):
                raw = _read_member_bounded(zf, member)
                new_bytes, changes = _rewrite_query_table_member(raw, member, display_path, file_type, rules)
            elif include_formulas and (
                lower == "xl/workbook.xml"
                or (lower.startswith("xl/worksheets/") and lower.endswith(".xml"))
            ):
                raw = _read_member_bounded(zf, member)
                new_bytes, changes = _rewrite_workbook_or_sheet_member(
                    raw, member, display_path, file_type, rules
                )

            if new_bytes is not None and changes:
                updated_members[member] = new_bytes
                all_changes.extend(changes)

    return updated_members, all_changes


def _create_verified_backup(
    source_path: Path,
    display_path: str,
    backup_dir: Path | None,
    stamp: str,
) -> Path:
    if backup_dir is not None:
        dest_base = backup_dir / f"{display_path}.{stamp}.bak"
    else:
        dest_base = source_path.with_name(f"{source_path.name}.{stamp}.bak")

    dest = dest_base
    counter = 1
    while dest.exists():
        dest = dest_base.with_name(f"{dest_base.stem}.{counter}.bak")
        counter += 1

    dest.parent.mkdir(parents=True, exist_ok=True)
    orig_hash = _sha256_file(source_path)
    shutil.copy2(source_path, dest)
    if _sha256_file(dest) != orig_hash:
        raise OSError(f"Backup verification failed for {source_path} -> {dest}")
    return dest


def _apply_workbook_rewrites_atomic(
    source_path: Path,
    updated_members: dict[str, bytes],
    backup_path: Path,
) -> None:
    if not backup_path.is_file():
        raise OSError(f"Refusing to modify {source_path}: missing verified backup {backup_path}")

    fd, tmp_name = tempfile.mkstemp(dir=source_path.parent, prefix=".elm_tmp_", suffix=source_path.suffix)
    os.close(fd)
    tmp_path = Path(tmp_name)

    try:
        with zipfile.ZipFile(source_path, "r") as zin, zipfile.ZipFile(tmp_path, "w") as zout:
            for info in zin.infolist():
                data = updated_members.get(info.filename)
                if data is None:
                    data = zin.read(info.filename)
                new_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                zout.writestr(new_info, data)

        with zipfile.ZipFile(tmp_path, "r") as zverify:
            corrupt_member = zverify.testzip()
            if corrupt_member is not None:
                raise zipfile.BadZipFile(f"Post-write ZIP CRC check failed on member '{corrupt_member}'")

        os.replace(tmp_path, source_path)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
        raise


def repoint_path(
    root: Path | str,
    rules: Sequence[MappingRule],
    *,
    dry_run: bool = True,
    include_formulas: bool = True,
    backup_dir: Path | str | None = None,
    license_key: str | None = None,
    license_config_path: Path | None = None,
) -> RepointResult:
    """Preview (dry-run) or safely apply bulk .xlsx/.xlsm target repointing.

    Strictly skips .pbix writes in v1. Requires a valid Pro license when dry_run=False.
    """
    if not rules:
        raise ValueError("At least one MappingRule is required")

    ordered_rules = sort_rules(rules)
    if not dry_run:
        status = resolve_license(explicit_key=license_key, config_path=license_config_path)
        if not status.valid:
            raise LicenseError(status.reason)

    root_path = Path(root).resolve()
    if not root_path.exists():
        raise FileNotFoundError(f"Repoint target does not exist: {root_path}")

    resolved_backup_dir = Path(backup_dir).resolve() if backup_dir else None
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    result = RepointResult(
        root_path=str(root_path),
        executed_at_utc=datetime.now(timezone.utc).isoformat(),
        dry_run=dry_run,
    )

    for fpath in _iter_target_files(root_path, SUPPORTED_REPOINT_EXTENSIONS):
        display_path = fpath.relative_to(root_path).as_posix() if root_path.is_dir() else fpath.name
        ext = fpath.suffix.lower()
        file_type = ext.lstrip(".")
        result.files_inspected += 1

        if ext == ".pbix":
            result.pbix_skipped_count += 1
            result.file_summaries.append(
                FileRepointSummary(
                    file_path=display_path,
                    file_type="pbix",
                    status="skipped_pbix",
                    changes_count=0,
                )
            )
            continue

        try:
            updated_members, file_changes = _plan_workbook_rewrites(
                fpath,
                display_path,
                ordered_rules,
                include_formulas=include_formulas,
            )
            if not file_changes:
                result.file_summaries.append(
                    FileRepointSummary(
                        file_path=display_path,
                        file_type=file_type,
                        status="unchanged",
                        changes_count=0,
                    )
                )
                continue

            if dry_run:
                result.changes.extend(file_changes)
                result.file_summaries.append(
                    FileRepointSummary(
                        file_path=display_path,
                        file_type=file_type,
                        status="dry_run",
                        changes_count=len(file_changes),
                    )
                )
                continue

            bak_path = _create_verified_backup(fpath, display_path, resolved_backup_dir, stamp)
            _apply_workbook_rewrites_atomic(fpath, updated_members, bak_path)
            result.files_modified += 1
            result.changes.extend(file_changes)
            result.file_summaries.append(
                FileRepointSummary(
                    file_path=display_path,
                    file_type=file_type,
                    status="updated",
                    changes_count=len(file_changes),
                    backup_path=str(bak_path),
                )
            )
        except Exception as exc:
            err_msg = f"{display_path}: {exc}"
            result.errors.append(err_msg)
            result.file_summaries.append(
                FileRepointSummary(
                    file_path=display_path,
                    file_type=file_type,
                    status="error",
                    changes_count=0,
                    error=str(exc),
                )
            )

    return result
