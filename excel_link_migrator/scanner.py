"""Read-only inventory scanner for Excel (.xlsx/.xlsm) and Power BI (.pbix) files."""

from __future__ import annotations

import io
import json
import os
import re
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

from .models import FileScanError, LinkFinding, ScanResult, classify_target

MAX_ZIP_MEMBER_BYTES = 32 * 1024 * 1024
SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".pbix")

_EXTERNAL_LINK_REL_TYPES = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate",
}
_HYPERLINK_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"

# Match UNC paths, Windows drive paths, file://, http(s):// inside formulas or M scripts
_FORMULA_PATH_RE = re.compile(
    r"""(?ix)
    (?:
        file://[^\s'"\]<>]+
        | https?://[^\s'"\]<>)]+
        | \\\\[^\\/\s'"\]]+\\[^\\/\s'"\]]+(?:\\[^\s'"\]]+)*
        | [A-Za-z]:\\(?:[^\\/:*?"<>|\r\n'"\]]+\\)*[^\\/:*?"<>|\r\n'"\]]*
    )
    """
)

# Power Query M connector calls (used in Excel customXml / PBIX DataMashup / DataModelSchema)
_PQ_CALL_RE = re.compile(
    r"""(?isx)\b(
        File\.Contents | Folder\.Files | Folder\.Contents |
        SharePoint\.Files | SharePoint\.Contents | SharePoint\.Tables |
        Web\.Contents | OData\.Feed |
        Sql\.Database | Sql\.Databases |
        Oracle\.Database | PostgreSQL\.Database | MySQL\.Database |
        Snowflake\.Databases | AzureStorage\.Blobs | DataLake\.Contents |
        Excel\.Workbook | Csv\.Document
    )\s*\(([^()]{1,600})\)"""
)
_QUOTED_ARG_RE = re.compile(r'"([^"\\]*(?:\\.[^"\\]*)*)"')


def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _read_member_bounded(zf: zipfile.ZipFile, name: str, max_bytes: int = MAX_ZIP_MEMBER_BYTES) -> bytes:
    info = zf.getinfo(name)
    if info.file_size > max_bytes:
        raise ValueError(f"ZIP member '{name}' exceeds safety limit ({info.file_size} > {max_bytes} bytes)")
    with zf.open(info, "r") as fh:
        data = fh.read(max_bytes + 1)
    if len(data) > max_bytes:
        raise ValueError(f"ZIP member '{name}' decompressed size exceeded {max_bytes} bytes")
    return data


def _decode_pbix_text(raw: bytes) -> str:
    """Decode PBIX metadata bytes (handles UTF-8, UTF-16LE with/without BOM, and fallback)."""
    if not raw:
        return ""
    if raw.startswith(b"\xff\xfe"):
        return raw.decode("utf-16-le", errors="replace").lstrip("\ufeff")
    if raw.startswith(b"\xfe\xff"):
        return raw.decode("utf-16-be", errors="replace").lstrip("\ufeff")
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw[3:].decode("utf-8", errors="replace")
    # Heuristic for BOM-less UTF-16LE (very common in DataModelSchema / Connections)
    sample = raw[:200]
    null_even = sum(1 for i in range(0, len(sample), 2) if sample[i] == 0)
    null_odd = sum(1 for i in range(1, len(sample), 2) if sample[i] == 0)
    if len(sample) >= 4 and null_odd > len(sample) // 6 and null_even == 0:
        return raw.decode("utf-16-le", errors="replace")
    return raw.decode("utf-8", errors="replace")


def _extract_pq_findings(
    text: str,
    file_path: str,
    file_type: str,
    part_path: str,
    category: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    seen: set[tuple[str, str]] = set()
    for match in _PQ_CALL_RE.finditer(text):
        connector = match.group(1)
        args_raw = match.group(2)
        quoted = [q.replace('""', '"').strip() for q in _QUOTED_ARG_RE.findall(args_raw)]
        if not quoted:
            continue
        if connector.lower() in {"sql.database", "sql.databases", "oracle.database", "postgresql.database", "mysql.database", "snowflake.databases"} and len(quoted) >= 2:
            target = f"Server={quoted[0]};Database={quoted[1]}"
            t_type = "connection_string"
        else:
            target = quoted[0]
            t_type = classify_target(target)
        key = (connector, target)
        if key in seen or not target:
            continue
        seen.add(key)
        findings.append(
            LinkFinding(
                file_path=file_path,
                file_type=file_type,
                part_path=part_path,
                category=category,
                target=target,
                target_type=t_type,
                detail=f"connector={connector}",
                fixable_in_v1=False,
            )
        )
    return findings


def _scan_xlsx_rels(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    xml_bytes = _read_member_bounded(zf, member)
    root = ET.fromstring(xml_bytes)
    for rel in root:
        if _local_name(rel.tag) != "Relationship":
            continue
        target = (rel.attrib.get("Target") or "").strip()
        if not target:
            continue
        rel_type = rel.attrib.get("Type", "")
        target_mode = (rel.attrib.get("TargetMode") or "").strip().lower()
        rel_id = rel.attrib.get("Id", "")

        is_external_link_part = member.startswith("xl/externalLinks/_rels/")
        is_pivot_part = member.startswith("xl/pivotCache/_rels/")
        is_hyperlink = rel_type == _HYPERLINK_REL_TYPE

        if target_mode != "external" and not is_external_link_part:
            continue
        if target.startswith("#"):
            # Internal workbook bookmark hyperlink
            continue

        if is_external_link_part:
            category = "external_link"
            fixable = True
        elif is_pivot_part:
            category = "pivot_cache_link"
            fixable = True
        elif rel_type in _EXTERNAL_LINK_REL_TYPES:
            category = "external_link"
            fixable = True
        elif is_hyperlink:
            category = "hyperlink"
            fixable = not target.lower().startswith("mailto:")
        else:
            category = "external_relationship"
            fixable = True

        findings.append(
            LinkFinding(
                file_path=file_path,
                file_type=file_type,
                part_path=member,
                category=category,
                target=target,
                target_type=classify_target(target),
                detail=f"rId={rel_id}",
                fixable_in_v1=fixable,
            )
        )
    return findings


def _scan_xlsx_external_link_xml(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    xml_bytes = _read_member_bounded(zf, member)
    root = ET.fromstring(xml_bytes)
    for elem in root.iter():
        lname = _local_name(elem.tag)
        if lname == "ddeLink":
            service = (elem.attrib.get("ddeService") or "").strip()
            topic = (elem.attrib.get("ddeTopic") or "").strip()
            if service or topic:
                target = f"dde://{service}/{topic}".rstrip("/")
                findings.append(
                    LinkFinding(
                        file_path=file_path,
                        file_type=file_type,
                        part_path=member,
                        category="dde_link",
                        target=target,
                        target_type="dde_service",
                        detail=f"service={service} topic={topic}",
                        fixable_in_v1=False,
                    )
                )
    return findings


def _scan_xlsx_connections(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    xml_bytes = _read_member_bounded(zf, member)
    root = ET.fromstring(xml_bytes)
    for conn in root:
        if _local_name(conn.tag) != "connection":
            continue
        conn_id = conn.attrib.get("id", "")
        conn_name = conn.attrib.get("name", "")
        odc_file = (conn.attrib.get("odcFile") or "").strip()
        if odc_file:
            findings.append(
                LinkFinding(
                    file_path=file_path,
                    file_type=file_type,
                    part_path=member,
                    category="connection",
                    target=odc_file,
                    target_type=classify_target(odc_file),
                    detail=f"connection id={conn_id} name={conn_name} attr=odcFile",
                    fixable_in_v1=True,
                )
            )
        for child in conn:
            cname = _local_name(child.tag)
            if cname == "dbPr":
                conn_str = (child.attrib.get("connection") or "").strip()
                if conn_str:
                    findings.append(
                        LinkFinding(
                            file_path=file_path,
                            file_type=file_type,
                            part_path=member,
                            category="connection",
                            target=conn_str,
                            target_type="connection_string",
                            detail=f"connection id={conn_id} name={conn_name} element=dbPr",
                            fixable_in_v1=True,
                        )
                    )
            elif cname == "webPr":
                url = (child.attrib.get("url") or "").strip()
                if url:
                    findings.append(
                        LinkFinding(
                            file_path=file_path,
                            file_type=file_type,
                            part_path=member,
                            category="connection",
                            target=url,
                            target_type=classify_target(url),
                            detail=f"connection id={conn_id} name={conn_name} element=webPr",
                            fixable_in_v1=True,
                        )
                    )
            elif cname == "textPr":
                src = (child.attrib.get("sourceFile") or "").strip()
                if src:
                    findings.append(
                        LinkFinding(
                            file_path=file_path,
                            file_type=file_type,
                            part_path=member,
                            category="connection",
                            target=src,
                            target_type=classify_target(src),
                            detail=f"connection id={conn_id} name={conn_name} element=textPr",
                            fixable_in_v1=True,
                        )
                    )
    return findings


def _scan_xlsx_query_table(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    xml_bytes = _read_member_bounded(zf, member)
    root = ET.fromstring(xml_bytes)
    qt_name = root.attrib.get("name", "")
    conn_id = root.attrib.get("connectionId", "")
    for elem in root.iter():
        for attr in ("url", "sourceFile", "connection"):
            val = (elem.attrib.get(attr) or "").strip()
            if val:
                findings.append(
                    LinkFinding(
                        file_path=file_path,
                        file_type=file_type,
                        part_path=member,
                        category="query_table",
                        target=val,
                        target_type=classify_target(val),
                        detail=f"queryTable={qt_name} connectionId={conn_id} attr={attr}",
                        fixable_in_v1=True,
                    )
                )
    return findings


def _scan_xlsx_workbook_and_sheets(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    xml_bytes = _read_member_bounded(zf, member)
    root = ET.fromstring(xml_bytes)

    if member == "xl/workbook.xml":
        for elem in root.iter():
            if _local_name(elem.tag) == "definedName" and elem.text:
                name = elem.attrib.get("name", "")
                for m in _FORMULA_PATH_RE.finditer(elem.text):
                    target = m.group(0).strip()
                    findings.append(
                        LinkFinding(
                            file_path=file_path,
                            file_type=file_type,
                            part_path=member,
                            category="defined_name_ref",
                            target=target,
                            target_type=classify_target(target),
                            detail=f"definedName={name}",
                            fixable_in_v1=True,
                        )
                    )
        return findings

    # Worksheet formulas (<c r="A1"><f>...</f></c>)
    for cell in root.iter():
        if _local_name(cell.tag) != "c":
            continue
        cell_ref = cell.attrib.get("r", "")
        for child in cell:
            if _local_name(child.tag) == "f" and child.text:
                for m in _FORMULA_PATH_RE.finditer(child.text):
                    target = m.group(0).strip()
                    findings.append(
                        LinkFinding(
                            file_path=file_path,
                            file_type=file_type,
                            part_path=member,
                            category="formula_external_ref",
                            target=target,
                            target_type=classify_target(target),
                            detail=f"cell={cell_ref}",
                            fixable_in_v1=True,
                        )
                    )
    return findings


def _scan_xlsx_or_xlsm(path: Path, display_path: str, include_formulas: bool) -> list[LinkFinding]:
    file_type = path.suffix.lower().lstrip(".")
    findings: list[LinkFinding] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = sorted(zf.namelist())
        for member in names:
            lower = member.lower()
            if lower.endswith(".rels") and (
                lower.startswith("xl/externalLinks/_rels/".lower())
                or lower.startswith("xl/worksheets/_rels/")
                or lower.startswith("xl/drawings/_rels/")
                or lower.startswith("xl/pivotcache/_rels/")
                or lower == "xl/_rels/workbook.xml.rels"
            ):
                findings.extend(_scan_xlsx_rels(zf, member, display_path, file_type))
            elif lower.startswith("xl/externallinks/") and lower.endswith(".xml"):
                findings.extend(_scan_xlsx_external_link_xml(zf, member, display_path, file_type))
            elif lower == "xl/connections.xml":
                findings.extend(_scan_xlsx_connections(zf, member, display_path, file_type))
            elif lower.startswith("xl/querytables/") and lower.endswith(".xml"):
                findings.extend(_scan_xlsx_query_table(zf, member, display_path, file_type))
            elif include_formulas and (
                lower == "xl/workbook.xml"
                or (lower.startswith("xl/worksheets/") and lower.endswith(".xml"))
            ):
                findings.extend(_scan_xlsx_workbook_and_sheets(zf, member, display_path, file_type))
            elif lower.startswith("customxml/") and lower.endswith(".xml"):
                text = _decode_pbix_text(_read_member_bounded(zf, member))
                findings.extend(
                    _extract_pq_findings(text, display_path, file_type, member, "power_query_m")
                )
    return findings


def _scan_pbix_connections_json(raw_text: str, display_path: str, member: str) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError:
        for m in _FORMULA_PATH_RE.finditer(raw_text):
            target = m.group(0).strip()
            findings.append(
                LinkFinding(
                    file_path=display_path,
                    file_type="pbix",
                    part_path=member,
                    category="pbix_connection",
                    target=target,
                    target_type=classify_target(target),
                    detail="raw_text_match",
                    fixable_in_v1=False,
                )
            )
        return findings

    for idx, conn in enumerate(payload.get("Connections", []) or []):
        if not isinstance(conn, dict):
            continue
        conn_str = str(conn.get("ConnectionString") or "").strip()
        if conn_str:
            findings.append(
                LinkFinding(
                    file_path=display_path,
                    file_type="pbix",
                    part_path=member,
                    category="pbix_connection",
                    target=conn_str,
                    target_type=classify_target(conn_str),
                    detail=f"Connections[{idx}]",
                    fixable_in_v1=False,
                )
            )
    for idx, art in enumerate(payload.get("RemoteArtifacts", []) or []):
        if not isinstance(art, dict):
            continue
        ds_id = str(art.get("DatasetId") or "").strip()
        if ds_id:
            findings.append(
                LinkFinding(
                    file_path=display_path,
                    file_type="pbix",
                    part_path=member,
                    category="pbix_connection",
                    target=f"pbi://dataset/{ds_id}",
                    target_type="other",
                    detail=f"RemoteArtifacts[{idx}]",
                    fixable_in_v1=False,
                )
            )
    return findings


def _scan_pbix_data_model_schema(raw_text: str, display_path: str, member: str) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError:
        findings.extend(_extract_pq_findings(raw_text, display_path, "pbix", member, "pbix_model_schema"))
        return findings

    model = payload.get("model", {}) if isinstance(payload, dict) else {}
    for ds in model.get("dataSources", []) or []:
        if not isinstance(ds, dict):
            continue
        name = str(ds.get("name") or "")
        conn_str = str(ds.get("connectionString") or "").strip()
        if conn_str:
            findings.append(
                LinkFinding(
                    file_path=display_path,
                    file_type="pbix",
                    part_path=member,
                    category="pbix_model_schema",
                    target=conn_str,
                    target_type=classify_target(conn_str),
                    detail=f"dataSource={name}",
                    fixable_in_v1=False,
                )
            )

    for table in model.get("tables", []) or []:
        if not isinstance(table, dict):
            continue
        tname = str(table.get("name") or "")
        for part in table.get("partitions", []) or []:
            if not isinstance(part, dict):
                continue
            src = part.get("source") or {}
            expr = src.get("expression")
            if isinstance(expr, list):
                expr_text = "\n".join(str(line) for line in expr)
            elif isinstance(expr, str):
                expr_text = expr
            else:
                expr_text = ""
            if expr_text:
                sub = _extract_pq_findings(
                    expr_text,
                    display_path,
                    "pbix",
                    f"{member}:table[{tname}]",
                    "pbix_model_schema",
                )
                findings.extend(sub)
    return findings


def _scan_pbix_data_mashup(raw_bytes: bytes, display_path: str, member: str) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    # MS-QDEFF embeds a standard ZIP archive starting with PK\x03\x04 containing Formulas/Section1.m
    pk_idx = raw_bytes.find(b"PK\x03\x04")
    if pk_idx != -1:
        try:
            with zipfile.ZipFile(io.BytesIO(raw_bytes[pk_idx:]), "r") as inner_zf:
                for inner_name in sorted(inner_zf.namelist()):
                    if inner_name.lower().endswith(".m") or inner_name.lower().endswith(".xml"):
                        inner_text = _decode_pbix_text(_read_member_bounded(inner_zf, inner_name))
                        findings.extend(
                            _extract_pq_findings(
                                inner_text,
                                display_path,
                                "pbix",
                                f"{member}:{inner_name}",
                                "power_query_m",
                            )
                        )
            if findings:
                return findings
        except zipfile.BadZipFile:
            pass

    # Fallback: scan decoded text representation for Power Query calls
    decoded = _decode_pbix_text(raw_bytes)
    findings.extend(_extract_pq_findings(decoded, display_path, "pbix", member, "power_query_m"))
    return findings


def _scan_pbix(path: Path, display_path: str) -> list[LinkFinding]:
    """Strictly read-only scan of Power BI .pbix ZIP metadata parts."""
    findings: list[LinkFinding] = []
    with zipfile.ZipFile(path, "r") as zf:
        for member in sorted(zf.namelist()):
            lower = member.lower()
            if lower == "connections":
                raw_text = _decode_pbix_text(_read_member_bounded(zf, member))
                findings.extend(_scan_pbix_connections_json(raw_text, display_path, member))
            elif lower == "datamodelschema":
                raw_text = _decode_pbix_text(_read_member_bounded(zf, member))
                findings.extend(_scan_pbix_data_model_schema(raw_text, display_path, member))
            elif lower == "datamashup":
                raw_bytes = _read_member_bounded(zf, member)
                findings.extend(_scan_pbix_data_mashup(raw_bytes, display_path, member))
    return findings


def _iter_target_files(root: Path, extensions: tuple[str, ...]) -> Iterable[Path]:
    if root.is_file():
        if root.suffix.lower() in extensions and not root.name.startswith("~$"):
            yield root
        return

    found: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))
        for fname in sorted(filenames):
            if fname.startswith("~$") or fname.endswith(".bak"):
                continue
            fpath = Path(dirpath) / fname
            if fpath.suffix.lower() in extensions:
                found.append(fpath)
    found.sort()
    yield from found


def _dedupe_findings(findings: list[LinkFinding]) -> list[LinkFinding]:
    seen: set[tuple[str, str, str, str, str]] = set()
    unique: list[LinkFinding] = []
    for f in findings:
        key = (f.file_path, f.part_path, f.category, f.target, f.detail)
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def scan_path(
    root: Path | str,
    extensions: tuple[str, ...] = SUPPORTED_EXTENSIONS,
    include_formulas: bool = True,
) -> ScanResult:
    """Walk a file or folder tree and return a complete read-only ScanResult."""
    root_path = Path(root).resolve()
    if not root_path.exists():
        raise FileNotFoundError(f"Scan target does not exist: {root_path}")

    norm_exts = tuple(e.lower() if e.startswith(".") else f".{e.lower()}" for e in extensions)
    result = ScanResult(
        root_path=str(root_path),
        scanned_at_utc=datetime.now(timezone.utc).isoformat(),
    )

    for fpath in _iter_target_files(root_path, norm_exts):
        if root_path.is_dir():
            display_path = fpath.relative_to(root_path).as_posix()
        else:
            display_path = fpath.name

        ext = fpath.suffix.lower()
        result.files_scanned += 1
        if ext == ".xlsx":
            result.xlsx_count += 1
        elif ext == ".xlsm":
            result.xlsm_count += 1
        elif ext == ".pbix":
            result.pbix_count += 1

        try:
            if ext in {".xlsx", ".xlsm"}:
                file_findings = _scan_xlsx_or_xlsm(fpath, display_path, include_formulas=include_formulas)
            elif ext == ".pbix":
                file_findings = _scan_pbix(fpath, display_path)
            else:
                file_findings = []
            result.findings.extend(_dedupe_findings(file_findings))
        except (zipfile.BadZipFile, ET.ParseError, OSError, ValueError) as exc:
            result.errors.append(FileScanError(file_path=display_path, error=str(exc)))

    return result
