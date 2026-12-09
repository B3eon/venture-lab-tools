"""Read-only inventory scanner for Excel (.xlsx/.xlsm) and Power BI (.pbix/.pbit) files."""

from __future__ import annotations

import base64
import binascii
import io
import json
import os
import re
import struct
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

from .models import FileScanError, LinkFinding, ScanResult, classify_target

MAX_ZIP_MEMBER_BYTES = 32 * 1024 * 1024
# Worksheets are stream-parsed, so this cap only guards against decompression bombs.
MAX_STREAMED_SHEET_BYTES = 2 * 1024 * 1024 * 1024
SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".pbix", ".pbit")
PBIX_MODEL_NOT_READABLE = (
    "Data sources not inspected: this .pbix keeps its queries in the compressed DataModel part, "
    "which this tool cannot read. In Power BI Desktop use File > Export > Power BI template "
    "and scan the .pbit instead."
)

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

# Power Query M connector calls (Excel customXml DataMashup, PBIX/PBIT DataMashup and DataModelSchema)
_M_STRING = r'"(?:[^"]|"")*"'
_M_IDENT = r'(?:\#"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_.]*(?![A-Za-z0-9_.]))(?!\s*\()'
_M_ARG = rf"(?:{_M_STRING}|{_M_IDENT})"
_PQ_CALL_RE = re.compile(
    r"""(?isx)(?<![A-Za-z0-9_.])(
        File\.Contents | Folder\.Files | Folder\.Contents |
        SharePoint\.Files | SharePoint\.Contents | SharePoint\.Tables |
        Web\.Contents | Web\.Page | Web\.BrowserContents | OData\.Feed |
        Sql\.Database | Sql\.Databases |
        Oracle\.Database | PostgreSQL\.Database | MySQL\.Database |
        Snowflake\.Databases | AzureStorage\.Blobs | AzureStorage\.DataLake | DataLake\.Contents |
        AnalysisServices\.Database | AnalysisServices\.Databases |
        Odbc\.DataSource | Odbc\.Query | OleDb\.DataSource | OleDb\.Query |
        Excel\.Workbook | Csv\.Document
    )\s*\(\s*(""" + _M_ARG + r""")(?:\s*,\s*(""" + _M_ARG + r"""))?"""
)
_QUOTED_ARG_RE = re.compile(r'"([^"\\]*(?:\\.[^"\\]*)*)"')
# shared Name = "literal" [meta [...]];   (Power Query parameters and constants)
_M_SHARED_LITERAL_RE = re.compile(
    r"""(?isx)\bshared\s+(\#"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_.]*)\s*=\s*
        ("(?:[^"]|"")*")\s*(?:meta\s*\[.*?\]\s*)?;"""
)
_M_STRING_RE = re.compile(_M_STRING)
_M_PATH_LITERAL_RE = re.compile(r"(?i)^(?:\\\\[^\\/]+\\[^\\/]|[A-Za-z]:\\|https?://[^/\s]+|file://)")
_SERVER_STYLE_CONNECTORS = {
    "sql.database", "sql.databases", "oracle.database", "postgresql.database",
    "mysql.database", "snowflake.databases", "analysisservices.database",
    "analysisservices.databases",
}


def _m_unquote(token: str) -> str:
    """Return the value of an M string literal or the bare name of an identifier."""
    if token.startswith('#"') and token.endswith('"'):
        return token[2:-1].replace('""', '"')
    if token.startswith('"') and token.endswith('"') and len(token) >= 2:
        return token[1:-1].replace('""', '"')
    return token


def _m_shared_literals(text: str) -> dict[str, str]:
    """Map shared query/parameter names to their value when that value is a plain string."""
    return {_m_unquote(m.group(1)): _m_unquote(m.group(2)) for m in _M_SHARED_LITERAL_RE.finditer(text)}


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
    params: dict[str, str] | None = None,
    include_literals: bool = False,
) -> list[LinkFinding]:
    """Find data-source calls in Power Query M text.

    Set ``include_literals`` only when ``text`` is known to be M source: it also reports
    path-like string literals that are not passed straight to a connector.

    The first argument may be a string literal or the name of a parameter/query. Names are
    resolved through ``params`` (plus any ``shared Name = "literal";`` found in ``text``);
    an unresolved name is still reported so a computed location is never silently dropped.
    """
    known = dict(params or {})
    known.update(_m_shared_literals(text))
    findings: list[LinkFinding] = []
    seen: set[tuple[str, str]] = set()
    for match in _PQ_CALL_RE.finditer(text):
        connector = match.group(1)
        values: list[str] = []
        notes: list[str] = []
        for token in (match.group(2), match.group(3)):
            if token is None:
                continue
            token = token.strip()
            if token.startswith('"'):
                values.append(_m_unquote(token).strip())
                continue
            name = _m_unquote(token)
            if name in known:
                values.append(known[name].strip())
                notes.append(f"via parameter {name}")
            else:
                values.append(f"(M expression: {name})")
                notes.append(f"location comes from query or parameter {name}")
        if not values or not values[0]:
            continue
        if connector.lower() in _SERVER_STYLE_CONNECTORS and len(values) >= 2:
            target = f"Server={values[0]};Database={values[1]}"
            t_type = "connection_string"
        else:
            target = values[0]
            t_type = "other" if target.startswith("(M expression:") else classify_target(target)
            notes = notes[:1]
        key = (connector, target)
        if key in seen:
            continue
        seen.add(key)
        detail = f"connector={connector}" + (f"; {'; '.join(notes)}" if notes else "")
        findings.append(
            LinkFinding(
                file_path=file_path,
                file_type=file_type,
                part_path=part_path,
                category=category,
                target=target,
                target_type=t_type,
                detail=detail,
                fixable_in_v1=False,
            )
        )

    if not include_literals:
        return findings

    # Paths held in a step, parameter or constant rather than passed straight to a connector
    reported = {f.target for f in findings}
    for literal in _M_STRING_RE.finditer(text):
        value = _m_unquote(literal.group(0)).strip()
        if value in reported or not _M_PATH_LITERAL_RE.match(value):
            continue
        reported.add(value)
        findings.append(
            LinkFinding(
                file_path=file_path,
                file_type=file_type,
                part_path=part_path,
                category=category,
                target=value,
                target_type=classify_target(value),
                detail="string literal in query text",
                fixable_in_v1=False,
            )
        )
    return findings


def _qdeff_formula_text(raw: bytes) -> str | None:
    """Return the M source held in an MS-QDEFF stream, or None if ``raw`` is not one.

    Layout: 4-byte version (0), 4-byte package length, then an OPC ZIP holding
    Formulas/Section1.m. Further sections follow the package and can embed another
    ZIP, so the package must be cut out by its declared length before opening it.
    """
    if len(raw) < 12:
        return None
    version, package_len = struct.unpack_from("<II", raw, 0)
    if version != 0 or package_len < 22 or 8 + package_len > len(raw):
        return None
    try:
        with zipfile.ZipFile(io.BytesIO(raw[8 : 8 + package_len]), "r") as package:
            texts = [
                _decode_pbix_text(_read_member_bounded(package, name))
                for name in sorted(package.namelist())
                if name.lower().endswith(".m")
            ]
    except zipfile.BadZipFile:
        return None
    return "\n".join(texts) if texts else None


_CUSTOM_XML_MASHUP_RE = re.compile(r"<DataMashup\b[^>]*>\s*([A-Za-z0-9+/=\s]+?)\s*</DataMashup>")


def _scan_custom_xml(raw: bytes, file_path: str, file_type: str, member: str) -> list[LinkFinding]:
    """Scan one customXml item. Excel keeps Power Query in a base64 MS-QDEFF <DataMashup> element."""
    text = _decode_pbix_text(raw)
    match = _CUSTOM_XML_MASHUP_RE.search(text)
    if match:
        try:
            formula_text = _qdeff_formula_text(base64.b64decode(match.group(1)))
        except (binascii.Error, ValueError):
            formula_text = None
        if formula_text:
            return _extract_pq_findings(
                formula_text,
                file_path,
                file_type,
                f"{member}:Formulas/Section1.m",
                "power_query_m",
                include_literals=True,
            )
    return _extract_pq_findings(text, file_path, file_type, member, "power_query_m")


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


_SHEET_PATH_HINTS = (b"://", b":\\", b"\\\\")


def _sheet_may_contain_paths(zf: zipfile.ZipFile, member: str) -> bool:
    """Cheap streamed check: a sheet without these byte sequences cannot hold a path in a formula."""
    info = zf.getinfo(member)
    if info.file_size > MAX_STREAMED_SHEET_BYTES:
        raise ValueError(
            f"ZIP member '{member}' exceeds safety limit ({info.file_size} > {MAX_STREAMED_SHEET_BYTES} bytes)"
        )
    tail = b""
    with zf.open(info, "r") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                return False
            window = tail + chunk
            if any(hint in window for hint in _SHEET_PATH_HINTS):
                return True
            tail = window[-3:]


def _scan_xlsx_sheet_formulas(
    zf: zipfile.ZipFile,
    member: str,
    file_path: str,
    file_type: str,
) -> list[LinkFinding]:
    """Stream worksheet formulas (<c r="A1"><f>...</f></c>) so very large sheets stay in bounded memory."""
    findings: list[LinkFinding] = []
    if not _sheet_may_contain_paths(zf, member):
        return findings
    cell_ref = ""
    sheet_data = None
    with zf.open(zf.getinfo(member), "r") as fh:
        for event, elem in ET.iterparse(fh, events=("start", "end")):
            lname = _local_name(elem.tag)
            if event == "start":
                if lname == "c":
                    cell_ref = elem.attrib.get("r", "")
                elif lname == "sheetData":
                    sheet_data = elem
                continue
            if lname == "f" and elem.text:
                for m in _FORMULA_PATH_RE.finditer(elem.text):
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
            elif lname == "row":
                elem.clear()
                if sheet_data is not None:
                    # Drop finished rows from the tree so memory stays flat on million-row sheets
                    sheet_data.clear()
    return findings


def _scan_xlsx_member(
    zf: zipfile.ZipFile,
    member: str,
    display_path: str,
    file_type: str,
    include_formulas: bool,
) -> list[LinkFinding]:
    lower = member.lower()
    if lower.endswith(".rels") and (
        lower.startswith("xl/externallinks/_rels/")
        or lower.startswith("xl/worksheets/_rels/")
        or lower.startswith("xl/drawings/_rels/")
        or lower.startswith("xl/pivotcache/_rels/")
        or lower == "xl/_rels/workbook.xml.rels"
    ):
        return _scan_xlsx_rels(zf, member, display_path, file_type)
    if lower.startswith("xl/externallinks/") and lower.endswith(".xml"):
        return _scan_xlsx_external_link_xml(zf, member, display_path, file_type)
    if lower == "xl/connections.xml":
        return _scan_xlsx_connections(zf, member, display_path, file_type)
    if lower.startswith("xl/querytables/") and lower.endswith(".xml"):
        return _scan_xlsx_query_table(zf, member, display_path, file_type)
    if include_formulas and lower == "xl/workbook.xml":
        return _scan_xlsx_workbook_and_sheets(zf, member, display_path, file_type)
    if include_formulas and lower.startswith("xl/worksheets/") and lower.endswith(".xml"):
        return _scan_xlsx_sheet_formulas(zf, member, display_path, file_type)
    if lower.startswith("customxml/") and lower.endswith(".xml"):
        return _scan_custom_xml(_read_member_bounded(zf, member), display_path, file_type, member)
    return []


def _scan_xlsx_or_xlsm(
    path: Path,
    display_path: str,
    include_formulas: bool,
    notices: list[FileScanError] | None = None,
) -> list[LinkFinding]:
    """Scan one workbook. A part that cannot be read is reported and the other parts are still scanned."""
    file_type = path.suffix.lower().lstrip(".")
    findings: list[LinkFinding] = []
    with zipfile.ZipFile(path, "r") as zf:
        for member in sorted(zf.namelist()):
            try:
                findings.extend(_scan_xlsx_member(zf, member, display_path, file_type, include_formulas))
            except (zipfile.BadZipFile, ET.ParseError, OSError, ValueError) as exc:
                if notices is None:
                    raise
                notices.append(FileScanError(file_path=f"{display_path} [{member}]", error=str(exc)))
    return findings


def _scan_pbix_connections_json(
    raw_text: str, display_path: str, member: str, file_type: str = "pbix"
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError:
        for m in _FORMULA_PATH_RE.finditer(raw_text):
            target = m.group(0).strip()
            findings.append(
                LinkFinding(
                    file_path=display_path,
                    file_type=file_type,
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
                    file_type=file_type,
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
                    file_type=file_type,
                    part_path=member,
                    category="pbix_connection",
                    target=f"pbi://dataset/{ds_id}",
                    target_type="other",
                    detail=f"RemoteArtifacts[{idx}]",
                    fixable_in_v1=False,
                )
            )
    return findings


def _m_expression_text(expr: object) -> str:
    if isinstance(expr, list):
        return "\n".join(str(line) for line in expr)
    if isinstance(expr, str):
        return expr
    return ""


def _scan_pbix_data_model_schema(
    raw_text: str, display_path: str, member: str, file_type: str = "pbix"
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError:
        findings.extend(_extract_pq_findings(raw_text, display_path, file_type, member, "pbix_model_schema"))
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
                    file_type=file_type,
                    part_path=member,
                    category="pbix_model_schema",
                    target=conn_str,
                    target_type=classify_target(conn_str),
                    detail=f"dataSource={name}",
                    fixable_in_v1=False,
                )
            )

    # Shared expressions hold parameters, functions and staging queries. In real models
    # the server or folder usually lives here, not in the table partitions.
    shared: list[tuple[str, str]] = []
    params: dict[str, str] = {}
    for expr in model.get("expressions", []) or []:
        if not isinstance(expr, dict):
            continue
        name = str(expr.get("name") or "")
        text = _m_expression_text(expr.get("expression"))
        if not text:
            continue
        shared.append((name, text))
        quoted_name = '#"' + name.replace('"', '""') + '"'
        params.update(_m_shared_literals(f"shared {quoted_name} = {text};"))

    for name, text in shared:
        if name in params:
            value = params[name]
            if _M_PATH_LITERAL_RE.match(value):
                findings.append(
                    LinkFinding(
                        file_path=display_path,
                        file_type=file_type,
                        part_path=f"{member}:expression[{name}]",
                        category="pbix_model_schema",
                        target=value,
                        target_type=classify_target(value),
                        detail=f"parameter={name}",
                        fixable_in_v1=False,
                    )
                )
            continue
        findings.extend(
            _extract_pq_findings(
                text,
                display_path,
                file_type,
                f"{member}:expression[{name}]",
                "pbix_model_schema",
                params,
                include_literals=True,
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
            expr_text = _m_expression_text(src.get("expression"))
            if expr_text:
                findings.extend(
                    _extract_pq_findings(
                        expr_text,
                        display_path,
                        file_type,
                        f"{member}:table[{tname}]",
                        "pbix_model_schema",
                        params,
                        include_literals=True,
                    )
                )
    return findings


def _scan_pbix_data_mashup(
    raw_bytes: bytes, display_path: str, member: str, file_type: str = "pbix"
) -> list[LinkFinding]:
    findings: list[LinkFinding] = []
    # Real Power BI / Excel streams: MS-QDEFF header, then the package cut out by its declared length
    formula_text = _qdeff_formula_text(raw_bytes)
    if formula_text:
        return _extract_pq_findings(
            formula_text,
            display_path,
            file_type,
            f"{member}:Formulas/Section1.m",
            "power_query_m",
            include_literals=True,
        )

    # Header-less variants: open the first embedded ZIP archive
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
                                file_type,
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
    findings.extend(_extract_pq_findings(decoded, display_path, file_type, member, "power_query_m"))
    return findings


def _scan_pbix(
    path: Path,
    display_path: str,
    notices: list[FileScanError] | None = None,
) -> list[LinkFinding]:
    """Strictly read-only scan of Power BI .pbix / .pbit ZIP metadata parts.

    A .pbix saved by current Power BI Desktop keeps its queries inside the compressed
    DataModel part and has neither DataModelSchema nor DataMashup. That case is reported
    through ``notices`` so an empty result is never mistaken for "no data sources".
    """
    file_type = path.suffix.lower().lstrip(".") or "pbix"
    findings: list[LinkFinding] = []
    has_binary_model = False
    has_readable_queries = False
    seen_sources: set[tuple[str, str]] = set()
    with zipfile.ZipFile(path, "r") as zf:
        for member in sorted(zf.namelist()):
            lower = member.lower()
            part_findings: list[LinkFinding] = []
            if lower == "connections":
                raw_text = _decode_pbix_text(_read_member_bounded(zf, member))
                part_findings = _scan_pbix_connections_json(raw_text, display_path, member, file_type)
            elif lower == "datamodelschema":
                has_readable_queries = True
                raw_text = _decode_pbix_text(_read_member_bounded(zf, member))
                part_findings = _scan_pbix_data_model_schema(raw_text, display_path, member, file_type)
            elif lower == "datamashup":
                has_readable_queries = True
                raw_bytes = _read_member_bounded(zf, member)
                part_findings = _scan_pbix_data_mashup(raw_bytes, display_path, member, file_type)
            elif lower == "datamodel":
                has_binary_model = True
            for finding in part_findings:
                # A template lists each query in both DataMashup and DataModelSchema: report it once
                key = (finding.target, finding.detail.split(";")[0])
                if finding.category in {"power_query_m", "pbix_model_schema"} and key in seen_sources:
                    continue
                seen_sources.add(key)
                findings.append(finding)
    if has_binary_model and not has_readable_queries and notices is not None:
        notices.append(FileScanError(file_path=display_path, error=PBIX_MODEL_NOT_READABLE))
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
        elif ext in {".pbix", ".pbit"}:
            result.pbix_count += 1

        try:
            if ext in {".xlsx", ".xlsm"}:
                file_findings = _scan_xlsx_or_xlsm(
                    fpath, display_path, include_formulas=include_formulas, notices=result.errors
                )
            elif ext in {".pbix", ".pbit"}:
                file_findings = _scan_pbix(fpath, display_path, notices=result.errors)
            else:
                file_findings = []
            result.findings.extend(_dedupe_findings(file_findings))
        except (zipfile.BadZipFile, ET.ParseError, OSError, ValueError) as exc:
            result.errors.append(FileScanError(file_path=display_path, error=str(exc)))

    return result
