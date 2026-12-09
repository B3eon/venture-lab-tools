"""Regression tests for file layouts that real Excel and Power BI Desktop write.

Each case reproduces a shape found by running the tool against real files:
file share -> SharePoint mappings, the MS-QDEFF query stream (in Excel customXml and in
Power BI templates), .pbix files whose model is only in the compressed DataModel part,
shared model expressions, and worksheets larger than the per-part size limit.
"""

from __future__ import annotations

import base64
import io
import json
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from excel_link_migrator.mapping import MappingRule, apply_rules_to_target
from excel_link_migrator.repoint import repoint_path
from excel_link_migrator.scanner import (
    MAX_ZIP_MEMBER_BYTES,
    PBIX_MODEL_NOT_READABLE,
    _qdeff_formula_text,
    scan_path,
)
from tests.fixtures import _write_zip, create_rich_xlsx

PRO_PRIVATE_DIR = Path(__file__).resolve().parent.parent / "pro_private"

SHAREPOINT = "https://contoso.sharepoint.com/sites/Finance/Shared Documents"
UNC_RULE = MappingRule(r"\\oldserver\finance", SHAREPOINT)

SECTION_M = (
    "section Section1;\r\n\r\n"
    'shared SourceFolder = "\\\\oldserver\\finance\\Exports" meta [IsParameterQuery=true, Type="Text"];\r\n\r\n'
    "shared Customers = let\r\n"
    '    Source = Csv.Document(File.Contents("C:\\Data\\Finance Dept\\Customers.csv"), [Delimiter=","]),\r\n'
    "    Files = Folder.Files(SourceFolder),\r\n"
    '    Path = "\\\\oldserver\\finance\\Lookup.xlsx",\r\n'
    "    Lookup = Excel.Workbook(File.Contents(Path)),\r\n"
    '    Db = Sql.Database("OLDSQL01", "FinanceDW")\r\n'
    "in\r\n    Source;\r\n"
)


def _zip_bytes(members: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in members.items():
            zf.writestr(name, data)
    return buf.getvalue()


def build_qdeff(section_m: str = SECTION_M) -> bytes:
    """Build an MS-QDEFF stream the way Excel and Power BI write it.

    The metadata section that follows the package embeds a second ZIP. Opening "from the
    first PK signature to the end" therefore lands on the wrong archive, which is how the
    real files defeated the earlier parser.
    """
    package = _zip_bytes(
        {
            "Config/Package.xml": b"<Package/>",
            "[Content_Types].xml": b"<Types/>",
            "Formulas/Section1.m": b"\xef\xbb\xbf" + section_m.encode("utf-8"),
        }
    )
    permissions = b"\xef\xbb\xbf<PermissionList/>"
    metadata = b"\xef\xbb\xbf<LocalPackageMetadataFile/>" + _zip_bytes({"Content/Item.xml": b"<Items/>"})
    return (
        struct.pack("<II", 0, len(package))
        + package
        + struct.pack("<I", len(permissions))
        + permissions
        + struct.pack("<I", len(metadata))
        + metadata
        + struct.pack("<I", 0)
    )


def _workbook_parts(extra: dict[str, bytes | str]) -> dict[str, bytes | str]:
    parts: dict[str, bytes | str] = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "xl/workbook.xml": (
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheets><sheet name="Data" sheetId="1"/></sheets></workbook>'
        ),
        "xl/externalLinks/_rels/externalLink1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            'Target="file:///\\\\oldserver\\finance\\Q1%20Close\\Budget%232025.xlsx" TargetMode="External"/>'
            "</Relationships>"
        ),
    }
    parts.update(extra)
    return parts


class CrossStyleMappingTests(unittest.TestCase):
    def _path(self, target: str, rule: MappingRule = UNC_RULE) -> str:
        new_target, matched = apply_rules_to_target(target, [rule], mode="path")
        self.assertIsNotNone(matched, target)
        return new_target

    def test_unc_to_sharepoint_relationship_target_is_a_valid_url(self) -> None:
        self.assertEqual(
            self._path(r"file:///\\oldserver\finance\Budget2025.xlsx"),
            "https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Budget2025.xlsx",
        )
        # Bare UNC, folder with a space, '#' in the file name
        self.assertEqual(
            self._path(r"\\oldserver\finance\Q1 Close\Cube#2.xlsx"),
            "https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Q1%20Close/Cube%232.xlsx",
        )
        # Escapes Excel already wrote are kept, never double-encoded
        self.assertEqual(
            self._path(r"file:///\\oldserver\finance\Q1%20Close\100%25.xlsx"),
            "https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Q1%20Close/100%25.xlsx",
        )

    def test_drive_letter_rule_with_space_matches_percent_encoded_target(self) -> None:
        rule = MappingRule(r"Z:\Fin Dept", SHAREPOINT)
        self.assertEqual(
            self._path(r"file:///Z:\Fin%20Dept\Book.xlsx", rule),
            "https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Book.xlsx",
        )

    def test_formula_text_keeps_spaces_and_uses_forward_slashes(self) -> None:
        text = r"SUM('\\oldserver\finance\[A.xlsx]S1'!B4,'\\oldserver\finance\Sub Dir\[B.xlsx]S 2'!B5)"
        new_text, matched = apply_rules_to_target(text, [UNC_RULE], mode="formula")
        self.assertIsNotNone(matched)
        self.assertEqual(
            new_text,
            "SUM('https://contoso.sharepoint.com/sites/Finance/Shared Documents/[A.xlsx]S1'!B4,"
            "'https://contoso.sharepoint.com/sites/Finance/Shared Documents/Sub Dir/[B.xlsx]S 2'!B5)",
        )
        self.assertNotIn("\\", new_text)

    def test_sharepoint_to_unc_uses_backslashes_and_file_scheme(self) -> None:
        rule = MappingRule("https://contoso.sharepoint.com/sites/Ops", r"\\newfs\ops")
        self.assertEqual(
            self._path("https://contoso.sharepoint.com/sites/Ops/Shared%20Documents/Master.xlsx", rule),
            r"file:///\\newfs\ops\Shared%20Documents\Master.xlsx",
        )
        new_text, _ = apply_rules_to_target(
            "'https://contoso.sharepoint.com/sites/Ops/Shared Documents/[Master.xlsx]Sheet1'!A1",
            [rule],
            mode="formula",
        )
        self.assertEqual(new_text, r"'\\newfs\ops\Shared Documents\[Master.xlsx]Sheet1'!A1")

    def test_same_style_mappings_are_unchanged(self) -> None:
        rule = MappingRule(r"\\oldserver\finance", r"\\newserver\finance")
        self.assertEqual(
            self._path(r"file:///\\oldserver\finance\Budget 2025.xlsx", rule),
            r"file:///\\newserver\finance\Budget 2025.xlsx",
        )
        url_rule = MappingRule("https://old.example.com", "https://new.example.com/v2")
        self.assertEqual(self._path("https://old.example.com/a b.xlsx", url_rule), "https://new.example.com/v2/a b.xlsx")

    def test_path_inside_connection_string_value_is_rewritten(self) -> None:
        rule = MappingRule(r"\\oldserver\finance", r"\\newserver\fin")
        conn = (
            r"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=\\oldserver\finance\db.accdb;"
            'Extended Properties="Excel 12.0;HDR=YES"'
        )
        new_conn, matched = apply_rules_to_target(conn, [rule], mode="connection_string")
        self.assertIsNotNone(matched)
        self.assertEqual(
            new_conn,
            r"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=\\newserver\fin\db.accdb;"
            'Extended Properties="Excel 12.0;HDR=YES"',
        )
        unchanged, matched = apply_rules_to_target(
            r"Data Source=\\oldserver\financeX\db.accdb", [rule], mode="connection_string"
        )
        self.assertIsNone(matched)
        self.assertEqual(unchanged, r"Data Source=\\oldserver\financeX\db.accdb")


class RepointToSharePointEndToEndTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_applied_workbook_has_no_mixed_separators_or_file_scheme_on_urls(self) -> None:
        if not PRO_PRIVATE_DIR.is_dir():
            self.skipTest("Pro add-on package not present in public checkout")
        pro_str = str(PRO_PRIVATE_DIR)
        added = pro_str not in sys.path
        if added:
            sys.path.insert(0, pro_str)
        try:
            book = create_rich_xlsx(self.root / "Budget.xlsx")
            result = repoint_path(book, [UNC_RULE], dry_run=False)
        finally:
            if added:
                sys.path.remove(pro_str)
            sys.modules.pop("excel_link_migrator_pro", None)
        self.assertEqual(result.errors, [])
        self.assertGreaterEqual(result.total_changes, 3)
        for change in result.changes:
            self.assertNotIn("file:///http", change.new_target, change)
            self.assertNotIn("\\", change.new_target, change)

        with zipfile.ZipFile(book) as zf:
            self.assertIsNone(zf.testzip())
            rels = ET.fromstring(zf.read("xl/externalLinks/_rels/externalLink1.xml.rels"))
        targets = [rel.attrib["Target"] for rel in rels]
        self.assertIn("https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Budget2025.xlsx", targets)


class QueryStreamTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _targets(self, path: Path) -> dict[str, str]:
        result = scan_path(path)
        self.assertEqual([e.error for e in result.errors], [])
        return {f.target: f.detail for f in result.findings if f.category in {"power_query_m", "pbix_model_schema"}}

    def test_qdeff_package_is_cut_out_by_its_declared_length(self) -> None:
        stream = build_qdeff()
        # The trailing metadata ZIP is what a naive "first PK to end of stream" open lands on
        with zipfile.ZipFile(io.BytesIO(stream[stream.find(b"PK\x03\x04") :])) as wrong:
            self.assertNotIn("Formulas/Section1.m", wrong.namelist())
        text = _qdeff_formula_text(stream)
        self.assertIsNotNone(text)
        self.assertIn("shared Customers", text)
        self.assertIsNone(_qdeff_formula_text(b"not a query stream"))

    def test_excel_power_query_sources_are_read_from_base64_custom_xml(self) -> None:
        item = (
            '<?xml version="1.0" encoding="UTF-16" standalone="no"?>'
            '<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">'
            + base64.b64encode(build_qdeff()).decode("ascii")
            + "</DataMashup>"
        )
        book = _write_zip(
            self.root / "Queries.xlsx",
            _workbook_parts({"customXml/item1.xml": b"\xff\xfe" + item.encode("utf-16-le")}),
        )
        targets = self._targets(book)
        self.assertIn(r"C:\Data\Finance Dept\Customers.csv", targets)
        self.assertIn("connector=File.Contents", targets[r"C:\Data\Finance Dept\Customers.csv"])
        # Location passed through a parameter is resolved, and a path held in a step is still reported
        self.assertIn("via parameter SourceFolder", targets[r"\\oldserver\finance\Exports"])
        self.assertIn(r"\\oldserver\finance\Lookup.xlsx", targets)
        self.assertIn("Server=OLDSQL01;Database=FinanceDW", targets)
        # Wrapper calls are not mistaken for sources
        self.assertFalse(any(t.startswith("(M expression: File.Content") for t in targets))

    def test_power_bi_template_reads_shared_expressions_and_reports_each_source_once(self) -> None:
        schema = {
            "name": "model",
            "model": {
                "expressions": [
                    {
                        "name": "Server Name",
                        "kind": "m",
                        "expression": '"OLDSQL01" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]',
                    },
                    {
                        "name": "Staging",
                        "kind": "m",
                        "expression": ["let", '    Source = Folder.Files("\\\\oldserver\\finance\\Exports")', "in", "    Source"],
                    },
                ],
                "tables": [
                    {
                        "name": "Sales",
                        "partitions": [
                            {
                                "source": {
                                    "type": "m",
                                    "expression": 'let Source = Sql.Database(#"Server Name", "FinanceDW") in Source',
                                }
                            }
                        ],
                    }
                ],
            },
        }
        template = _write_zip(
            self.root / "Report.pbit",
            {
                "Version": b"1.28",
                "DataModelSchema": json.dumps(schema, indent=2).encode("utf-16-le"),
                "DataMashup": build_qdeff('section Section1;\r\nshared Staging = Folder.Files("\\\\oldserver\\finance\\Exports");\r\n'),
            },
        )
        result = scan_path(template)
        self.assertEqual(result.pbix_count, 1)
        self.assertEqual(result.errors, [])
        targets = [f.target for f in result.findings]
        self.assertIn("Server=OLDSQL01;Database=FinanceDW", targets)
        self.assertEqual(targets.count(r"\\oldserver\finance\Exports"), 1)
        self.assertTrue(all(not f.fixable_in_v1 for f in result.findings))

    def test_pbix_with_only_compressed_model_is_flagged_not_reported_clean(self) -> None:
        report = _write_zip(
            self.root / "Current.pbix",
            {
                "Version": b"1.28",
                "Connections": json.dumps({"Version": 3, "RemoteArtifacts": []}).encode("utf-8"),
                "DataModel": "This backup was created using XPress9 compression.".encode("utf-16-le") + b"\x00" * 64,
                "Report/definition/report.json": b"{}",
            },
        )
        result = scan_path(report)
        self.assertEqual(result.total_findings, 0)
        self.assertEqual([e.error for e in result.errors], [PBIX_MODEL_NOT_READABLE])
        self.assertEqual(result.errors[0].file_path, "Current.pbix")


class LargeWorksheetTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _big_sheet(self, formula: str = "") -> bytes:
        row = b'<row><c t="n"><v>1234567.89</v></c><c t="n"><v>42</v></c><c t="s"><v>7</v></c></row>'
        rows = row * (MAX_ZIP_MEMBER_BYTES // len(row) + 1000)
        cell = f'<row><c r="A1"><f>{formula}</f></c></row>'.encode("utf-8") if formula else b""
        return (
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            + rows
            + cell
            + b"</sheetData></worksheet>"
        )

    def test_sheet_over_the_part_limit_no_longer_hides_the_workbook_links(self) -> None:
        sheet = self._big_sheet()
        self.assertGreater(len(sheet), MAX_ZIP_MEMBER_BYTES)
        book = _write_zip(self.root / "Big.xlsx", _workbook_parts({"xl/worksheets/sheet1.xml": sheet}))

        result = scan_path(book)
        self.assertEqual(result.errors, [])
        self.assertEqual([f.category for f in result.findings], ["external_link"])

        dry = repoint_path(book, [UNC_RULE], dry_run=True)
        self.assertEqual(dry.errors, [])
        self.assertEqual(
            [c.new_target for c in dry.changes],
            ["https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Q1%20Close/Budget%232025.xlsx"],
        )

    def test_formula_path_at_the_end_of_a_large_sheet_is_found_by_streaming(self) -> None:
        sheet = self._big_sheet(r"'\\oldserver\finance\[Rates.xlsx]FX'!B2")
        book = _write_zip(self.root / "BigFormula.xlsx", _workbook_parts({"xl/worksheets/sheet1.xml": sheet}))
        result = scan_path(book)
        self.assertEqual(result.errors, [])
        formula_hits = [f for f in result.findings if f.category == "formula_external_ref"]
        self.assertEqual(len(formula_hits), 1)
        self.assertEqual(formula_hits[0].detail, "cell=A1")


if __name__ == "__main__":
    unittest.main()
