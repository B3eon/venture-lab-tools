"""Comprehensive unit tests for excel-link-migrator M1 scanner and reporters."""

from __future__ import annotations

import csv
import hashlib
import io
import json
import tempfile
import unittest
from pathlib import Path

from excel_link_migrator import cli, reporters, scan_path
from excel_link_migrator.models import extract_target_root
from tests.fixtures import create_macro_xlsm, create_rich_xlsx, create_synthetic_pbix


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class ScannerAndReporterTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_rich_xlsx_scans_all_expected_categories_and_skips_temp_files(self) -> None:
        xlsx_path = create_rich_xlsx(self.root / "Finance" / "Model.xlsx")
        # Office temp lock file and .bak file must be ignored
        (self.root / "Finance" / "~$Model.xlsx").write_bytes(b"lock")
        (self.root / "Finance" / "Model.xlsx.bak").write_bytes(b"bak")

        result = scan_path(self.root)
        self.assertEqual(result.files_scanned, 1)
        self.assertEqual(result.xlsx_count, 1)
        self.assertEqual(result.errors, [])
        self.assertTrue(xlsx_path.exists())

        by_cat = result.by_category()
        self.assertEqual(by_cat.get("external_link"), 1)
        self.assertEqual(by_cat.get("dde_link"), 1)
        self.assertEqual(by_cat.get("connection"), 4)  # odcFile + dbPr + webPr + textPr
        self.assertEqual(by_cat.get("query_table"), 1)
        self.assertEqual(by_cat.get("pivot_cache_link"), 1)
        self.assertEqual(by_cat.get("defined_name_ref"), 1)
        self.assertEqual(by_cat.get("formula_external_ref"), 2)
        self.assertEqual(by_cat.get("hyperlink"), 2)
        self.assertEqual(by_cat.get("power_query_m"), 1)

        # Verify fixable vs read-only classification
        # Non-fixable in rich xlsx: dde_link (1), mailto hyperlink (1), customXml power_query_m (1) -> 3
        self.assertEqual(result.readonly_review_count, 3)
        self.assertEqual(result.fixable_count, result.total_findings - 3)

        targets = {f.target for f in result.findings}
        self.assertIn(r"file:///\\oldserver\finance\Budget2025.xlsx", targets)
        self.assertIn(r"\\oldserver\odc\Warehouse.odc", targets)
        self.assertIn(r"\\oldserver\finance\RawDump.xlsx", targets)
        self.assertIn("dde://RTDServer/FXQuotes", targets)
        self.assertEqual(
            extract_target_root(r"file:///\\oldserver\finance\Budget2025.xlsx"),
            r"\\oldserver\finance",
        )

    def test_pbix_scan_extracts_all_parts_and_never_modifies_file(self) -> None:
        pbix_path = create_synthetic_pbix(self.root / "Reports" / "Executive.pbix")
        before_hash = _sha256(pbix_path)

        result = scan_path(pbix_path)
        after_hash = _sha256(pbix_path)

        self.assertEqual(before_hash, after_hash, ".pbix binary MUST NOT be modified")
        self.assertEqual(result.files_scanned, 1)
        self.assertEqual(result.pbix_count, 1)
        self.assertEqual(result.fixable_count, 0, "All .pbix findings must be read-only in v1")
        self.assertEqual(result.errors, [])

        targets = {f.target for f in result.findings}
        self.assertIn(
            "Data Source=powerbi://api.powerbi.com/v1.0/myorg/Finance;Initial Catalog=SalesModel",
            targets,
        )
        self.assertIn("Provider=SQLNCLI11;Data Source=OLDSQL02;Initial Catalog=Reporting", targets)
        self.assertIn("https://contoso.sharepoint.com/sites/BI", targets)
        self.assertIn(r"\\oldserver\finance\Budget.csv", targets)
        self.assertIn("Server=OLDSQL01;Database=FinanceDW", targets)
        self.assertIn("https://api.oldvendor.com/v1/rates", targets)

    def test_corrupt_file_logs_error_without_aborting_tree_scan(self) -> None:
        create_macro_xlsm(self.root / "Ops" / "Runner.xlsm")
        (self.root / "Ops" / "Corrupt.xlsx").write_bytes(b"not a zip archive")

        result = scan_path(self.root)
        self.assertEqual(result.files_scanned, 2)
        self.assertEqual(result.xlsm_count, 1)
        self.assertEqual(result.xlsx_count, 1)
        self.assertEqual(len(result.errors), 1)
        self.assertEqual(result.errors[0].file_path, "Ops/Corrupt.xlsx")
        self.assertEqual(result.fixable_count, 1)

    def test_prefix_filter_and_no_formulas_flag(self) -> None:
        create_rich_xlsx(self.root / "Model.xlsx")
        full = scan_path(self.root)
        filtered = full.filter_by_prefix(r"\\oldserver\finance")
        self.assertGreater(filtered.total_findings, 0)
        self.assertLess(filtered.total_findings, full.total_findings)
        for finding in filtered.findings:
            self.assertIn(r"\\oldserver\finance", finding.target.lower())

        no_formulas = scan_path(self.root, include_formulas=False)
        cats = no_formulas.by_category()
        self.assertNotIn("formula_external_ref", cats)
        self.assertNotIn("defined_name_ref", cats)

    def test_reporters_json_csv_html_and_xss_escaping(self) -> None:
        # Inject an XSS-like target string into a synthetic workbook hyperlink
        xss_xlsx = self.root / "XssTest.xlsx"
        import zipfile

        with zipfile.ZipFile(xss_xlsx, "w") as zf:
            zf.writestr(
                "xl/worksheets/_rels/sheet1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                'Target="https://example.com/?q=&lt;script&gt;alert(1)&lt;/script&gt;" TargetMode="External"/>'
                "</Relationships>",
            )

        result = scan_path(self.root)
        json_data = json.loads(reporters.render_json(result))
        self.assertEqual(json_data["summary"]["total_findings"], 1)

        csv_text = reporters.render_csv(result)
        rows = list(csv.DictReader(io.StringIO(csv_text)))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["fixable_in_v1"], "yes")

        html_text = reporters.render_html(result)
        self.assertNotIn("<script>alert(1)</script>", html_text)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html_text)

        text_summary = reporters.render_text_summary(result)
        self.assertIn("Fixable (v1): 1", text_summary)

    def test_cli_scan_all_formats_end_to_end(self) -> None:
        create_rich_xlsx(self.root / "input" / "Book1.xlsx")
        create_macro_xlsm(self.root / "input" / "MacroBook.xlsm")
        create_synthetic_pbix(self.root / "input" / "Dash.pbix")

        out_dir = self.root / "audit_out"
        rc = cli.main(
            ["scan", str(self.root / "input"), "--format", "all", "--out", str(out_dir)]
        )
        self.assertEqual(rc, 0)
        self.assertTrue((out_dir / "report.json").is_file())
        self.assertTrue((out_dir / "report.csv").is_file())
        self.assertTrue((out_dir / "report.html").is_file())

        parsed = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(parsed["summary"]["files_scanned"], 3)
        self.assertGreater(parsed["summary"]["fixable_in_v1"], 0)
        self.assertGreater(parsed["summary"]["readonly_review"], 0)

        missing_rc = cli.main(["scan", str(self.root / "does_not_exist")])
        self.assertEqual(missing_rc, 2)


if __name__ == "__main__":
    unittest.main()
