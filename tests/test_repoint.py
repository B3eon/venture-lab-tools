"""Comprehensive unit tests for M2 repoint engine, mapping tables, backups, XML/ZIP integrity, and Pro license gate."""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from excel_link_migrator import (
    LICENSE_ENV_VAR,
    LicenseError,
    MappingRule,
    apply_rules_to_target,
    cli,
    generate_license_key,
    load_mapping_file,
    repoint_path,
    resolve_license,
    save_license,
    scan_path,
    verify_license_key,
)
from tests.fixtures import _write_zip, create_macro_xlsm, create_rich_xlsx, create_synthetic_pbix


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class LicenseAndMappingTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_license_key_generation_verification_and_activation(self) -> None:
        key = generate_license_key("AcmeBI", "0001")
        status = verify_license_key(key)
        self.assertTrue(status.valid)
        self.assertEqual(status.tier, "pro")
        self.assertEqual(status.holder, "ACMEBI")

        # Tamper checksum
        bad_key = key[:-1] + ("0" if key[-1] != "0" else "1")
        self.assertFalse(verify_license_key(bad_key).valid)
        self.assertFalse(verify_license_key("INVALID-KEY").valid)

        cfg = self.root / "license.json"
        with self.assertRaises(LicenseError):
            save_license(bad_key, config_path=cfg)
        self.assertFalse(cfg.exists())

        saved = save_license(key, config_path=cfg)
        self.assertTrue(saved.valid)
        self.assertTrue(cfg.is_file())

        resolved = resolve_license(config_path=cfg)
        self.assertTrue(resolved.valid)
        self.assertEqual(resolved.holder, "ACMEBI")

        # Env var resolution works without saved file
        missing_cfg = self.root / "missing.json"
        prev = os.environ.get(LICENSE_ENV_VAR)
        try:
            os.environ[LICENSE_ENV_VAR] = key
            env_status = resolve_license(config_path=missing_cfg)
            self.assertTrue(env_status.valid)
            self.assertEqual(env_status.source, f"env:{LICENSE_ENV_VAR}")
        finally:
            if prev is None:
                os.environ.pop(LICENSE_ENV_VAR, None)
            else:
                os.environ[LICENSE_ENV_VAR] = prev

    def test_mapping_csv_json_precedence_and_boundaries(self) -> None:
        csv_path = self.root / "map.csv"
        csv_path.write_text(
            "old_prefix,new_prefix\n"
            r"\\oldserver,\\newserver-root" + "\n"
            r"\\oldserver\finance,\\newserver\finance-v2" + "\n"
            "OLDSQL01,NEWSQL01\n",
            encoding="utf-8",
        )
        rules = load_mapping_file(csv_path)
        # Longest prefix must win
        self.assertEqual(rules[0].old_prefix, r"\\oldserver\finance")

        out, rule = apply_rules_to_target(
            r"file:///\\oldserver\finance\Budget2025.xlsx", rules, mode="path"
        )
        self.assertEqual(out, r"file:///\\newserver\finance-v2\Budget2025.xlsx")
        self.assertIsNotNone(rule)

        # Boundary guard: \\oldserver must not match \\oldserver2\share
        untouched, no_rule = apply_rules_to_target(r"\\oldserver2\share\file.xlsx", rules, mode="path")
        self.assertEqual(untouched, r"\\oldserver2\share\file.xlsx")
        self.assertIsNone(no_rule)

        # Connection string token boundary guard
        conn_out, conn_rule = apply_rules_to_target(
            "Provider=SQLOLEDB;Data Source=OLDSQL01;Initial Catalog=FinanceDW",
            rules,
            mode="connection_string",
        )
        self.assertEqual(
            conn_out,
            "Provider=SQLOLEDB;Data Source=NEWSQL01;Initial Catalog=FinanceDW",
        )
        self.assertIsNotNone(conn_rule)

        conn_no_partial, _ = apply_rules_to_target(
            "Provider=SQLOLEDB;Data Source=OLDSQL010;Initial Catalog=FinanceDW",
            rules,
            mode="connection_string",
        )
        self.assertEqual(
            conn_no_partial,
            "Provider=SQLOLEDB;Data Source=OLDSQL010;Initial Catalog=FinanceDW",
        )

        # JSON dict format
        json_path = self.root / "map.json"
        json_path.write_text(
            json.dumps({r"Z:\Exports": r"Y:\Archive"}),
            encoding="utf-8",
        )
        json_rules = load_mapping_file(json_path)
        self.assertEqual(len(json_rules), 1)
        self.assertEqual(json_rules[0].new_prefix, r"Y:\Archive")


class RepointEngineTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.valid_key = generate_license_key("TestOrg", "2026A")
        self.rules = [
            MappingRule(r"\\oldserver\finance", r"\\newserver\finance"),
            MappingRule(r"\\oldserver\odc", r"\\newserver\odc"),
            MappingRule(r"\\oldserver\docs", r"\\newserver\docs"),
            MappingRule("OLDSQL01", "NEWSQL01"),
            MappingRule("https://old-intranet.corp.local", "https://new-intranet.corp.local"),
            MappingRule(r"Z:\Exports", r"Y:\Archive"),
            MappingRule(
                "https://contoso.sharepoint.com/sites/Ops",
                "https://contoso.sharepoint.com/sites/NewOps",
            ),
        ]

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_dry_run_is_non_destructive_and_apply_requires_license(self) -> None:
        xlsx = create_rich_xlsx(self.root / "Book1.xlsx")
        pbix = create_synthetic_pbix(self.root / "Dash.pbix")
        xlsx_hash = _sha256(xlsx)
        pbix_hash = _sha256(pbix)

        dry = repoint_path(self.root, self.rules, dry_run=True)
        self.assertTrue(dry.dry_run)
        self.assertEqual(dry.files_inspected, 2)
        self.assertEqual(dry.files_modified, 0)
        self.assertEqual(dry.pbix_skipped_count, 1)
        self.assertGreaterEqual(dry.total_changes, 9)
        self.assertEqual(_sha256(xlsx), xlsx_hash)
        self.assertEqual(_sha256(pbix), pbix_hash)
        self.assertEqual(list(self.root.glob("*.bak")), [])

        # Apply without license must fail before modifying any file
        missing_cfg = self.root / "no_license.json"
        with self.assertRaises(LicenseError):
            repoint_path(
                self.root,
                self.rules,
                dry_run=False,
                license_key=None,
                license_config_path=missing_cfg,
            )
        self.assertEqual(_sha256(xlsx), xlsx_hash)

    def test_apply_repoint_backups_xml_zip_integrity_and_pbix_exclusion(self) -> None:
        work_dir = self.root / "work"
        xlsx = create_rich_xlsx(work_dir / "Finance" / "Model.xlsx")
        xlsm = create_macro_xlsm(work_dir / "Ops" / "Runner.xlsm")
        pbix = create_synthetic_pbix(work_dir / "BI" / "Executive.pbix")
        clean = _write_zip(
            work_dir / "Clean" / "Unrelated.xlsx",
            {
                "xl/workbook.xml": (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    '<sheets><sheet name="S1" sheetId="1"/></sheets>'
                    "</workbook>"
                )
            },
        )

        orig_xlsx_hash = _sha256(xlsx)
        orig_xlsm_hash = _sha256(xlsm)
        orig_pbix_hash = _sha256(pbix)
        orig_clean_hash = _sha256(clean)

        result = repoint_path(
            work_dir,
            self.rules,
            dry_run=False,
            license_key=self.valid_key,
        )
        self.assertFalse(result.dry_run)
        self.assertEqual(result.errors, [])
        self.assertEqual(result.files_inspected, 4)
        self.assertEqual(result.files_modified, 2)
        self.assertEqual(result.pbix_skipped_count, 1)

        # .pbix and unrelated clean workbook must be completely untouched
        self.assertEqual(_sha256(pbix), orig_pbix_hash)
        self.assertEqual(_sha256(clean), orig_clean_hash)
        self.assertEqual(list((work_dir / "BI").glob("*.bak")), [])
        self.assertEqual(list((work_dir / "Clean").glob("*.bak")), [])

        # Backups must exist and match original pre-repoint hashes
        xlsx_baks = list((work_dir / "Finance").glob("Model.xlsx.*.bak"))
        xlsm_baks = list((work_dir / "Ops").glob("Runner.xlsm.*.bak"))
        self.assertEqual(len(xlsx_baks), 1)
        self.assertEqual(len(xlsm_baks), 1)
        self.assertEqual(_sha256(xlsx_baks[0]), orig_xlsx_hash)
        self.assertEqual(_sha256(xlsm_baks[0]), orig_xlsm_hash)

        # Round-trip ZIP CRC and XML parse validation on all rewritten workbooks
        for wb_path in (xlsx, xlsm):
            with zipfile.ZipFile(wb_path, "r") as zf:
                self.assertIsNone(zf.testzip())
                for member in zf.namelist():
                    if member.endswith(".xml") or member.endswith(".rels"):
                        ET.fromstring(zf.read(member))
                if wb_path == xlsm:
                    self.assertEqual(zf.read("xl/vbaProject.bin"), b"SYNTHETIC_VBA_PLACEHOLDER")

        # Verify scanner sees new targets and zero old fixable targets
        post_scan = scan_path(work_dir)
        self.assertEqual(post_scan.errors, [])
        fixable_targets = {f.target for f in post_scan.findings if f.fixable_in_v1}
        self.assertIn(r"file:///\\newserver\finance\Budget2025.xlsx", fixable_targets)
        self.assertIn(r"\\newserver\odc\Warehouse.odc", fixable_targets)
        self.assertIn("Provider=SQLOLEDB;Data Source=NEWSQL01;Initial Catalog=FinanceDW", fixable_targets)
        self.assertIn(r"Y:\Archive\daily_gl.csv", fixable_targets)
        self.assertIn("https://new-intranet.corp.local/rates.xml", fixable_targets)
        self.assertIn(r"\\newserver\finance\CubeSource.xlsx", fixable_targets)
        self.assertIn(r"\\newserver\docs\MigrationGuide.docx", fixable_targets)
        self.assertIn("https://contoso.sharepoint.com/sites/NewOps/Shared%20Documents/Master.xlsx", fixable_targets)
        self.assertIn(r"\\newserver\finance\[Budget2025.xlsx", fixable_targets)  # definedName / formula extracted span

        for target in fixable_targets:
            self.assertNotIn("oldserver", target.lower())
            self.assertNotIn("oldsql01", target.lower())
            self.assertNotIn("old-intranet", target.lower())
            self.assertNotIn("z:\\exports", target.lower())

        # Read-only customXml Power Query M inside Model.xlsx must remain untouched in v1
        ro_targets = {f.target for f in post_scan.findings if not f.fixable_in_v1 and f.file_type == "xlsx"}
        self.assertIn(r"\\oldserver\finance\RawDump.xlsx", ro_targets)
        self.assertIn("dde://RTDServer/FXQuotes", ro_targets)
        self.assertIn("mailto:ops@example.com", ro_targets)

    def test_xml_special_characters_escape_and_roundtrip_cleanly(self) -> None:
        special_xlsx = _write_zip(
            self.root / "Special.xlsx",
            {
                "xl/worksheets/_rels/sheet1.xml.rels": (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                    'Target="https://old.example.com/report?a=1&amp;b=2" TargetMode="External"/>'
                    "</Relationships>"
                )
            },
        )
        rules = [
            MappingRule(
                "https://old.example.com",
                "https://new.example.com/v2?tenant=acme&env=prod",
            )
        ]
        res = repoint_path(special_xlsx, rules, dry_run=False, license_key=self.valid_key)
        self.assertEqual(res.files_modified, 1)
        self.assertEqual(res.errors, [])

        with zipfile.ZipFile(special_xlsx, "r") as zf:
            self.assertIsNone(zf.testzip())
            raw_xml = zf.read("xl/worksheets/_rels/sheet1.xml.rels")
            self.assertIn(b"standalone=\"yes\"", raw_xml)
            ET.fromstring(raw_xml)

        scanned = scan_path(special_xlsx)
        self.assertEqual(
            scanned.findings[0].target,
            "https://new.example.com/v2?tenant=acme&env=prod/report?a=1&b=2",
        )

    def test_cli_activate_and_repoint_end_to_end(self) -> None:
        work_dir = self.root / "cli_work"
        create_rich_xlsx(work_dir / "Book1.xlsx")
        create_synthetic_pbix(work_dir / "Dash.pbix")

        map_csv = self.root / "rules.csv"
        map_csv.write_text(
            "old_prefix,new_prefix\n" + r"\\oldserver\finance,\\newserver\finance" + "\n",
            encoding="utf-8",
        )
        backup_dir = self.root / "backups"
        diff_json = self.root / "dry_diff.json"

        # Dry-run CLI works without license and writes JSON diff
        rc_dry = cli.main(
            [
                "repoint",
                str(work_dir),
                "--map-file",
                str(map_csv),
                "--format",
                "json",
                "--out",
                str(diff_json),
            ]
        )
        self.assertEqual(rc_dry, 0)
        diff_data = json.loads(diff_json.read_text(encoding="utf-8"))
        self.assertTrue(diff_data["dry_run"])
        self.assertEqual(diff_data["summary"]["pbix_skipped_count"], 1)
        self.assertGreater(diff_data["summary"]["total_changes"], 0)

        # CLI --apply without license returns exit code 3 (use non-existent config via env/override)
        missing_cfg = self.root / "empty_cfg.json"
        rc_activate_check = cli.main(["activate", "--status", "--config-path", str(missing_cfg)])
        self.assertEqual(rc_activate_check, 3)

        # Activate valid key
        rc_act = cli.main(["activate", "--key", self.valid_key, "--config-path", str(missing_cfg)])
        self.assertEqual(rc_act, 0)
        self.assertEqual(cli.main(["activate", "--status", "--config-path", str(missing_cfg)]), 0)

        # CLI --apply with --license-key and --backup-dir succeeds
        rc_apply = cli.main(
            [
                "repoint",
                str(work_dir),
                "--map-file",
                str(map_csv),
                "--apply",
                "--backup-dir",
                str(backup_dir),
                "--license-key",
                self.valid_key,
            ]
        )
        self.assertEqual(rc_apply, 0)
        baks = list(backup_dir.rglob("*.bak"))
        self.assertEqual(len(baks), 1)


if __name__ == "__main__":
    unittest.main()
