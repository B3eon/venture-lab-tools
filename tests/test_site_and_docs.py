"""Verification tests for v0.3.0 static landing page, MIT LICENSE, README, and CLI surface."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

import excel_link_migrator
from excel_link_migrator import cli

VENTURE_ROOT = Path(__file__).resolve().parent.parent
SITE_HTML = VENTURE_ROOT / "site" / "index.html"
README_MD = VENTURE_ROOT / "README.md"
LICENSE_FILE = VENTURE_ROOT / "LICENSE"

STRIPE_URL = "https://buy.stripe.com/dRm8wP8Py5aS3MRa9X7kc00"
GITHUB_URL = "https://github.com/B3eon/venture-lab-tools"
PAGES_URL = "https://b3eon.github.io/venture-lab-tools/"
ROOT_HTML = VENTURE_ROOT / "index.html"
SUPPORT_EMAIL = "venturelabtools@gmail.com"
INSTALL_LINE = "pip install git+https://github.com/B3eon/venture-lab-tools.git"

# The only third-party resource the landing page may load: the cookie-free
# GoatCounter visit counter. Anything else fails the self-contained check.
ALLOWED_EXTERNAL_RESOURCES = frozenset({"https://gc.zgo.at/count.js"})


class SiteAndDocsTests(unittest.TestCase):
    def test_landing_page_exists_and_is_self_contained(self) -> None:
        self.assertTrue(SITE_HTML.is_file(), "site/index.html must exist")
        html_text = SITE_HTML.read_text(encoding="utf-8")

        self.assertIn(STRIPE_URL, html_text)
        self.assertIn(GITHUB_URL, html_text)
        self.assertIn(PAGES_URL, html_text)
        self.assertIn("$79", html_text)
        self.assertIn(".pbix", html_text)
        self.assertIn("read-only", html_text.lower())

        # Ensure no external CSS/JS/img runtime dependencies beyond the allowlist
        external_resource_re = re.compile(
            r"""<(?:script|link|img|iframe)\b[^>]+?(?:src|href)\s*=\s*['"]((?:https?:)?//[^'"]+)['"]""",
            re.IGNORECASE,
        )
        found = {
            url if url.lower().startswith("http") else f"https:{url}"
            for url in external_resource_re.findall(html_text)
        }
        self.assertFalse(
            found - ALLOWED_EXTERNAL_RESOURCES,
            "Landing page must not load external scripts, stylesheets, or images "
            "at runtime other than the allowlisted analytics counter",
        )

    def test_landing_page_states_delivery_refund_support_and_install(self) -> None:
        html_text = SITE_HTML.read_text(encoding="utf-8")
        self.assertIn(SUPPORT_EMAIL, html_text)
        self.assertIn("within 24 hours", html_text)
        self.assertIn("14 days", html_text)
        self.assertIn(INSTALL_LINE, html_text)

    def test_published_root_page_matches_site_source(self) -> None:
        if not ROOT_HTML.is_file():
            self.skipTest("no published root index.html in this checkout")
        self.assertEqual(
            ROOT_HTML.read_bytes(),
            SITE_HTML.read_bytes(),
            "index.html (served by GitHub Pages) has drifted from site/index.html",
        )

    def test_readme_documents_v03_commands_and_urls(self) -> None:
        self.assertTrue(README_MD.is_file(), "README.md must exist")
        readme = README_MD.read_text(encoding="utf-8")

        for expected in (
            "0.3.0",
            "scan",
            "repoint",
            "--apply",
            "--map-file",
            ".pbix",
            ".pbit",
            "read-only",
            SUPPORT_EMAIL,
            STRIPE_URL,
            GITHUB_URL,
            PAGES_URL,
        ):
            self.assertIn(expected, readme)

    def test_mit_license_and_no_license_keys_or_activate_anywhere(self) -> None:
        self.assertTrue(LICENSE_FILE.is_file(), "Public repo must include an MIT LICENSE file")
        lic_text = LICENSE_FILE.read_text(encoding="utf-8")
        self.assertIn("MIT License", lic_text)
        self.assertIn("Venture Lab Tools", lic_text)

        self.assertEqual(excel_link_migrator.__version__, "0.3.0")
        self.assertFalse(hasattr(excel_link_migrator, "generate_license_key"))
        self.assertFalse(hasattr(excel_link_migrator, "ELM_LICENSE_KEY"))

        html_text = SITE_HTML.read_text(encoding="utf-8")
        readme_text = README_MD.read_text(encoding="utf-8")
        for forbidden in ("ELM1", "ELM_LICENSE_KEY", "activate --key", "brianbbbailey"):
            self.assertNotIn(forbidden, html_text)
            self.assertNotIn(forbidden, readme_text)

    def test_cli_parser_has_expected_subcommands(self) -> None:
        parser = cli.build_parser()
        help_text = parser.format_help()
        for cmd in ("scan", "repoint"):
            self.assertIn(cmd, help_text)
        self.assertNotIn("activate", help_text)


if __name__ == "__main__":
    unittest.main()
