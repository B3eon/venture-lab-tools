"""Verification tests for M3 static landing page, README documentation, and CLI help."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

from excel_link_migrator import cli

VENTURE_ROOT = Path(__file__).resolve().parent.parent
SITE_HTML = VENTURE_ROOT / "site" / "index.html"
README_MD = VENTURE_ROOT / "README.md"

STRIPE_URL = "https://buy.stripe.com/dRm8wP8Py5aS3MRa9X7kc00"
GITHUB_URL = "https://github.com/B3eon/venture-lab-tools"
PAGES_URL = "https://b3eon.github.io/venture-lab-tools/"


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

        # Ensure zero external CSS/JS/img runtime dependencies
        external_resource_re = re.compile(
            r"""<(?:script|link|img|iframe)\b[^>]+(?:src|href)\s*=\s*['"]https?://""",
            re.IGNORECASE,
        )
        self.assertIsNone(
            external_resource_re.search(html_text),
            "Landing page must not load external scripts, stylesheets, or images at runtime",
        )

    def test_readme_documents_all_v02_commands_and_urls(self) -> None:
        self.assertTrue(README_MD.is_file(), "README.md must exist")
        readme = README_MD.read_text(encoding="utf-8")

        for expected in (
            "scan",
            "repoint",
            "activate",
            "--apply",
            "--map-file",
            ".pbix",
            "read-only",
            STRIPE_URL,
            GITHUB_URL,
            PAGES_URL,
        ):
            self.assertIn(expected, readme)

    def test_cli_parser_has_expected_subcommands(self) -> None:
        parser = cli.build_parser()
        help_text = parser.format_help()
        for cmd in ("scan", "repoint", "activate"):
            self.assertIn(cmd, help_text)


if __name__ == "__main__":
    unittest.main()
