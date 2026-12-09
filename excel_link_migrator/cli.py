"""Command-line interface for excel-link-migrator."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .license import LicenseError, resolve_license, save_license
from .mapping import MappingRule, load_mapping_file
from .reporters import (
    render_csv,
    render_html,
    render_json,
    render_repoint_json,
    render_repoint_text,
    render_text_summary,
)
from .repoint import repoint_path
from .scanner import SUPPORTED_EXTENSIONS, scan_path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-link-migrator",
        description="Inventory scanner and safe bulk .xlsx/.xlsm repoint utility for Excel & Power BI migrations.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    scan_cmd = sub.add_parser(
        "scan",
        help="Read-only scan of a file or folder tree (outputs JSON, CSV, HTML, or text report).",
    )
    scan_cmd.add_argument("target", help="File or directory path to scan.")
    scan_cmd.add_argument(
        "--format",
        choices=["text", "json", "csv", "html", "all"],
        default="text",
        help="Output format (default: text). 'all' writes report.json, report.csv, and report.html into --out dir.",
    )
    scan_cmd.add_argument(
        "--out",
        default="",
        help="Output file path (or directory path when --format all).",
    )
    scan_cmd.add_argument(
        "--filter-prefix",
        default="",
        help="Only include findings whose target contains this substring (case-insensitive).",
    )
    scan_cmd.add_argument(
        "--no-formulas",
        action="store_true",
        help="Skip scanning worksheet formula text and definedNames (faster on huge workbooks).",
    )
    scan_cmd.add_argument(
        "--ext",
        action="append",
        default=None,
        help="Limit extensions (repeatable, e.g. --ext .xlsx --ext .pbix). Default: .xlsx, .xlsm, .pbix.",
    )

    repoint_cmd = sub.add_parser(
        "repoint",
        help="Preview (dry-run) or apply bulk .xlsx/.xlsm target repointing with .bak backups (.pbix skipped).",
    )
    repoint_cmd.add_argument("target", help="Workbook file or directory tree to inspect/repoint.")
    repoint_cmd.add_argument(
        "--map-file",
        default="",
        help="Path to CSV (old_prefix,new_prefix) or JSON mapping table.",
    )
    repoint_cmd.add_argument(
        "--old",
        default="",
        help="Inline old prefix to replace (must be paired with --new).",
    )
    repoint_cmd.add_argument(
        "--new",
        default="",
        help="Inline new prefix replacement (must be paired with --old).",
    )
    repoint_cmd.add_argument(
        "--case-sensitive",
        action="store_true",
        help="Match old prefixes case-sensitively (default: case-insensitive).",
    )
    repoint_cmd.add_argument(
        "--no-formulas",
        action="store_true",
        help="Skip rewriting formula text and definedNames inside workbook/sheet XML.",
    )
    repoint_cmd.add_argument(
        "--apply",
        action="store_true",
        help="Write changes with verified .bak backups (requires Pro license key; default is dry-run).",
    )
    repoint_cmd.add_argument(
        "--backup-dir",
        default="",
        help="Optional directory for .bak backups (default: adjacent to each modified workbook).",
    )
    repoint_cmd.add_argument(
        "--license-key",
        default="",
        help="Pro license key (or set ELM_LICENSE_KEY / activate beforehand).",
    )
    repoint_cmd.add_argument(
        "--format",
        choices=["text", "json"],
        default="text",
        help="Output format (default: text).",
    )
    repoint_cmd.add_argument(
        "--out",
        default="",
        help="Optional output file path for diff/summary report.",
    )

    activate_cmd = sub.add_parser(
        "activate",
        help="Validate and save a Pro license key, or inspect current activation status.",
    )
    activate_cmd.add_argument("--key", default="", help="Pro license key (ELM1-...).")
    activate_cmd.add_argument(
        "--status",
        action="store_true",
        help="Display current resolved license status without modifying config.",
    )
    activate_cmd.add_argument(
        "--config-path",
        default="",
        help="Optional override path for local license JSON file.",
    )

    return parser


def _write_text_file(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def _handle_scan(args: argparse.Namespace) -> int:
    target = Path(args.target)
    if not target.exists():
        print(f"Error: path does not exist: {target}", file=sys.stderr)
        return 2

    exts = tuple(args.ext) if args.ext else SUPPORTED_EXTENSIONS
    result = scan_path(target, extensions=exts, include_formulas=not args.no_formulas)
    if args.filter_prefix:
        result = result.filter_by_prefix(args.filter_prefix)

    if args.format == "all":
        out_dir = Path(args.out) if args.out else Path("scan_report")
        out_dir.mkdir(parents=True, exist_ok=True)
        _write_text_file(out_dir / "report.json", render_json(result))
        _write_text_file(out_dir / "report.csv", render_csv(result))
        _write_text_file(out_dir / "report.html", render_html(result))
        print(render_text_summary(result))
        print(f"\nWrote report.json, report.csv, report.html to {out_dir.resolve()}")
        return 0

    if args.format == "json":
        rendered = render_json(result)
    elif args.format == "csv":
        rendered = render_csv(result)
    elif args.format == "html":
        rendered = render_html(result)
    else:
        rendered = render_text_summary(result)

    if args.out:
        out_file = Path(args.out)
        _write_text_file(out_file, rendered)
        print(f"Wrote {args.format} report to {out_file.resolve()}")
    else:
        print(rendered)
    return 0


def _handle_repoint(args: argparse.Namespace) -> int:
    target = Path(args.target)
    if not target.exists():
        print(f"Error: path does not exist: {target}", file=sys.stderr)
        return 2

    rules: list[MappingRule] = []
    if args.map_file:
        try:
            rules.extend(load_mapping_file(args.map_file, case_sensitive=args.case_sensitive))
        except (OSError, ValueError) as exc:
            print(f"Error loading mapping file: {exc}", file=sys.stderr)
            return 2

    if args.old or args.new:
        if not (args.old and args.new is not None):
            print("Error: --old and --new must be provided together.", file=sys.stderr)
            return 2
        if not args.old:
            print("Error: --old cannot be empty.", file=sys.stderr)
            return 2
        rules.append(
            MappingRule(
                old_prefix=args.old,
                new_prefix=args.new,
                case_sensitive=args.case_sensitive,
            )
        )

    if not rules:
        print("Error: provide --map-file or --old/--new mapping rules.", file=sys.stderr)
        return 2

    try:
        result = repoint_path(
            target,
            rules,
            dry_run=not args.apply,
            include_formulas=not args.no_formulas,
            backup_dir=args.backup_dir or None,
            license_key=args.license_key or None,
        )
    except LicenseError as exc:
        print(f"Pro license required: {exc}", file=sys.stderr)
        return 3
    except (OSError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    rendered = render_repoint_json(result) if args.format == "json" else render_repoint_text(result)
    if args.out:
        out_file = Path(args.out)
        _write_text_file(out_file, rendered)
        print(f"Wrote repoint {args.format} report to {out_file.resolve()}")
    else:
        print(rendered)

    return 1 if result.errors else 0


def _handle_activate(args: argparse.Namespace) -> int:
    cfg = Path(args.config_path) if args.config_path else None
    if args.status or not args.key:
        status = resolve_license(config_path=cfg)
        print(f"Valid:  {status.valid}")
        print(f"Tier:   {status.tier}")
        print(f"Source: {status.source}")
        if status.holder:
            print(f"Holder: {status.holder}")
        if status.key_masked:
            print(f"Key:    {status.key_masked}")
        print(f"Detail: {status.reason}")
        return 0 if status.valid else 3

    try:
        status = save_license(args.key, config_path=cfg)
        print(f"Activated Pro license for {status.holder} ({status.key_masked}) -> {status.source}")
        return 0
    except LicenseError as exc:
        print(f"Activation failed: {exc}", file=sys.stderr)
        return 3


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "scan":
        return _handle_scan(args)
    if args.command == "repoint":
        return _handle_repoint(args)
    if args.command == "activate":
        return _handle_activate(args)
    return 2


if __name__ == "__main__":
    sys.exit(main())
