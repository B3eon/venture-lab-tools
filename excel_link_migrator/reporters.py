"""Output formatters (JSON, CSV, single-file HTML audit report, and text summary)."""

from __future__ import annotations

import csv
import html
import io
import json

from typing import TYPE_CHECKING

from .models import ScanResult

if TYPE_CHECKING:
    from .repoint import RepointResult


def render_json(result: ScanResult) -> str:
    """Serialize ScanResult to formatted JSON."""
    return json.dumps(result.to_dict(), indent=2)


def render_csv(result: ScanResult) -> str:
    """Serialize ScanResult findings to RFC-4180 CSV."""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow(
        [
            "file_path",
            "file_type",
            "part_path",
            "category",
            "target",
            "target_type",
            "detail",
            "fixable_in_v1",
        ]
    )
    for f in result.findings:
        writer.writerow(
            [
                f.file_path,
                f.file_type,
                f.part_path,
                f.category,
                f.target,
                f.target_type,
                f.detail,
                "yes" if f.fixable_in_v1 else "no",
            ]
        )
    return buf.getvalue()


def render_text_summary(result: ScanResult) -> str:
    """Render a crisp console summary of scan totals and top target roots."""
    lines = [
        f"Scan Root:      {result.root_path}",
        f"Files Scanned:  {result.files_scanned} (.xlsx={result.xlsx_count}, .xlsm={result.xlsm_count}, .pbix={result.pbix_count})",
        f"Total Links:    {result.total_findings}",
        f"  Fixable (v1): {result.fixable_count} (.xlsx/.xlsm XML targets eligible for bulk repoint)",
        f"  Read-Only:    {result.readonly_review_count} (.pbix / Power Query M / DDE / mailto for review)",
        f"Unique Targets: {len(result.unique_targets)}",
        f"Scan Errors:    {len(result.errors)}",
    ]
    roots = result.top_roots(10)
    if roots:
        lines.append("")
        lines.append("Top Target Roots / Servers:")
        for root, count in roots:
            lines.append(f"  {count:>4}  {root}")
    if result.errors:
        lines.append("")
        lines.append("File Errors:")
        for err in result.errors[:10]:
            lines.append(f"  - {err.file_path}: {err.error}")
    return "\n".join(lines)


def render_html(result: ScanResult) -> str:
    """Render a self-contained, XSS-safe single-file HTML inventory report."""
    roots_rows = "\n".join(
        f"<tr><td><code>{html.escape(root)}</code></td><td>{count}</td></tr>"
        for root, count in result.top_roots(20)
    ) or '<tr><td colspan="2">No external links or data sources found.</td></tr>'

    finding_rows_list: list[str] = []
    for f in result.findings:
        badge = (
            '<span class="badge fixable">Fixable (.xlsx/.xlsm)</span>'
            if f.fixable_in_v1
            else '<span class="badge readonly">Read-Only Review</span>'
        )
        finding_rows_list.append(
            "<tr>"
            f"<td>{html.escape(f.file_path)}</td>"
            f"<td>{html.escape(f.file_type)}</td>"
            f"<td>{html.escape(f.category)}</td>"
            f"<td><code>{html.escape(f.target)}</code></td>"
            f"<td>{html.escape(f.part_path)}</td>"
            f"<td>{html.escape(f.detail)}</td>"
            f"<td>{badge}</td>"
            "</tr>"
        )
    finding_rows = "\n".join(finding_rows_list) or (
        '<tr><td colspan="7">No external links or data sources found.</td></tr>'
    )

    error_section = ""
    if result.errors:
        err_items = "\n".join(
            f"<li><code>{html.escape(e.file_path)}</code>: {html.escape(e.error)}</li>"
            for e in result.errors
        )
        error_section = f"""
        <section class="panel errors">
          <h2>Skipped / Unreadable Files ({len(result.errors)})</h2>
          <ul>{err_items}</ul>
        </section>
        """

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Excel &amp; Power BI Link Inventory Report</title>
  <style>
    :root {{
      --bg: #f6f8fb;
      --card: #ffffff;
      --ink: #172033;
      --muted: #5a657a;
      --border: #dfe5ef;
      --accent: #1d4ed8;
      --fix-bg: #dcfce7;
      --fix-ink: #166534;
      --ro-bg: #fef3c7;
      --ro-ink: #92400e;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      padding: 24px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--ink);
      line-height: 1.45;
    }}
    .wrap {{ max-width: 1240px; margin: 0 auto; }}
    h1 {{ margin: 0 0 6px; font-size: 1.55rem; }}
    .meta {{ color: var(--muted); font-size: 0.9rem; margin-bottom: 20px; }}
    .kpis {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 12px;
      margin-bottom: 20px;
    }}
    .kpi {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 14px 16px;
    }}
    .kpi .label {{ font-size: 0.78rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.04em; }}
    .kpi .val {{ font-size: 1.6rem; font-weight: 700; margin-top: 4px; }}
    .panel {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 16px;
      margin-bottom: 20px;
      overflow-x: auto;
    }}
    .panel h2 {{ margin: 0 0 12px; font-size: 1.1rem; }}
    .toolbar {{ display: flex; gap: 10px; align-items: center; margin-bottom: 12px; flex-wrap: wrap; }}
    input[type="search"] {{
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 6px;
      min-width: 280px;
      font-size: 0.92rem;
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.88rem; }}
    th, td {{ text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--border); vertical-align: top; }}
    th {{ background: #f1f5f9; font-weight: 600; white-space: nowrap; }}
    code {{ font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.84rem; word-break: break-all; }}
    .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 0.76rem; font-weight: 600; white-space: nowrap; }}
    .badge.fixable {{ background: var(--fix-bg); color: var(--fix-ink); }}
    .badge.readonly {{ background: var(--ro-bg); color: var(--ro-ink); }}
    .errors {{ border-color: #fecaca; background: #fff5f5; }}
  </style>
</head>
<body>
  <div class="wrap">
    <h1>Excel &amp; Power BI Link Inventory Report</h1>
    <div class="meta">
      Root: <code>{html.escape(result.root_path)}</code> &bull;
      Scanned (UTC): {html.escape(result.scanned_at_utc)} &bull;
      <code>.xlsx={result.xlsx_count}</code>, <code>.xlsm={result.xlsm_count}</code>, <code>.pbix={result.pbix_count}</code> (read-only)
    </div>

    <div class="kpis">
      <div class="kpi"><div class="label">Files Scanned</div><div class="val">{result.files_scanned}</div></div>
      <div class="kpi"><div class="label">Total Links Found</div><div class="val">{result.total_findings}</div></div>
      <div class="kpi"><div class="label">Fixable in .xlsx/.xlsm</div><div class="val">{result.fixable_count}</div></div>
      <div class="kpi"><div class="label">Read-Only / Review</div><div class="val">{result.readonly_review_count}</div></div>
      <div class="kpi"><div class="label">Unique Targets</div><div class="val">{len(result.unique_targets)}</div></div>
    </div>

    <section class="panel">
      <h2>Top Source Servers, Shares &amp; Domains</h2>
      <table>
        <thead><tr><th>Root / Host</th><th>Occurrences</th></tr></thead>
        <tbody>{roots_rows}</tbody>
      </table>
    </section>

    <section class="panel">
      <h2>All Discovered Links &amp; Data Sources</h2>
      <div class="toolbar">
        <input id="filterBox" type="search" placeholder="Filter by file, target path, category, or detail..." />
      </div>
      <table id="findingsTable">
        <thead>
          <tr>
            <th>File</th>
            <th>Type</th>
            <th>Category</th>
            <th>Target</th>
            <th>Internal Part</th>
            <th>Detail</th>
            <th>Status</th>
          </tr>
        </thead>
        <tbody>{finding_rows}</tbody>
      </table>
    </section>

    {error_section}
  </div>
  <script>
    (function () {{
      var box = document.getElementById('filterBox');
      var tbody = document.getElementById('findingsTable').querySelector('tbody');
      box.addEventListener('input', function () {{
        var q = box.value.toLowerCase();
        var rows = tbody.querySelectorAll('tr');
        for (var i = 0; i < rows.length; i++) {{
          var text = rows[i].textContent.toLowerCase();
          rows[i].style.display = text.indexOf(q) !== -1 ? '' : 'none';
        }}
      }});
    }})();
  </script>
</body>
</html>
"""


def render_repoint_json(result: "RepointResult") -> str:
    """Serialize RepointResult to formatted JSON."""
    return json.dumps(result.to_dict(), indent=2)


def render_repoint_text(result: "RepointResult") -> str:
    """Render a clear dry-run diff preview or applied repoint summary."""
    mode_label = "DRY-RUN PREVIEW (no files modified)" if result.dry_run else "APPLIED (verified .bak backups created)"
    lines = [
        f"Mode:            {mode_label}",
        f"Root Path:       {result.root_path}",
        f"Files Inspected: {result.files_inspected}",
        f"Files Modified:  {result.files_modified}",
        f"PBIX Skipped:    {result.pbix_skipped_count} (strictly read-only in v1)",
        f"Total Changes:   {result.total_changes}",
        f"Errors:          {len(result.errors)}",
    ]

    if result.changes:
        lines.append("")
        lines.append("Target Diff:")
        for ch in result.changes:
            lines.append(f"  [{ch.category}] {ch.file_path} :: {ch.part_path} ({ch.detail})")
            lines.append(f"    - {ch.old_target}")
            lines.append(f"    + {ch.new_target}")

    backups = [fs for fs in result.file_summaries if fs.backup_path]
    if backups:
        lines.append("")
        lines.append("Backups Created:")
        for fs in backups:
            lines.append(f"  {fs.file_path} -> {fs.backup_path}")

    if result.errors:
        lines.append("")
        lines.append("Errors:")
        for err in result.errors:
            lines.append(f"  - {err}")

    to_web = sum(
        1
        for ch in result.changes
        if ch.new_target.lower().lstrip("'").startswith(("http://", "https://"))
        and not ch.old_target.lower().lstrip("'").startswith(("http://", "https://"))
    )
    if to_web:
        lines.append("")
        lines.append(
            f"Note: {to_web} change(s) turn a file path into a web address. Excel only follows such a link "
            "when the file exists at that address and the user is signed in. Apply to one workbook, open it "
            "in Excel and check Data > Workbook Links before applying to the rest."
        )

    if result.dry_run and result.total_changes > 0:
        lines.append("")
        lines.append("Next step: install the Excel Link Migrator Pro add-on package ($79 one-time) and re-run with --apply.")

    return "\n".join(lines)
