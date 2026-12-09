# Excel Link Migrator (v0.3.0)

Zero-dependency Python CLI (`>= 3.10`, standard library only) to inventory Excel (`.xlsx`/`.xlsm`) external links, data connections, query tables, Power Query sources and worksheet formula external paths, plus read-only Power BI template (`.pbit`) data sources, before a file-server or UNC share migration—and to bulk-repoint `.xlsx`/`.xlsm` paths with dry-run diffs and verified `.bak` backups.

- **Project Page:** https://b3eon.github.io/venture-lab-tools/
- **GitHub Repository (MIT):** https://github.com/B3eon/venture-lab-tools
- **Pro Add-On Package ($79 one-time):** https://buy.stripe.com/dRm8wP8Py5aS3MRa9X7kc00
- **Support:** venturelabtools@gmail.com

## Scope & Safety Boundaries (v0.3.0)

- **Free MIT base package (`scan` & `repoint` dry-run):** Completely open-source under the MIT `LICENSE` and never modifies `.xlsx`, `.xlsm`, `.pbix`, or `.pbit` files.
- **Power BI boundary:** Power BI files are inspected strictly **read-only** and are skipped during `repoint`; version 1 never writes to them.
  - **`.pbit` templates** are inventoried: queries are read from `DataModelSchema` (including shared expressions and parameters) and `DataMashup`.
  - **`.pbix` reports** saved by current Power BI Desktop keep their queries inside the compressed `DataModel` part, which this tool cannot read. Such a file is listed under *Skipped / Unreadable Files* with that reason and is never reported as clean. To inventory it, use **File > Export > Power BI template** in Power BI Desktop and scan the `.pbit`.
- **Excel Power Query sources** (the base64 `DataMashup` in `customXml`) are inventoried read-only. They are reported for review and are not rewritten by `repoint`.
- **File share to SharePoint mappings:** when a rule maps a UNC or drive-letter prefix to an `https://` address, `repoint` drops the `file:///` scheme, switches to forward slashes and percent-encodes relationship targets (`Shared%20Documents`). This path is covered by tests and opens in LibreOffice, but has **not yet been verified in desktop Excel against a live SharePoint library**. Apply it to one workbook, open that workbook in Excel and check **Data > Workbook Links** before applying it to the rest.
- **Backup & ZIP integrity on `.xlsx`/`.xlsm` writes (`repoint --apply`):**
  1. Copies each target workbook to a timestamped `.bak` file (adjacent to the workbook or inside `--backup-dir`) and verifies matching SHA-256 checksums before editing.
  2. Rewrites XML parts into a temporary archive, runs `ZipFile.testzip()` CRC verification across all members, and atomically replaces the target with `os.replace`.
  3. Matches mapping rules longest-prefix-first with path-boundary guards so shorter roots do not partially corrupt longer paths.

## Installation

Install directly from GitHub into a Python 3.10+ environment:

```bash
pip install git+https://github.com/B3eon/venture-lab-tools.git
```

Or run editable from a local clone (`pip install -e .`). You can invoke either `excel-link-migrator` (when installed) or `python -m excel_link_migrator`.

## 1. Free Read-Only Inventory (`scan`)

```bash
python -m excel_link_migrator scan ./workbooks --format all --out ./audit_report
```

Options:
- `--format text|json|csv|html|all` (`all` writes `report.json`, `report.csv`, and `report.html` into `--out` directory)
- `--out <file_or_dir>`
- `--filter-prefix <substring>` (case-insensitive target filter)
- `--no-formulas` (skip worksheet formula text and `definedNames`)
- `--ext .xlsx` (repeatable; defaults to `.xlsx`, `.xlsm`, `.pbix`, `.pbit`)

## 2. Dry-Run Preview & Bulk Repoint (`repoint`)

### Mapping File Format (`.csv` or `.json`)

CSV (optional `old_prefix,new_prefix` or `old,new` header):
```csv
old_prefix,new_prefix
\\old-fs\finance\2025,\\new-fs\finance\2025
\\old-fs\finance,https://contoso.sharepoint.com/sites/Finance/Shared Documents
```

JSON (object map or list of `{ "old_prefix": "...", "new_prefix": "..." }`):
```json
[
  {
    "old_prefix": "\\\\old-fs\\finance",
    "new_prefix": "\\\\new-fs\\finance"
  }
]
```

### Free Dry-Run Diff Preview (Default)

```bash
python -m excel_link_migrator repoint ./workbooks --map-file ./mappings.csv
```

Or inline with `--old` / `--new`:

```bash
python -m excel_link_migrator repoint ./workbooks --old "\\old-fs\finance" --new "\\new-fs\finance"
```

### Apply Changes (`--apply`, Requires Pro Add-On Package)

```bash
python -m excel_link_migrator repoint ./workbooks --map-file ./mappings.csv --apply
```

Options:
- `--map-file <path>` (`.csv` or `.json` mapping table)
- `--old <prefix>` and `--new <prefix>` (inline rule)
- `--case-sensitive` (default is case-insensitive)
- `--no-formulas` (skip rewriting formula text and `definedNames`)
- `--apply` (write changes with SHA-256 verified `.bak` backups; requires the Pro add-on package)
- `--backup-dir <dir>` (store `.bak` backups in a separate root instead of adjacent to each workbook)
- `--format text|json`
- `--out <file>`

## 3. Installing the Pro Add-On Package (`--apply`)

The public repository is MIT-licensed and includes the full read-only `scan` and `repoint` dry-run preview. Bulk writing (`repoint --apply`) is delivered as a separate private zero-dependency Pro package (`excel-link-migrator-pro-0.3.0.zip`) emailed within 24 hours of purchase—no license keys, no accounts, and no external activation servers:

```bash
pip install ./excel-link-migrator-pro-0.3.0.zip
excel-link-migrator repoint ./workbooks --map-file ./mappings.csv --apply
```

**Refunds & Support:** Full refund within 14 days of purchase by emailing `venturelabtools@gmail.com`.

## Running Tests

```bash
python -m unittest discover -s tests -v
```
