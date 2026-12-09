# Excel Link Migrator (v0.2.0)

Zero-dependency Python CLI (`>= 3.10`, standard library only) to inventory Excel (`.xlsx`/`.xlsm`) external links, data connections, query tables, worksheet formula external paths, and read-only Power BI (`.pbix`) data sources before a file-server, UNC share, or SharePoint migration—plus safe bulk `.xlsx`/`.xlsm` repointing with dry-run diffs and verified `.bak` backups.

- **Project Page:** https://b3eon.github.io/venture-lab-tools/
- **GitHub Repository:** https://github.com/B3eon/venture-lab-tools
- **Pro License ($79 one-time):** https://buy.stripe.com/dRm8wP8Py5aS3MRa9X7kc00

## Scope & Safety Boundaries (v0.2.0)

- **Free read-only inspection (`scan`) & preview (`repoint` dry-run):** Never modifies `.xlsx`, `.xlsm`, or `.pbix` files.
- **Power BI `.pbix` boundary:** `.pbix` files are inspected strictly **read-only** (`Connections`, `DataModelSchema`, and `DataMashup`). Version 1 **never writes to `.pbix` binaries** and explicitly skips `.pbix` files during `repoint`.
- **Backup & ZIP integrity on `.xlsx`/`.xlsm` writes (`repoint --apply`):**
  1. Copies each target workbook to a timestamped `.bak` file (adjacent to the workbook or inside `--backup-dir`) and verifies matching SHA-256 checksums before editing.
  2. Rewrites XML parts into a temporary archive, runs `ZipFile.testzip()` CRC verification across all members, and atomically replaces the target with `os.replace`.
  3. Matches mapping rules longest-prefix-first with path-boundary guards so shorter roots do not partially corrupt longer paths.

## Installation

Run directly from source or install editable into a Python 3.10+ environment:

```bash
pip install -e .
```

You can invoke either `excel-link-migrator` (when installed) or `python -m excel_link_migrator`.

## 1. Free Read-Only Inventory (`scan`)

```bash
python -m excel_link_migrator scan ./workbooks --format all --out ./audit_report
```

Options:
- `--format text|json|csv|html|all` (`all` writes `report.json`, `report.csv`, and `report.html` into `--out` directory)
- `--out <file_or_dir>`
- `--filter-prefix <substring>` (case-insensitive target filter)
- `--no-formulas` (skip worksheet formula text and `definedNames`)
- `--ext .xlsx` (repeatable; defaults to `.xlsx`, `.xlsm`, `.pbix`)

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

### Apply Changes (`--apply`, Requires Pro License)

```bash
python -m excel_link_migrator repoint ./workbooks --map-file ./mappings.csv --apply
```

Options:
- `--map-file <path>` (`.csv` or `.json` mapping table)
- `--old <prefix>` and `--new <prefix>` (inline rule)
- `--case-sensitive` (default is case-insensitive)
- `--no-formulas` (skip rewriting formula text and `definedNames`)
- `--apply` (write changes with SHA-256 verified `.bak` backups; requires Pro license)
- `--backup-dir <dir>` (store `.bak` backups in a separate root instead of adjacent to each workbook)
- `--license-key <key>` (pass an `ELM1-...` key inline)
- `--format text|json`
- `--out <file>`

## 3. Offline Pro License Activation (`activate`)

Pro keys (`ELM1-...`) are verified completely offline—no external license server or internet access required. You can supply a key in three ways (checked in order):
1. `--license-key ELM1-...` on `repoint --apply`
2. `ELM_LICENSE_KEY` environment variable
3. Saved local activation file via `activate`:

```bash
python -m excel_link_migrator activate --key ELM1-YOURTAG-0001-XXXXXXXXXXXX
python -m excel_link_migrator activate --status
```

Optional `--config-path <path>` overrides the default per-user `license.json` location.

## Running Tests

```bash
python -m unittest discover -s tests -v
```
