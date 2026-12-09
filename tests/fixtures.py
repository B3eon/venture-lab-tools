"""Programmatic synthetic .xlsx, .xlsm, and .pbix fixture builders for unit tests."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path


def _write_zip(path: Path, members: dict[str, bytes | str]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in members.items():
            raw = data.encode("utf-8") if isinstance(data, str) else data
            zf.writestr(name, raw)
    return path


def create_rich_xlsx(path: Path) -> Path:
    """Create a synthetic .xlsx containing external links, connections, queryTables, hyperlinks, formulas, and PQ M."""
    members: dict[str, bytes | str] = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        ),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<sheets><sheet name=\"Summary\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
            "<externalReferences><externalReference r:id=\"rId2\"/></externalReferences>"
            "<definedNames>"
            "<definedName name=\"OldBudgetRange\">'\\\\oldserver\\finance\\[Budget2025.xlsx]Inputs'!$A$1:$C$10</definedName>"
            "</definedNames>"
            "</workbook>"
        ),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>'
            "</Relationships>"
        ),
        "xl/externalLinks/externalLink1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<externalBook r:id="rId1"/>'
            "</externalLink>"
        ),
        "xl/externalLinks/_rels/externalLink1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            'Target="file:///\\\\oldserver\\finance\\Budget2025.xlsx" TargetMode="External"/>'
            "</Relationships>"
        ),
        "xl/externalLinks/externalLink2.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<ddeLink ddeService="RTDServer" ddeTopic="FXQuotes"/>'
            "</externalLink>"
        ),
        "xl/connections.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<connection id="1" name="WarehouseDB" type="1" odcFile="\\\\oldserver\\odc\\Warehouse.odc">'
            '<dbPr connection="Provider=SQLOLEDB;Data Source=OLDSQL01;Initial Catalog=FinanceDW" command="SELECT * FROM dbo.FactSales"/>'
            "</connection>"
            '<connection id="2" name="IntranetCSV" type="4">'
            '<webPr url="https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/rates.csv"/>'
            "</connection>"
            '<connection id="3" name="DailyDrop" type="6">'
            '<textPr sourceFile="Z:\\Exports\\daily_gl.csv"/>'
            "</connection>"
            "</connections>"
        ),
        "xl/queryTables/queryTable1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'name="WebRates" connectionId="2" url="https://old-intranet.corp.local/rates.xml"/>'
        ),
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            'Target="\\\\oldserver\\finance\\CubeSource.xlsx" TargetMode="External"/>'
            "</Relationships>"
        ),
        "xl/worksheets/sheet1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<sheetData>"
            '<row r="1">'
            '<c r="A1"><f>\'\\\\oldserver\\finance\\[Budget2025.xlsx]Summary\'!B4</f></c>'
            '<c r="B1"><f>HYPERLINK("https://old-intranet.corp.local/manual.pdf")</f></c>'
            "</row>"
            "</sheetData>"
            "<hyperlinks>"
            '<hyperlink ref="C1" r:id="rId1"/>'
            '<hyperlink ref="C2" r:id="rId2"/>'
            "</hyperlinks>"
            "</worksheet>"
        ),
        "xl/worksheets/_rels/sheet1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="\\\\oldserver\\docs\\MigrationGuide.docx" TargetMode="External"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            'Target="mailto:ops@example.com" TargetMode="External"/>'
            "</Relationships>"
        ),
        "customXml/item1.xml": (
            '<?xml version="1.0" encoding="utf-8"?>'
            "<DataMashupPreview>"
            "<Formula>let Source = Excel.Workbook(File.Contents(\"\\\\oldserver\\finance\\RawDump.xlsx\"), null, true) in Source</Formula>"
            "</DataMashupPreview>"
        ),
    }
    return _write_zip(path, members)


def create_macro_xlsm(path: Path) -> Path:
    """Create a synthetic .xlsm workbook with an external link to SharePoint."""
    members: dict[str, bytes | str] = {
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<sheets><sheet name=\"Macros\" sheetId=\"1\"/></sheets>"
            "</workbook>"
        ),
        "xl/externalLinks/_rels/externalLink1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
            'Target="https://contoso.sharepoint.com/sites/Ops/Shared%20Documents/Master.xlsx" TargetMode="External"/>'
            "</Relationships>"
        ),
        "xl/vbaProject.bin": b"SYNTHETIC_VBA_PLACEHOLDER",
    }
    return _write_zip(path, members)


def create_synthetic_pbix(path: Path) -> Path:
    """Create a synthetic .pbix containing Connections, UTF-16LE DataModelSchema, and MS-QDEFF DataMashup."""
    connections_json = json.dumps(
        {
            "Version": 1,
            "Connections": [
                {
                    "ConnectionString": "Data Source=powerbi://api.powerbi.com/v1.0/myorg/Finance;Initial Catalog=SalesModel",
                    "ConnectionType": "pbiServiceLive",
                }
            ],
            "RemoteArtifacts": [{"DatasetId": "11111111-2222-3333-4444-555555555555"}],
        }
    )

    schema_obj = {
        "name": "SalesModel",
        "model": {
            "dataSources": [
                {
                    "name": "LegacySql",
                    "connectionString": "Provider=SQLNCLI11;Data Source=OLDSQL02;Initial Catalog=Reporting",
                }
            ],
            "tables": [
                {
                    "name": "DimProducts",
                    "partitions": [
                        {
                            "name": "DimProducts",
                            "source": {
                                "type": "m",
                                "expression": [
                                    "let",
                                    '    Source = SharePoint.Files("https://contoso.sharepoint.com/sites/BI", [ApiVersion = 15])',
                                    "in",
                                    "    Source",
                                ],
                            },
                        }
                    ],
                }
            ],
        },
    }
    # Encode as BOM-less UTF-16LE like real Power BI Desktop DataModelSchema
    schema_bytes = json.dumps(schema_obj).encode("utf-16-le")

    # Build an inner ZIP representing MS-QDEFF DataMashup payload
    inner_buf = io.BytesIO()
    with zipfile.ZipFile(inner_buf, "w", compression=zipfile.ZIP_DEFLATED) as inner_zf:
        inner_zf.writestr(
            "Formulas/Section1.m",
            (
                "section Section1;\n"
                'shared Budget = let Source = Csv.Document(File.Contents("\\\\oldserver\\finance\\Budget.csv")) in Source;\n'
                'shared Warehouse = let Source = Sql.Database("OLDSQL01", "FinanceDW") in Source;\n'
                'shared ApiFeed = let Source = Web.Contents("https://api.oldvendor.com/v1/rates") in Source;\n'
            ),
        )
    # Prepend synthetic 8-byte MS-QDEFF header before PK\x03\x04
    mashup_bytes = b"\x00\x00\x00\x00\x64\x00\x00\x00" + inner_buf.getvalue()

    return _write_zip(
        path,
        {
            "Connections": connections_json.encode("utf-8"),
            "DataModelSchema": schema_bytes,
            "DataMashup": mashup_bytes,
        },
    )
