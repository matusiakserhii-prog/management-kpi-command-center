import hashlib
import json
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path, PurePosixPath


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "deliverables" / "management-kpi-command-center.xlsx"
SUMMARY = ROOT / "verification" / "verification-summary.json"
BUILD_EVIDENCE = ROOT / "verification" / "build-evidence.json"
EXPECTED_SHEETS = ["Inputs", "Data", "Calculations", "Dashboard", "QA", "Guide"]
PORTFOLIO_IMAGES = [
    ROOT / "portfolio" / "01-cover-kpi-command-center.png",
    ROOT / "portfolio" / "02-executive-dashboard.png",
    ROOT / "portfolio" / "03-formula-data-model.png",
    ROOT / "portfolio" / "04-controls-and-qa.png",
    ROOT / "portfolio" / "05-delivery-and-guide.png",
]
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


failures = []


def check(condition, message):
    if not condition:
        failures.append(message)


def load_json(path):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as error:
        failures.append(f"cannot read {path.relative_to(ROOT)}: {error}")
        return {}


def png_dimensions(path):
    try:
        header = path.read_bytes()[:24]
    except OSError as error:
        failures.append(f"cannot read {path.relative_to(ROOT)}: {error}")
        return None
    if len(header) != 24 or header[:8] != b"\x89PNG\r\n\x1a\n" or header[12:16] != b"IHDR":
        failures.append(f"invalid PNG header: {path.relative_to(ROOT)}")
        return None
    return struct.unpack(">II", header[16:24])


summary = load_json(SUMMARY)
build_evidence = load_json(BUILD_EVIDENCE)

try:
    workbook_bytes = WORKBOOK.read_bytes()
except OSError as error:
    failures.append(f"cannot read {WORKBOOK.relative_to(ROOT)}: {error}")
    workbook_bytes = b""

workbook_sha256 = hashlib.sha256(workbook_bytes).hexdigest() if workbook_bytes else ""
check(summary.get("allChecksPass") is True, "verification summary is not a passing release")
check(summary.get("sha256") == workbook_sha256, "verification summary hash does not match workbook")
check(summary.get("fileSizeBytes") == len(workbook_bytes), "verification summary size does not match workbook")
check(summary.get("sheets") == EXPECTED_SHEETS, "verification summary sheet contract changed")
check(summary.get("qaPassCount") == 12, "verification summary must report 12 passing QA checks")
check(summary.get("nativeChartCount") == 2, "verification summary must report two native charts")
check(summary.get("metrics", {}).get("sourceRows") == 192, "verification summary source-row count changed")
check(summary.get("metrics", {}).get("orders") == 188, "verification summary order count changed")

build_workbook = build_evidence.get("workbook", {})
check(build_workbook.get("sha256") == workbook_sha256, "build evidence hash does not match workbook")
check(build_workbook.get("bytes") == len(workbook_bytes), "build evidence size does not match workbook")
check(build_evidence.get("sheets") == EXPECTED_SHEETS, "build evidence sheet contract changed")
check(build_evidence.get("syntheticRows") == 192, "build evidence source-row count changed")
check(build_evidence.get("nativeCharts") == 2, "build evidence chart count changed")
check(build_evidence.get("qaChecks") == 12, "build evidence QA count changed")

sheet_names = []
formula_count = 0
chart_entries = []
external_relationships = []
archive_entries = 0

if workbook_bytes:
    try:
        with zipfile.ZipFile(WORKBOOK) as archive:
            names = archive.namelist()
            archive_entries = len(names)
            check(archive.testzip() is None, "workbook ZIP contains a corrupt entry")
            for info in archive.infolist():
                posix = PurePosixPath(info.filename)
                check(not posix.is_absolute() and ".." not in posix.parts,
                      f"unsafe workbook archive path: {info.filename}")
                check(not (info.flag_bits & 0x1), f"encrypted workbook entry: {info.filename}")

            required_entries = {
                "[Content_Types].xml",
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
                "xl/styles.xml",
                *{f"xl/worksheets/sheet{index}.xml" for index in range(1, 7)},
            }
            check(required_entries.issubset(names), "workbook is missing required Open XML parts")
            check(not any(name.startswith("xl/externalLinks/") for name in names),
                  "workbook contains external-link parts")
            check(not any(name.endswith("vbaProject.bin") for name in names),
                  "workbook contains a VBA project")

            workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
            sheet_names = [
                sheet.attrib["name"]
                for sheet in workbook_xml.findall(f".//{{{MAIN_NS}}}sheet")
            ]
            check(sheet_names == EXPECTED_SHEETS, "workbook worksheet order or names changed")

            worksheet_entries = [
                name for name in names
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
            ]
            for name in worksheet_entries:
                xml_root = ET.fromstring(archive.read(name))
                formula_count += len(xml_root.findall(f".//{{{MAIN_NS}}}f"))
            check(formula_count >= 2_800, "workbook formula coverage fell below the release floor")

            chart_entries = [
                name for name in names
                if name.startswith("xl/drawings/charts/chart") and name.endswith(".xml")
            ]
            check(len(chart_entries) == 2, "workbook must contain exactly two native chart parts")

            for name in names:
                if not name.endswith(".rels"):
                    continue
                rel_root = ET.fromstring(archive.read(name))
                for relation in rel_root.findall(f".//{{{REL_NS}}}Relationship"):
                    if relation.attrib.get("TargetMode") == "External":
                        external_relationships.append({"part": name, "target": relation.attrib.get("Target")})
            check(not external_relationships, "workbook contains external relationships")

            broken_tokens = (b"#REF!", b"#DIV/0!", b"#VALUE!", b"#NAME?", b"#N/A")
            for name in names:
                if name.endswith(".xml"):
                    payload = archive.read(name)
                    check(not any(token in payload for token in broken_tokens),
                          f"formula-error token found in {name}")
    except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError) as error:
        failures.append(f"cannot validate workbook package: {error}")

portfolio_dimensions = {}
for image in PORTFOLIO_IMAGES:
    dimensions = png_dimensions(image)
    if dimensions:
        portfolio_dimensions[image.name] = list(dimensions)
        check(dimensions == (1000, 750), f"portfolio image must be 1000x750: {image.name}")

check((ROOT / "README.md").is_file(), "README.md is missing")
check((ROOT / "LICENSE").is_file(), "LICENSE is missing")

result = {
    "pass": not failures,
    "workbookSha256": workbook_sha256,
    "workbookBytes": len(workbook_bytes),
    "archiveEntries": archive_entries,
    "sheets": sheet_names,
    "formulaCells": formula_count,
    "nativeChartParts": len(chart_entries),
    "externalRelationships": len(external_relationships),
    "portfolioImages": portfolio_dimensions,
    "failures": failures,
}
print(json.dumps(result, indent=2))
if failures:
    sys.exit(1)
