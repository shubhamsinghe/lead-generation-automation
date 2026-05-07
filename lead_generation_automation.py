"""Simple lead generation automation.

Collects organization data from the public Hipolabs Universities API, cleans it,
generates a basic outreach email pattern, and exports the results to Excel.
"""

from __future__ import annotations

import argparse
import json
import re
import time
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from xml.sax.saxutils import escape


API_URL = "http://universities.hipolabs.com/search"
DEFAULT_COUNTRY = "India"
DEFAULT_LIMIT = 30


@dataclass(frozen=True)
class Lead:
    name: str
    email: str
    website: str
    location: str
    domain: str
    email_type: str
    source: str


def fetch_public_dataset(country: str) -> list[dict]:
    """Fetch organization records from a public no-auth API."""
    query = urlencode({"country": country})
    url = f"{API_URL}?{query}"
    request = Request(url, headers={"User-Agent": "LeadAutomationAssignment/1.0"})

    try:
        with urlopen(request, timeout=30) as response:
            payload = response.read().decode("utf-8")
    except HTTPError as exc:
        raise RuntimeError(f"API returned HTTP {exc.code}: {exc.reason}") from exc
    except URLError as exc:
        raise RuntimeError(f"Could not reach public dataset API: {exc.reason}") from exc

    data = json.loads(payload)
    if not isinstance(data, list):
        raise RuntimeError("Unexpected API response format; expected a list.")
    return data


def first_text(value: object) -> str:
    if isinstance(value, list):
        for item in value:
            cleaned = clean_text(str(item))
            if cleaned:
                return cleaned
        return ""
    return clean_text(str(value or ""))


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def normalize_website_url(url: str) -> str:
    url = clean_text(url)
    if not url or url == "Not available":
        return "Not available"
    if url.startswith("http://"):
        return "https://" + url.removeprefix("http://")
    if not url.startswith("https://"):
        return f"https://{url}"
    return url


def website_domain(website: str) -> str:
    website = clean_text(website).lower()
    website = re.sub(r"^https?://", "", website)
    website = website.split("/")[0].removeprefix("www.")
    return website


def normalize_domain(api_domain: str, website: str) -> str:
    website_based_domain = website_domain(website)
    if website_based_domain:
        return website_based_domain

    candidate = clean_text(api_domain).lower()
    return candidate.removeprefix("www.")


def generate_email(domain: str) -> tuple[str, str]:
    """Bonus feature: generate a likely public inbox from the website domain."""
    if not domain or "." not in domain:
        return "Not available", "Missing domain"
    return f"info@{domain}", "Generated from website domain"


def build_location(record: dict) -> str:
    state = first_text(record.get("state-province") or record.get("state_province"))
    country = first_text(record.get("country"))
    parts = [part for part in (state, country) if part]
    return ", ".join(parts) if parts else "Not available"


def normalize_records(records: Iterable[dict], limit: int) -> list[Lead]:
    leads: list[Lead] = []
    seen: set[tuple[str, str]] = set()

    for record in records:
        name = clean_text(str(record.get("name") or ""))
        website = normalize_website_url(first_text(record.get("web_pages")))
        domain = normalize_domain(first_text(record.get("domains")), website)
        location = build_location(record)

        if not name:
            continue

        dedupe_key = (name.lower(), domain.lower())
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        email, email_type = generate_email(domain)

        leads.append(
            Lead(
                name=name,
                email=email,
                website=website,
                location=location,
                domain=domain or "Not available",
                email_type=email_type,
                source="Hipolabs Universities API",
            )
        )

        if len(leads) >= limit:
            break

    return leads


def cell_reference(row_index: int, column_index: int) -> str:
    column = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        column = chr(65 + remainder) + column
    return f"{column}{row_index}"


def worksheet_xml(rows: list[list[str]]) -> str:
    row_nodes: list[str] = []
    for row_number, row in enumerate(rows, start=1):
        cells = []
        for column_number, value in enumerate(row, start=1):
            reference = cell_reference(row_number, column_number)
            safe_value = escape(value)
            cells.append(
                f'<c r="{reference}" t="inlineStr"><is><t>{safe_value}</t></is></c>'
            )
        row_nodes.append(f'<row r="{row_number}">{"".join(cells)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<cols>'
        '<col min="1" max="1" width="38" customWidth="1"/>'
        '<col min="2" max="2" width="28" customWidth="1"/>'
        '<col min="3" max="3" width="40" customWidth="1"/>'
        '<col min="4" max="4" width="24" customWidth="1"/>'
        '<col min="5" max="5" width="24" customWidth="1"/>'
        '<col min="6" max="6" width="30" customWidth="1"/>'
        '<col min="7" max="7" width="26" customWidth="1"/>'
        "</cols>"
        f'<sheetData>{"".join(row_nodes)}</sheetData>'
        "</worksheet>"
    )


def write_excel(leads: list[Lead], output_path: Path) -> Path:
    """Write a minimal valid .xlsx file without third-party packages."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    rows = [
        ["Name", "Email", "Website", "Location", "Domain", "Email Source", "Source"]
    ]
    rows.extend(
        [
            [
                lead.name,
                lead.email,
                lead.website,
                lead.location,
                lead.domain,
                lead.email_type,
                lead.source,
            ]
            for lead in leads
        ]
    )

    created_at = datetime.now(timezone.utc).replace(microsecond=0).isoformat()

    files = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            "</Relationships>"
        ),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Leads" sheetId="1" r:id="rId1"/></sheets>'
            "</workbook>"
        ),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>"
        ),
        "xl/styles.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            "</styleSheet>"
        ),
        "xl/worksheets/sheet1.xml": worksheet_xml(rows),
        "docProps/core.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            "<dc:creator>Lead Generation Automation</dc:creator>"
            "<cp:lastModifiedBy>Lead Generation Automation</cp:lastModifiedBy>"
            f'<dcterms:created xsi:type="dcterms:W3CDTF">{created_at}</dcterms:created>'
            f'<dcterms:modified xsi:type="dcterms:W3CDTF">{created_at}</dcterms:modified>'
            "</cp:coreProperties>"
        ),
        "docProps/app.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            "<Application>Python</Application>"
            "</Properties>"
        ),
    }

    temp_path = output_path.with_suffix(".tmp")
    try:
        with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for filename, content in files.items():
                archive.writestr(filename, content)
        temp_path.replace(output_path)
        return output_path
    except PermissionError as exc:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback_path = output_path.with_name(
            f"{output_path.stem}_{timestamp}{output_path.suffix}"
        )
        try:
            temp_path.replace(fallback_path)
            print(
                f"{output_path} is locked, so the file was saved as "
                f"{fallback_path} instead."
            )
            return fallback_path
        except PermissionError:
            raise RuntimeError(
                f"Could not write {output_path}. Close the Excel file if it is open, "
                "then run the script again."
            ) from exc
    finally:
        if temp_path.exists():
            temp_path.unlink()


def run_once(country: str, limit: int, output_path: Path) -> tuple[list[Lead], Path]:
    raw_records = fetch_public_dataset(country)
    leads = normalize_records(raw_records, limit)
    if len(leads) < 20:
        raise RuntimeError(
            f"Only {len(leads)} clean leads found for {country}; choose another country."
        )
    actual_output_path = write_excel(leads, output_path)
    return leads, actual_output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Collect and organize lead data.")
    parser.add_argument("--country", default=DEFAULT_COUNTRY, help="Country to query.")
    parser.add_argument("--limit", type=int, default=DEFAULT_LIMIT, help="Number of leads.")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output/leads.xlsx"),
        help="Excel output path.",
    )
    parser.add_argument(
        "--schedule-daily",
        action="store_true",
        help="Bonus trigger: rerun once every 24 hours until stopped.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if args.limit < 20:
        raise SystemExit("Please request at least 20 leads for the assignment.")

    while True:
        leads, actual_output_path = run_once(args.country, args.limit, args.output)
        print(f"Saved {len(leads)} cleaned leads to {actual_output_path}")

        if not args.schedule_daily:
            break

        print("Daily schedule enabled. Next run in 24 hours. Press Ctrl+C to stop.")
        time.sleep(24 * 60 * 60)


if __name__ == "__main__":
    main()
