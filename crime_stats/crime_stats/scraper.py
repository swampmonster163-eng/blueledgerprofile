
import io
import json
import re
import sys
from pathlib import Path
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup


# ============================================================
# BLUE LEDGER - NYPD CRIME STATISTICS SCRAPER
# ============================================================

SOURCE_URL = (
    "https://www.nyc.gov/site/nypd/stats/crime-statistics/"
    "borough-and-precinct-crime-stats.page"
)

OUTPUT_DIR = Path(__file__).resolve().parent / "files"
MANIFEST_FILE = OUTPUT_DIR / ".scraper-manifest.json"

HEADERS = {
    "User-Agent": "BlueLedgerCrimeStatsScraper/1.0 "
                  "(GitHub Actions; public NYPD statistics)"
}

TIMEOUT = 60


def safe_filename(value):
    """Convert a report or worksheet name into a safe filename."""

    value = str(value).strip()
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value)
    value = re.sub(r"\s+", " ", value)
    value = value.strip(" .")

    return value or "unnamed"


def allowed_url(url):
    """Only accept Excel files hosted on official NYC domains."""

    hostname = (urlparse(url).hostname or "").lower()

    return (
        hostname == "nyc.gov"
        or hostname.endswith(".nyc.gov")
    )


def get_excel_links(session):
    """Find all Excel download links on the NYPD statistics page."""

    print("Reading NYPD crime statistics page...")

    response = session.get(
        SOURCE_URL,
        timeout=TIMEOUT
    )
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    links = {}

    for anchor in soup.find_all("a", href=True):

        label = anchor.get_text(" ", strip=True)

        if not re.search(r"\bExcel\b", label, re.I):
            continue

        url = urljoin(SOURCE_URL, anchor["href"])

        if not allowed_url(url):
            print(f"Skipping non-NYC download: {url}")
            continue

        name = re.sub(
            r"\s*\(?Excel\)?\s*$",
            "",
            label,
            flags=re.I
        ).strip()

        if not name:
            name = Path(urlparse(url).path).stem

        links[url] = name

    print(f"Found {len(links)} Excel reports.")

    return links


def download_workbook(session, url):
    """Download an Excel workbook into memory."""

    response = session.get(
        url,
        timeout=TIMEOUT
    )
    response.raise_for_status()

    if not response.content:
        raise ValueError("Downloaded file is empty.")

    if not allowed_url(response.url):
        raise ValueError("Download redirected outside NYC domains.")

    return io.BytesIO(response.content)


def convert_workbook(session, name, url):
    """Convert every worksheet in an Excel workbook into CSV files."""

    print(f"\nDownloading: {name}")

    workbook_data = download_workbook(session, url)

    excel = pd.ExcelFile(workbook_data, engine="openpyxl")

    generated_files = []

    multiple_sheets = len(excel.sheet_names) > 1

    for sheet_name in excel.sheet_names:

        print(f"  Processing worksheet: {sheet_name}")

        workbook_data.seek(0)

        df = pd.read_excel(
            workbook_data,
            sheet_name=sheet_name,
            dtype=object,
            engine="openpyxl"
        )

        base_name = safe_filename(name)

        if multiple_sheets:
            filename = (
                f"{base_name}__{safe_filename(sheet_name)}.csv"
            )
        else:
            filename = f"{base_name}.csv"

        output_path = OUTPUT_DIR / filename

        df.to_csv(
            output_path,
            index=False,
            encoding="utf-8-sig"
        )

        generated_files.append(filename)

        print(
            f"  Saved: {filename} "
            f"({len(df):,} rows, {len(df.columns):,} columns)"
        )

    return generated_files


def cleanup_old_files(current_files):
    """Remove previously generated CSVs no longer on the source page."""

    previous_files = set()

    if MANIFEST_FILE.exists():
        try:
            previous_files = set(
                json.loads(MANIFEST_FILE.read_text(encoding="utf-8"))
            )
        except (ValueError, OSError):
            print("Warning: Previous manifest could not be read.")

    current_files = set(current_files)

    for filename in previous_files - current_files:

        old_path = OUTPUT_DIR / filename

        if old_path.parent == OUTPUT_DIR and old_path.is_file():
            old_path.unlink()
            print(f"Removed obsolete generated file: {filename}")

    MANIFEST_FILE.write_text(
        json.dumps(sorted(current_files), indent=2),
        encoding="utf-8"
    )


def main():

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    session = requests.Session()
    session.headers.update(HEADERS)

    links = get_excel_links(session)

    if not links:
        raise RuntimeError(
            "No Excel download links were found. "
            "The NYPD page may have changed."
        )

    successful_files = []
    failures = []

    for url, name in links.items():

        try:
            files = convert_workbook(
                session,
                name,
                url
            )

            successful_files.extend(files)

        except Exception as error:

            print(f"ERROR processing {name}: {error}")

            failures.append({
                "name": name,
                "url": url,
                "error": str(error)
            })

    # Only clean up obsolete files after every workbook succeeds.
    # This prevents incomplete downloads from deleting existing data.

    if failures:
        print("\nSome reports could not be processed:")

        for failure in failures:
            print(
                f"- {failure['name']}: {failure['error']}"
            )

        raise RuntimeError(
            f"{len(failures)} of {len(links)} reports failed. "
            "Existing CSV files have been preserved."
        )

    cleanup_old_files(successful_files)

    print("\n========================================")
    print("BLUE LEDGER CRIME SCRAPER COMPLETE")
    print("========================================")
    print(f"Excel reports processed: {len(links)}")
    print(f"CSV files generated: {len(successful_files)}")
    print(f"Output directory: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
