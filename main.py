"""
JPBIRPB — Japan Post Bank Balance of JGB (by Remaining Time to Maturity)
Dataset:   JPBIRPB
Source:    https://www.jp-bank.japanpost.jp/en/ir/financial/en_ir_fnc_presentation.html
Data:      6 maturity-bucket balances of Japanese Government Bonds (JPY bn)
Frequency: Quarterly (YYYY-QX)

Usage:
    python main.py         # latest data from most recent Investors Meeting PDF
    python main.py --all   # backfill from all IR Presentation + Supplementary PDFs
"""

import argparse
import io
import logging
import os
import re
import zipfile
from datetime import datetime

import openpyxl
import pandas as pd
import pdfplumber
import requests
from bs4 import BeautifulSoup

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

# ─── Configuration ─────────────────────────────────────────────────────────────
DATASET_CODE      = "JPBIRPB"
OUTPUT_PREFIX     = "JPBIRPB"
BASE_URL          = "https://www.jp-bank.japanpost.jp"
PRESENTATIONS_URL = f"{BASE_URL}/en/ir/financial/en_ir_fnc_presentation.html"
OUTPUT_DIR        = "output"
TIMEOUT           = 60

HEADERS = {"User-Agent": "Mozilla/5.0"}

# Column headers taken from reference file JPBIRPB_DATA_20260218 - Sheet1.csv
COLUMN_HEADERS = {
    "codes": [
        None,
        "JPBIRPB.BALANCEJPNGOVTBOND.OVER10YEARS.Q",
        "JPBIRPB.BALANCEJPNGOVTBOND.MORETHAN7TO10YEARS.Q",
        "JPBIRPB.BALANCEJPNGOVTBOND.MORETHAN5TO7YEARS.Q",
        "JPBIRPB.BALANCEJPNGOVTBOND.MORETHAN3TO5YEARS.Q",
        "JPBIRPB.BALANCEJPNGOVTBOND.MORETHAN1TO3YEARS.Q",
        "JPBIRPB.BALANCEJPNGOVTBOND.1YEARORLESS.Q",
    ],
    "descriptions": [
        None,
        "Balance of Japanese Government Bonds, Over 10 years",
        "Balance of Japanese Government Bonds, More than 7 years to 10 years",
        "Balance of Japanese Government Bonds, More than 5 years to 7 years",
        "Balance of Japanese Government Bonds, More than 3 years to 5 years",
        "Balance of Japanese Government Bonds, More than 1 year to 3 years",
        "Balance of Japanese Government Bonds, 1 year or less",
    ],
}

# Number of data columns (6 maturity buckets)
NUM_BUCKETS = 6

# ─── Period helpers ─────────────────────────────────────────────────────────────
MONTH_ABBREV = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
    "january": 1, "february": 2, "march": 3, "april": 4,
    "june": 6, "july": 7, "august": 8, "september": 9,
    "october": 10, "november": 11, "december": 12,
}
MONTH_TO_QUARTER = {3: 1, 6: 2, 9: 3, 12: 4}


def _parse_period(date_str: str):
    """
    Convert date string → YYYY-QX.
    Accepts: 'Sep. 30, 2025', 'June 30, 2025', 'Mar. 31, 2024', etc.
    Returns None on failure.
    """
    if not date_str:
        return None
    m = re.match(r"([A-Za-z]+)\.?\s+\d{1,2},\s*(\d{4})", date_str.strip())
    if not m:
        return None
    month_num = MONTH_ABBREV.get(m.group(1).lower())
    if not month_num:
        return None
    quarter = MONTH_TO_QUARTER.get(month_num)
    if not quarter:
        log.warning(f"[WARN] Non-quarter-end month in date: '{date_str}'")
        return None
    return f"{m.group(2)}-Q{quarter}"


def _parse_value(val_str: str) -> float:
    return float(val_str.replace(",", "").strip())


# ─── Network ────────────────────────────────────────────────────────────────────
def _fetch_pdf(url: str) -> bytes:
    r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
    r.raise_for_status()
    return r.content


def _fetch_presentations_page() -> BeautifulSoup:
    r = requests.get(PRESENTATIONS_URL, headers=HEADERS, timeout=TIMEOUT)
    r.raise_for_status()
    return BeautifulSoup(r.text, "html.parser")


def _get_pdf_links(soup: BeautifulSoup) -> list:
    """Return list of (link_text, absolute_url) for all PDF links."""
    links = []
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if ".pdf" not in href.lower():
            continue
        text = a.get_text(strip=True)
        url = href if href.startswith("http") else BASE_URL + href
        links.append((text, url))
    return links


# ─── PDF extraction ─────────────────────────────────────────────────────────────
def _extract_jgb_chart(pdf_bytes: bytes):
    """
    Extract JGB maturity breakdown from the 'Balance of JGBs Based on the
    Remaining Time to Maturity' chart page.

    The chart appears in:
      - Investors Meeting PDFs (H1 and FY data)
      - [Reference] Supplementary Materials PDFs (Q1 Three Months, Q3 Nine Months)

    Returns (period_str, [over10, 7to10, 5to7, 3to5, 1to3, 1orless]) or None.

    Extraction strategy:
    1. Identify the chart page by "Remaining Time" in text.
    2. Extract date from "As of [Month]. DD, YYYY" (with or without parentheses).
    3. Isolate the section between the total balance line and "Held-to-maturity:".
    4. Within that section, after stripping bracket content, find the first 6 numbers
       that are > 100 and contain a comma or decimal point — these are the 6 maturity
       buckets in order: Over 10Y, 7-10Y, 5-7Y, 3-5Y, 1-3Y, 1Y or less.

    This approach handles all observed PDF layout variants, including cases where the
    bucket value and its change indicator are on separate lines with y-axis labels
    (integers 0-100) interspersed.
    """
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""

            # Identify the JGB chart page
            if "Remaining Time" not in text:
                continue

            # ── Date ────────────────────────────────────────────────────────────
            # Case-insensitive: "As of Sep. 30, 2025" or "as of Dec. 31, 2022"
            m_date = re.search(
                r"[Aa]s of ([A-Za-z]+\.?\s+\d{1,2},\s*\d{4})",
                text
            )
            if not m_date:
                log.warning("[WARN] JGB chart page found but no 'as of ...' date.")
                continue

            period = _parse_period(m_date.group(1))
            if not period:
                continue

            # ── 6 maturity bucket values — try chart format first ─────────────
            buckets = _extract_bucket_values_chart(text)

            # ── Fallback: table format (older PDFs, no brackets) ──────────────
            if len(buckets) < NUM_BUCKETS:
                log.info(
                    f"  Chart extraction yielded {len(buckets)} buckets for {period}; "
                    f"trying table format."
                )
                buckets = _extract_bucket_values_table(text)

            if len(buckets) < NUM_BUCKETS:
                log.warning(
                    f"[WARN] Only {len(buckets)} bucket values found for {period} "
                    f"(expected {NUM_BUCKETS}). Skipping."
                )
                continue

            log.info(f"  Period: {period} | Buckets: {buckets}")
            return period, buckets[:NUM_BUCKETS]

    return None


def _extract_bucket_values_chart(text: str) -> list:
    """
    Extract buckets from newer-format chart pages (2024+).

    Isolates the section between the total balance line and "Held-to-maturity:",
    strips bracket content (change indicators like "[(318.9)]"), then collects the
    first 6 numbers > 100 that have a comma or decimal — the 6 maturity buckets.

    Ignores y-axis scale integers (0/20/40/60/80/100) and small historical values.
    """
    # Bound the search region: after total balance line, before Held-to-maturity
    m_start = re.search(
        r"Balance of (?:[Jj]apanese [Gg]overnment [Bb]onds|JGBs)[*\d]*:\s*(?:JPY|¥)\s*[\d,.]+bn",
        text
    )
    m_end = re.search(r"Held-to-maturity:", text)

    if m_start and m_end and m_start.end() < m_end.start():
        section = text[m_start.end():m_end.start()]
    else:
        section = text

    # Strip bracket content so change values like "[(318.9)]" don't pollute
    section_clean = re.sub(r"\[[^\]]*\]", "", section)

    buckets = []
    for n in re.findall(r"\d[\d,]*\.?\d*", section_clean):
        if "," not in n and "." not in n:
            continue   # plain integer — likely y-axis label
        val = _parse_value(n)
        if val > 100:
            buckets.append(val)
        if len(buckets) == NUM_BUCKETS:
            break

    return buckets


def _extract_bucket_values_table(text: str) -> list:
    """
    Extract buckets from older-format table pages (pre-2024 Supplementary / IM PDFs).

    Two observed layout variants — both use label anchors but value placement differs:

    Variant A (value AFTER label, same line):
        Over 10 years 19,761.3
        More than 7 years  [newline]  3,242.0  [newline]  to 10 years
        More than 5 years 1,502.7    to 7 years

    Variant B (value BEFORE "to X years" label):
        More than 7 years  Average Balance
        1,556.3            Ending Balance
        to 10 years

    Strategy: for each maturity band, search a short window around the label anchor
    for the first number that is > 100 and has a comma or decimal.
    """
    # Isolate JGB section: from total balance line to Foreign Bonds section
    # Handles both "JPY X.Xbn" (newer) and "¥X.Xbn" (older) and mixed case
    m_start = re.search(
        r"Balance of Japanese [Gg]overnment [Bb]onds:\s*(?:JPY|¥)\s*[\d,.]+bn",
        text
    )
    m_end = re.search(r"Balance of Foreign [Bb]onds:", text)

    if not m_start:
        return []

    end_pos = m_end.start() if m_end and m_end.start() > m_start.start() else len(text)
    section = text[m_start.end():end_pos]

    # Strip the Held-to-maturity / Available-for-sale parenthetical line that
    # immediately follows the total balance header — its large numbers contaminate
    # the bucket search window for the "Over 10 years" anchor.
    section = re.sub(
        r"\([^)]*Held-to-maturity[^)]*\)",
        "",
        section
    )

    # Each anchor marks where to begin searching for the bucket value.
    # We search 150 chars around the anchor for the first qualifying number.
    # "1year" (no space) is an older PDF variant of "1 year or less".
    MATURITY_ANCHORS = [
        "Over 10 years",
        "to 10 years",           # after "More than 7 years"
        "to 7 years",            # after "More than 5 years"
        "to 5 years",            # after "More than 3 years"
        "to 3 years",            # after "More than 1 year"
        r"1\s*year or less",     # handles both "1 year" and "1year"
    ]

    buckets = []
    for anchor in MATURITY_ANCHORS:
        # Anchors starting with r"1\s*..." are already regex; others are literals
        pattern = anchor if anchor.startswith("1\\s") else re.escape(anchor)
        m = re.search(pattern, section)
        if not m:
            log.warning(f"[WARN] Table anchor not found: '{anchor}'")
            break
        # Search ±150 chars around the anchor position for a qualifying number
        window_start = max(0, m.start() - 150)
        window_end = min(len(section), m.end() + 150)
        window = section[window_start:window_end]
        candidates = re.findall(r"\d[\d,]*\.?\d*", window)
        found = None
        for n in candidates:
            if "," not in n and "." not in n:
                continue
            val = _parse_value(n)
            if val > 100:
                found = val
                break
        if found is not None:
            buckets.append(found)
        else:
            log.warning(f"[WARN] No bucket value found near anchor '{anchor}'")
            break

    return buckets


# ─── Output ─────────────────────────────────────────────────────────────────────
def _save_data(records: dict, today_str: str) -> str:
    """Write DATA .xlsx. records = {period: [b1, b2, b3, b4, b5, b6]}"""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_DATA_{today_str}.xlsx")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Row 0 — codes, Row 1 — descriptions
    ws.append(COLUMN_HEADERS["codes"])
    ws.append(COLUMN_HEADERS["descriptions"])

    # Data rows sorted by period
    for period in sorted(records.keys()):
        ws.append([period] + records[period])

    # Comma number format on all value cells (cols 2+, rows 3+)
    for row in ws.iter_rows(min_row=3, min_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.##"

    wb.save(filepath)
    log.info(f"DATA saved: {filepath}  ({len(records)} records)")
    return filepath


def _save_metadata(today_str: str) -> str:
    """Write META .xlsx."""
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filepath = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_META_{today_str}.xlsx")

    meta_rows = []
    for code, desc in zip(
        COLUMN_HEADERS["codes"][1:],
        COLUMN_HEADERS["descriptions"][1:]
    ):
        meta_rows.append({
            "CODE":              code,
            "DESCRIPTION":       desc,
            "FREQUENCY":         "Quarterly",
            "UNIT":              "JPY bn",
            "SOURCE_NAME":       "Japan Post Bank (JPB)",
            "SOURCE_URL":        PRESENTATIONS_URL,
            "DATASET":           DATASET_CODE,
            "NEXT_RELEASE_DATE": "",   # update after each release
        })

    pd.DataFrame(meta_rows).to_excel(filepath, index=False)
    log.info(f"META saved: {filepath}")
    return filepath


def _create_zip(data_path: str, meta_path: str, today_str: str) -> str:
    """Package both files into a .ZIP."""
    zip_path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_{today_str}.ZIP")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(data_path, os.path.basename(data_path))
        zf.write(meta_path, os.path.basename(meta_path))
    log.info(f"ZIP created: {zip_path}")
    return zip_path


# ─── PDF source selection ────────────────────────────────────────────────────────
def _is_investors_meeting(text: str) -> bool:
    """True if the link text indicates an Investors Meeting / IR Presentation PDF."""
    return (
        "Investors Meeting" in text
        or "Results for the Six Months" in text
        or "Results for the Fiscal Year" in text
    )


def _is_supplementary(text: str) -> bool:
    """
    True if the link text indicates a quarterly Supplementary Materials PDF
    (Q1 Three Months or Q3 Nine Months) that contains the JGB chart.
    """
    return (
        "Supplementary Materials" in text
        and ("Three Months" in text or "Nine Months" in text)
    )


# ─── Orchestration ──────────────────────────────────────────────────────────────
def scrape(backfill: bool = False):
    today_str = datetime.now().strftime("%Y%m%d")
    log.info(f"Fetching presentations page: {PRESENTATIONS_URL}")
    soup = _fetch_presentations_page()
    pdf_links = _get_pdf_links(soup)

    records: dict = {}   # {period_str: [bucket1, ..., bucket6]}

    if not backfill:
        # ── Latest run: walk candidates top-to-bottom (page is reverse-chron)
        # and use the first PDF that yields a valid JGB chart extraction.
        # This ensures we always get the most recently published data, whether
        # it came from an Investors Meeting or a Supplementary Materials PDF.
        candidates = [
            (text, url) for text, url in pdf_links
            if _is_investors_meeting(text) or _is_supplementary(text)
        ]
        if not candidates:
            log.error("[ERROR] Could not find any candidate PDF links.")
            return

        result = None
        for text, url in candidates:
            log.info(f"Trying: {text[:80]}")
            try:
                pdf_bytes = _fetch_pdf(url)
                result = _extract_jgb_chart(pdf_bytes)
                if result:
                    break
                log.info("  -> No JGB chart found, trying next candidate.")
            except Exception as e:
                log.warning(f"[WARN] Error fetching {url}: {e}")

        if result:
            period, buckets = result
            records[period] = buckets
        else:
            log.error("[ERROR] Failed to extract JGB chart data from any candidate PDF.")
            # Save debug text from last attempted PDF
            os.makedirs(OUTPUT_DIR, exist_ok=True)
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                debug = "\n".join(p.extract_text() or "" for p in pdf.pages[:15])
            path = os.path.join(OUTPUT_DIR, "debug_latest.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write(debug)
            log.info(f"[DEBUG] Saved first 15 pages to {path}")
            return

    else:
        # ── Backfill: collect the 2 most recent quarters only ────────────────
        # Page is reverse-chronological; walk candidates until 2 periods found.
        targets = [
            (text, url) for text, url in pdf_links
            if _is_investors_meeting(text) or _is_supplementary(text)
        ]
        log.info(f"Found {len(targets)} candidates; collecting last 2 quarters")

        for text, url in targets:
            if len(records) >= 2:
                break
            log.info(f"Processing: {text[:80]}")
            try:
                pdf_bytes = _fetch_pdf(url)
                result = _extract_jgb_chart(pdf_bytes)
                if result:
                    period, buckets = result
                    if period not in records:
                        records[period] = buckets
                    else:
                        log.info(f"  -> {period} already recorded, skipping")
                else:
                    log.info(f"  -> No JGB chart found, skipping.")
            except Exception as e:
                log.warning(f"[WARN] Error processing {url}: {e}")

    if not records:
        log.error("[ERROR] No data collected. Aborting.")
        return

    data_path = _save_data(records, today_str)
    meta_path = _save_metadata(today_str)
    _create_zip(data_path, meta_path, today_str)
    log.info("Done.")


def main():
    parser = argparse.ArgumentParser(
        description="JPBIRPB — Japan Post Bank JGB Balance by Maturity"
    )
    parser.add_argument(
        "--all", action="store_true",
        help="Backfill all history from IR Presentation + Supplementary PDFs"
    )
    args = parser.parse_args()
    scrape(backfill=args.all)


if __name__ == "__main__":
    main()
