#!/usr/bin/env python3
"""
FDA Drug Lookup -> Excel exporter

Takes a drug name as input and writes one row per brand to an Excel file,
with columns: Drug Name | Brand | Innovator | NDA Number | NDA Approval Date |
Indication | Summary Review PDF | Label PDF | Dosage | Date of Submission |
PDUFA Goal Date

Data sources (both are openFDA endpoints, no API key required for light use):
- Drugs@FDA endpoint (https://api.fda.gov/drug/drugsfda.json)
    -> gives brand names, sponsor (innovator), application number, and the
       original NDA/ANDA approval date (from the submission history).
- Drug Label endpoint (https://api.fda.gov/drug/label.json)
    -> gives the indication text (best-effort, looked up once per drug name).

Usage:
    python fda_drug_lookup.py
    python fda_drug_lookup.py "semaglutide"
    python fda_drug_lookup.py "semaglutide" --limit 100 --output semaglutide.xlsx
    python fda_drug_lookup.py "semaglutide" --download-reviews

Optional --download-reviews step:
    For each NDA/ANDA found, this looks up the application's page on the
    public Drugs@FDA site (accessdata.fda.gov), finds the 'Review' link
    (a link ending in TOC.html/TOC.cfm) for the original approval, and
    downloads the Summary Review PDF (falling back to the Multidiscipline/
    Integrated Review, which replaced the standalone Summary Review
    document for many newer applications). It also finds the 'Label
    (PDF)' link in the same ORIG-1 row and downloads that PDF directly
    (unlike the Review link, the Label link usually points straight at
    a PDF rather than a TOC page, so no suffix-guessing is needed there).
    The 'Dosage Forms and Strengths' section is then extracted from the
    first (Highlights) page of that Label PDF into a 'Dosage' column in
    the Excel output.

    FALLBACK -- Approval Letter: many applications (older approvals,
    accelerated-review approvals, and virtually all ANDAs) have no
    published Summary Review package on Drugs@FDA at all. When that
    happens, this script now falls back to downloading the ORIG-1
    Approval Letter PDF instead (found via the same 'Letter' link used
    elsewhere in the Supplements table), and pulls the original
    submission date out of the letter's opening paragraph, which always
    reads roughly like:
        "Please refer to your new drug application (NDA) received
         January 20, 2026, and your amendments, submitted under
         section 505(b)..."
    The date after 'received' becomes the 'Date of Submission' value.
    Approval letters have no PDUFA Goal Date (that's a review-document
    -only field), so that column stays 'N/A' whenever the letter
    fallback is used instead of a real Summary Review.

    Note: ANDAs (generic drug approvals) generally have no published review
    package on Drugs@FDA at all, so this will fall back to the Letter PDF
    for those too when a Letter link is available -- that's a gap in FDA's
    public data for the review document itself, not a script bug.
"""

import io
import os
import re
import sys
import argparse
import contextlib
import traceback
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
import requests
from datetime import datetime
from urllib.parse import urljoin
from openpyxl import Workbook
from openpyxl.styles import Font

try:
    from bs4 import BeautifulSoup
except ImportError:
    BeautifulSoup = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import pytesseract
    # pytesseract is only a thin wrapper -- it calls out to the actual
    # Tesseract OCR program, which is a separate system install (not a
    # pip package). On Windows this is commonly installed but not added
    # to PATH, which produces "tesseract is not installed or it's not in
    # your PATH" even though `pip install pytesseract` succeeded. If
    # that's your situation and you have Tesseract installed, uncomment
    # and adjust the line below instead of editing your system PATH:
    # pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
except ImportError:
    pytesseract = None

try:
    # EasyOCR is a pure pip-installable OCR engine (PyTorch-based) used as
    # the primary OCR backend here specifically so no system binary is
    # required at all -- unlike Tesseract, which needs a separate,
    # non-pip installer, EasyOCR's neural-net weights install and run
    # entirely through `pip install easyocr`. First run downloads the
    # model weights (~100MB) automatically; that requires one working
    # internet connection but no manual setup after that.
    import easyocr
except ImportError:
    easyocr = None

# EasyOCR's Reader loads its models from disk/network the first time it's
# used, which is slow (several seconds) -- create it once and reuse it
# across every OCR call in this script rather than re-loading per page.
_EASYOCR_READER = None


def _get_easyocr_reader():
    global _EASYOCR_READER
    if _EASYOCR_READER is None and easyocr is not None:
        _EASYOCR_READER = easyocr.Reader(["en"], gpu=False, verbose=False)
    return _EASYOCR_READER

try:
    # PyMuPDF renders PDF pages to images entirely in-process (no external
    # binary). This replaces pdf2image, which shells out to the Poppler
    # command-line tools (pdftoppm/pdfinfo) -- a system dependency that
    # `pip install pdf2image` does NOT provide and that isn't installable
    # via pip on its own, which is what caused OCR to fail with "Unable to
    # get page count. Is poppler installed and in PATH?" even though every
    # required Python package was installed correctly.
    import pymupdf
except ImportError:
    pymupdf = None

NUM_WORKERS = 4

DRUGSFDA_URL = "https://api.fda.gov/drug/drugsfda.json"
LABEL_URL = "https://api.fda.gov/drug/label.json"
DAF_OVERVIEW_URL = "https://www.accessdata.fda.gov/scripts/cder/daf/index.cfm"

# accessdata.fda.gov can reject requests with no browser-like User-Agent
BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
}

# The FDA doc-type suffix used for "Summary Review" has changed over the
# years; try the most specific/older name first, then the formats that
# superseded it for newer applications.
SUMMARY_REVIEW_SUFFIXES = ["SumR.pdf", "MultidisciplineR.pdf", "IntegratedR.pdf"]


def fetch_json(url: str, query: str, limit: int):
    """GET helper. Returns (results_list, total_matches_reported_by_api)."""
    params = {"search": query, "limit": min(limit, 1000)}  # 1000 is openFDA's max per request
    try:
        resp = requests.get(url, params=params, timeout=15)
    except requests.RequestException as e:
        print(f"  Request failed for query ({query}): {e}")
        return [], 0

    if resp.status_code == 200:
        data = resp.json()
        results = data.get("results", [])
        total = data.get("meta", {}).get("results", {}).get("total", len(results))
        return results, total
    elif resp.status_code == 404:
        return [], 0
    else:
        print(f"  API returned status {resp.status_code} for query: {query}")
        return [], 0


def search_drugsfda(drug_name: str, limit: int = 100) -> list:
    """
    Query Drugs@FDA for every application containing this active ingredient,
    trying several fields and MERGING the results (deduplicated by
    application_number) rather than stopping at the first field that
    returns a hit.

    Why several fields: 'openfda.*' fields are a computed enrichment layer
    (NDC-matched) and can be missing or inconsistent on some applications
    (newer approvals, tentative-approval-only ANDAs, etc). Relying on a
    single field -- and stopping as soon as ANY result comes back -- is
    exactly what caused earlier runs to silently miss applications.
    'products.active_ingredients.name' is FDA's own submitted data and is
    the most reliable, so it's queried first, but every field is tried and
    combined.
    """
    upper = drug_name.upper()
    field_queries = [
        f'products.active_ingredients.name:"{upper}"',
        f'openfda.substance_name:"{upper}"',
        f'openfda.generic_name:"{drug_name}"',
        f'openfda.brand_name:"{drug_name}"',
    ]

    merged = {}
    for q in field_queries:
        batch, total = fetch_json(DRUGSFDA_URL, q, limit)
        new_apps = 0
        for app in batch:
            app_num = app.get("application_number")
            key = app_num or id(app)
            if key not in merged:
                merged[key] = app
                new_apps += 1
        print(f"  [{q}] -> API reports {total} total match(es), {len(batch)} fetched, {new_apps} new application(s)")
        if total > len(batch):
            print(f"    Note: {total - len(batch)} more match(es) exist for this field than were fetched; "
                  f"re-run with a higher --limit if you need them all.")

    return list(merged.values())


def earliest_original_approval_date(submissions: list) -> str:
    """
    From an application's submission history, find the earliest submission
    with submission_type == 'ORIG' and submission_status == 'AP' (approved).
    That date is the original NDA/ANDA approval date.
    Falls back to the earliest approved submission of any type if no ORIG
    submission is marked approved, and to 'N/A' if nothing usable is found.
    """
    if not submissions:
        return "N/A"

    def fmt(date_str: str) -> str:
        # openFDA dates are YYYYMMDD -> reformat to YYYY-MM-DD
        if date_str and len(date_str) == 8:
            return f"{date_str[0:4]}-{date_str[4:6]}-{date_str[6:8]}"
        return date_str or "N/A"

    orig_approved = [
        s for s in submissions
        if s.get("submission_type") == "ORIG" and s.get("submission_status") == "AP"
        and s.get("submission_status_date")
    ]
    if orig_approved:
        earliest = min(orig_approved, key=lambda s: s["submission_status_date"])
        return fmt(earliest["submission_status_date"])

    any_approved = [
        s for s in submissions
        if s.get("submission_status") == "AP" and s.get("submission_status_date")
    ]
    if any_approved:
        earliest = min(any_approved, key=lambda s: s["submission_status_date"])
        return fmt(earliest["submission_status_date"])

    return "N/A"


def fetch_overview_soup(nda_number: str):
    """
    Fetch and parse the Drugs@FDA 'overview' page for an application
    number. Returns (soup, base_url) on success, or (None, None) on
    failure. Pulled out as its own step (rather than being embedded in
    the original-approval lookup) so the SAME fetched page can also be
    handed to the supplements-by-category lookup below, instead of
    hitting the network twice for the same application.
    """
    if BeautifulSoup is None:
        print("  beautifulsoup4 is required for --download-reviews: "
              "pip install beautifulsoup4 --break-system-packages")
        return None, None

    # openFDA returns application numbers prefixed with the app type, e.g.
    # "NDA213182" or "ANDA078123". Drugs@FDA's own site (accessdata.fda.gov)
    # expects the bare numeric ID only ("213182"), so strip any leading
    # letters before querying it -- passing the prefixed form silently
    # returns a page with no matching rows.
    bare_appl_no = re.sub(r"^[A-Za-z]+", "", nda_number).strip()

    params = {"event": "overview.process", "ApplNo": bare_appl_no}
    try:
        resp = requests.get(DAF_OVERVIEW_URL, params=params, headers=BROWSER_HEADERS, timeout=20)
    except requests.RequestException as e:
        print(f"  Failed to fetch Drugs@FDA overview page for {nda_number}: {e}")
        return None, None

    if resp.status_code != 200:
        print(f"  Drugs@FDA overview page returned status {resp.status_code} for {nda_number}")
        return None, None

    return BeautifulSoup(resp.text, "html.parser"), resp.url


def extract_original_review_and_label_urls(soup, base_url):
    """
    Given an already-fetched Drugs@FDA overview page, return a
    (review_url, label_url, letter_url) tuple for the ORIGINAL approval --
    i.e. the row marked 'ORIG-1' inside the 'Approval Date(s) and History,
    Letters, Labels, Reviews' section. Any element is None if that link
    isn't present in the row.

    letter_url is the ORIG-1 Approval Letter PDF -- captured alongside
    review_url and label_url specifically so find_and_download_documents()
    can fall back to it when no Summary Review package is published for
    this application (common for older approvals, accelerated-review
    approvals, and virtually all ANDAs). Unlike the Review link, the
    Letter link -- like Label -- points directly at a PDF, so no
    suffix-guessing is needed to download it.
    """
    approval_section = soup.find(id="collapseApproval") or soup

    for row in approval_section.find_all("tr"):
        cells = row.find_all("td")
        if not cells:
            continue
        row_text = " ".join(c.get_text(strip=True) for c in cells)
        # Match the whole token "ORIG-1" so we don't also match "ORIG-10",
        # "ORIG-11", etc. (which are later supplements, not the original
        # approval).
        if re.search(r"\bORIG-1\b", row_text):
            review_url = None
            label_url = None
            letter_url = None
            for a in row.find_all("a"):
                link_text = a.get_text(strip=True).lower()
                href = a.get("href")
                if not href:
                    continue
                if review_url is None and link_text.startswith("review"):
                    review_url = urljoin(base_url, href)
                elif label_url is None and link_text.startswith("label"):
                    label_url = urljoin(base_url, href)
                elif letter_url is None and link_text.startswith("letter"):
                    letter_url = urljoin(base_url, href)
            return review_url, label_url, letter_url

    return None, None, None


GENERIC_SUPPLEMENT_LABELS = {"supplement", "n/a", ""}

# Matches "ORIG-1" (any spacing/case) exactly -- the row for the original
# approval itself, which sometimes carries a real 'Supplement Categories or
# Approval Type' value (e.g. 'New Molecular Entity') on the granular
# category table. That row is the original application, not a supplement,
# so it's excluded from every sNDA column (per user request: "Ignore
# ORIG-1 in all the sNDA fields"). Only matches ORIG-1 specifically --
# ORIG-2, ORIG-3, etc. (re-submissions of the original application, not
# supplements) are left alone since they weren't asked about.
ORIG_1_PATTERN = re.compile(r"^\s*ORIG-?\s*1\s*$", re.IGNORECASE)


def _is_orig_1_submission(submission: str) -> bool:
    return bool(ORIG_1_PATTERN.match(submission or ""))


def extract_supplement_category_rows(soup, base_url):
    """
    Scan every table on the Drugs@FDA overview page whose header row
    contains 'Supplement Categories or Approval Type', and collect rows
    that carry a REAL category value.

    Drugs@FDA renders two different tables with that same header: the
    main 'Supplements' table (under 'Approval Date(s) and History...')
    where this column is just the literal word 'Supplement' for every
    row (i.e. no actual category info), and a separate, more granular
    table (under a 'Labels for <application>' section) where this column
    holds the real category, e.g. 'Efficacy-New Indication',
    'Labeling-Package Insert'. Rows whose category is just the generic
    placeholder are skipped so they don't pollute the unique-category
    list with a meaningless 'Supplement' entry.

    Also builds submission-number -> absolute PDF URL maps for both
    Letter and Label links found ANYWHERE on the page (keyed by the
    SUPPL-### submission number). This matters because the granular
    category table often only publishes a Label link for a given
    submission, while the Letter link for that same SUPPL-### lives in
    the main Supplements table -- joining on the submission number lets
    every category row resolve a Letter PDF even when its own table row
    didn't carry one.

    Returns (category_rows, letter_map, label_map) where:
      category_rows: list of dicts {submission, action_date, category}
      letter_map: {submission_number: absolute Letter PDF URL}
      label_map:  {submission_number: absolute Label PDF URL}
    """
    category_rows = []
    letter_map = {}
    label_map = {}

    for table in soup.find_all("table"):
        headers = [h.get_text(strip=True).lower() for h in table.find_all("th")]
        if not any("supplement categories" in h for h in headers):
            continue

        def col_index(*keywords):
            for i, h in enumerate(headers):
                if all(k in h for k in keywords):
                    return i
            return None

        date_idx = col_index("action", "date")
        submission_idx = col_index("submission")
        category_idx = col_index("supplement categories")

        for row in table.find_all("tr"):
            cells = row.find_all("td")
            if not cells:
                continue

            submission = (cells[submission_idx].get_text(strip=True)
                          if submission_idx is not None and submission_idx < len(cells) else "")
            action_date = (cells[date_idx].get_text(strip=True)
                           if date_idx is not None and date_idx < len(cells) else "")
            category = (cells[category_idx].get_text(strip=True)
                        if category_idx is not None and category_idx < len(cells) else "")

            # Collect PDF links from this row regardless of which table
            # it came from -- see docstring above for why.
            for a in row.find_all("a"):
                link_text = a.get_text(strip=True).lower()
                href = a.get("href")
                if not href or not submission:
                    continue
                abs_url = urljoin(base_url, href)
                if link_text.startswith("letter") and submission not in letter_map:
                    letter_map[submission] = abs_url
                elif link_text.startswith("label") and submission not in label_map:
                    label_map[submission] = abs_url

            if (category and category.strip().lower() not in GENERIC_SUPPLEMENT_LABELS
                    and not _is_orig_1_submission(submission)):
                category_rows.append({
                    "submission": submission or "N/A",
                    "action_date": action_date or "N/A",
                    "category": category,
                })

    return category_rows, letter_map, label_map


def download_supplement_letters(nda_number: str, soup, base_url: str, dest_dir: str) -> dict:
    """
    Group every supplement row that has a real 'Supplement Categories or
    Approval Type' value by that category, and for each category download
    the Letter (PDF) for every matching submission (falling back to the
    Label PDF if no Letter link is published for that submission -- a few
    older supplements only have a Label link on file).

    When a category has more than one supplement over the drug's history
    (e.g. several rounds of 'Efficacy-New Indication'), all of them are
    kept, newest first, with values joined by '; ' -- rather than
    silently keeping only the latest and discarding the rest.

    Also extracts each supplement's actual DATE OF SUBMISSION -- as
    opposed to 'approval_date' above, which is the FDA ACTION date (when
    FDA approved/acted on it), not when the sponsor filed it -- from the
    downloaded Letter PDF's opening paragraph. FDA Supplement Approval
    letters open with phrasing like:
        "Please refer to your supplemental new drug application (sNDA)
         dated and received December 17, 2025, and your amendment,
         submitted under section 505(b)..."
    and the date after 'received' is pulled out the same way the ORIG-1
    Approval Letter fallback does it (see extract_submission_date_from_
    letter). This only works when the downloaded document IS a Letter --
    if no Letter link was published for a submission and the Label PDF
    was downloaded instead (see doc_url fallback below), the Label has no
    such phrasing, so submission_date stays 'N/A' for that entry.

    ORIG-1 rows are already excluded upstream in
    extract_supplement_category_rows(), per the request to ignore ORIG-1
    in every sNDA column.

    Every matching PDF is still downloaded to dest_dir as before (a local
    archival copy). But "evidence" holds the ONLINE (accessdata.fda.gov)
    URL of that document, not the local path -- that's what the
    spreadsheet's Evidence column shows and hyperlinks to, so it can be
    opened straight from the source in a browser, while the local copy
    still exists on disk for reference.

    Returns {category: {"snda": "SUPPL-1; SUPPL-2", "approval_date": "date1; date2",
                         "submission_date": "subdate1; subdate2", "evidence": "url1; url2"}}
    """
    category_rows, letter_map, label_map = extract_supplement_category_rows(soup, base_url)

    grouped = {}
    for row in category_rows:
        grouped.setdefault(row["category"], []).append(row)

    def sort_key(r):
        try:
            return datetime.strptime(r["action_date"], "%m/%d/%Y")
        except (ValueError, TypeError):
            return datetime.min

    results = {}
    for category, rows in grouped.items():
        rows = sorted(rows, key=sort_key, reverse=True)

        # Kept strictly parallel (one entry per submission, in the same
        # order) so build_rows()/build_excel() can join them with '; '
        # and have each position across the four lists still refer to the
        # same submission.
        sndas, dates, submission_dates, evidence_urls = [], [], [], []
        for row in rows:
            submission = row["submission"]
            sndas.append(submission)
            dates.append(row["action_date"])

            # Prefer the Letter link (it has the 'received <date>' text
            # needed for submission_date); only fall back to the Label
            # link when no Letter is published for this submission.
            letter_url = letter_map.get(submission)
            doc_url = letter_url or label_map.get(submission)
            is_letter = doc_url is not None and doc_url == letter_url

            if not doc_url:
                evidence_urls.append("N/A")
                submission_dates.append("N/A")
                continue

            safe_category = re.sub(r"[^A-Za-z0-9]+", "_", category).strip("_")
            safe_submission = re.sub(r"[^A-Za-z0-9]+", "_", submission).strip("_")
            dest_path = os.path.join(dest_dir, f"{nda_number}_{safe_category}_{safe_submission}.pdf")
            try:
                resp = requests.get(doc_url, headers=BROWSER_HEADERS, timeout=30)
            except requests.RequestException:
                # doc_url is a real, scraped link (not a filename guess),
                # so it's still shown as evidence even if the download
                # itself hit a transient network error -- the link is
                # still the correct source location.
                evidence_urls.append(doc_url)
                submission_dates.append("N/A")
                continue

            if resp.status_code == 200 and resp.content[:4] == b"%PDF":
                with open(dest_path, "wb") as f:
                    f.write(resp.content)
                abs_path = os.path.abspath(dest_path)
                evidence_urls.append(doc_url)
                if is_letter:
                    letter_dates = extract_submission_date_from_letter(abs_path)
                    submission_dates.append(letter_dates["Date of Submission"])
                else:
                    # Downloaded doc is a Label PDF (no Letter was
                    # published for this submission) -- Labels don't
                    # carry the 'received <date>' phrasing, so there's
                    # nothing to extract.
                    submission_dates.append("N/A")
            else:
                evidence_urls.append(doc_url)
                submission_dates.append("N/A")

        results[category] = {
            "snda": "; ".join(sndas) if sndas else "N/A",
            "approval_date": "; ".join(dates) if dates else "N/A",
            "submission_date": "; ".join(submission_dates) if submission_dates else "N/A",
            "evidence": "; ".join(evidence_urls) if evidence_urls else "N/A",
        }

    return results


def find_and_download_documents(nda_number: str, soup, base_url: str, dest_dir: str) -> dict:
    """
    Resolve and download both the Summary Review PDF and the Label PDF for
    one NDA/ANDA, using an already-fetched overview page. Returns
    {'review': ..., 'review_source': ..., 'label': ...} where:
      - 'review' is either a local absolute file path on success, or a
        short status string on failure. The file itself is always saved
        to disk when a download succeeds -- this is the local archival
        copy.
      - 'review_url' is the actual online (accessdata.fda.gov) URL of
        whichever document was downloaded into 'review' -- the specific
        Summary/Multidiscipline/Integrated Review PDF URL that resolved,
        or the Letter PDF URL on the fallback path. This is what gets
        shown (as a clickable hyperlink) in the spreadsheet's evidence
        column, instead of the local file path, so the person can open
        the source PDF straight from the FDA site. 'N/A' if nothing
        resolved.
      - 'review_source' tells the caller which KIND of document 'review'
        actually is, so main() knows which date-extraction function to
        use: 'summary_review' (the real Summary/Multidiscipline/
        Integrated Review), 'letter' (the Approval Letter, used as a
        fallback), or 'none' (nothing downloaded).
      - 'label' is a local absolute file path or a short status string,
        same as before (the local archival copy).
      - 'label_url' is the online (accessdata.fda.gov) URL of the Label
        PDF, or 'N/A' if no Label link was found on the ORIG-1 row. This
        is what populates the spreadsheet's "Label PDF" column, so the
        cell links straight to the source PDF instead of showing a local
        file path.

    FALLBACK BEHAVIOR: if no Summary Review PDF can be found -- either
    because there's no Review link on the ORIG-1 row at all (typical for
    ANDAs), or because none of the guessed doc-type suffixes resolve to
    an actual PDF -- this now falls back to downloading the ORIG-1
    Approval Letter PDF instead (via the same 'letter_url' captured from
    that row). Every approved application has an approval letter, even
    when it has no published review package, so this fallback recovers a
    usable 'Date of Submission' in many cases where the review-based
    extraction would otherwise leave that field as 'N/A'. There's no
    letter equivalent of 'PDUFA Goal Date', so that field stays 'N/A'
    whenever the letter fallback is used.
    """
    toc_review_url, label_url, letter_url = extract_original_review_and_label_urls(soup, base_url)
    results = {}

    # --- Summary Review PDF (falls back to the Approval Letter PDF) ---
    # The review link points at a TOC page (e.g. .../215256Orig1s000TOC.html);
    # the actual document filename has to be guessed by trying each known
    # doc-type suffix against that shared prefix.
    review_path = None
    resolved_review_url = None
    if toc_review_url:
        prefix = re.sub(r"TOC\.(html|cfm)$", "", toc_review_url, flags=re.IGNORECASE)
        for suffix in SUMMARY_REVIEW_SUFFIXES:
            candidate_url = prefix + suffix
            try:
                resp = requests.get(candidate_url, headers=BROWSER_HEADERS, timeout=30)
            except requests.RequestException:
                continue
            if resp.status_code == 200 and resp.content[:4] == b"%PDF":
                dest_path = os.path.join(dest_dir, f"{nda_number}_{suffix}")
                with open(dest_path, "wb") as f:
                    f.write(resp.content)
                # Absolute path so a later os.path.isfile(result) check --
                # and any standalone re-extraction from this same value --
                # doesn't depend on the process's cwd staying the same as
                # it was at download time.
                review_path = os.path.abspath(dest_path)
                resolved_review_url = candidate_url
                break

    if review_path:
        results["review"] = review_path
        results["review_url"] = resolved_review_url
        results["review_source"] = "summary_review"
    elif letter_url:
        # No Summary Review PDF was found (or there was no Review link at
        # all) -- fall back to the ORIG-1 Approval Letter PDF instead.
        # letter_url is a real, scraped link (not a filename guess), so
        # it's recorded as the evidence URL regardless of whether the
        # download itself succeeds -- a failed download is often a
        # transient network issue, not a sign the link is wrong.
        results["review_url"] = letter_url
        try:
            resp = requests.get(letter_url, headers=BROWSER_HEADERS, timeout=30)
        except requests.RequestException as e:
            results["review"] = f"No summary review PDF found; Letter download failed: {e}"
            results["review_source"] = "none"
        else:
            if resp.status_code == 200 and resp.content[:4] == b"%PDF":
                dest_path = os.path.join(dest_dir, f"{nda_number}_Letter.pdf")
                with open(dest_path, "wb") as f:
                    f.write(resp.content)
                results["review"] = os.path.abspath(dest_path)
                results["review_source"] = "letter"
            else:
                results["review"] = "No summary review PDF found; Letter PDF not found either"
                results["review_source"] = "none"
    else:
        if toc_review_url:
            results["review"] = "No summary review PDF found (and no Letter link available)"
        else:
            results["review"] = "Review link not found (This an ANDA with no published review); no Letter link available"
        results["review_url"] = "N/A"
        results["review_source"] = "none"

    # --- Label PDF ---
    # Unlike the Review link, the Label link on the Drugs@FDA overview page
    # points directly at a PDF file rather than a TOC page, so it can be
    # downloaded as-is with no suffix-guessing.
    if not label_url:
        results["label"] = "Label link not found"
        results["label_url"] = "N/A"
    else:
        # label_url is a real, scraped link (not a filename guess), so --
        # same reasoning as review_url/letter_url above -- it's recorded
        # as the evidence URL regardless of whether the download itself
        # succeeds. This is what populates the spreadsheet's "Label PDF"
        # column (as a clickable hyperlink to the source PDF on
        # accessdata.fda.gov), while the local download below remains a
        # separate archival copy on disk.
        results["label_url"] = label_url
        try:
            resp = requests.get(label_url, headers=BROWSER_HEADERS, timeout=30)
        except requests.RequestException as e:
            results["label"] = f"Download failed: {e}"
        else:
            if resp.status_code == 200 and resp.content[:4] == b"%PDF":
                dest_path = os.path.join(dest_dir, f"{nda_number}_Label.pdf")
                with open(dest_path, "wb") as f:
                    f.write(resp.content)
                results["label"] = os.path.abspath(dest_path)
            else:
                results["label"] = "Label PDF not found"

    return results


SUBMISSION_DATE_LABEL = "date of submission"
PDUFA_DATE_LABEL = "pdufa goal date"

# Matches a line like "Date of Submission    December 5, 2016" where the
# label and value sit on the same line, separated by whitespace (this is
# how pdfplumber's layout-preserving text extraction renders a 2-column
# table row when it can't be recovered as a clean table object). "of" is
# made optional with flexible spacing because some FDA PDFs' text layer
# has no space between "of" and "Submission" (e.g. "Date ofSubmission"
# -- a font/kerning artifact from the original document, not a typo).
# Also matches the "Submit Date(s)" label used on the header table of
# NDA/BLA Multidisciplinary Review and Evaluation documents (a different
# document family from the classic Summary Review, with its own header
# table wording) -- both feed into the same "Date of Submission" result.
FIELD_LINE_PATTERNS = {
    "Date of Submission": re.compile(
        r"^\s*(?:date\s*of\s*submission|submit\s*date\s*\(?\s*s?\s*\)?)\s*:?\s*(.+?)\s*$",
        re.IGNORECASE,
    ),
    "PDUFA Goal Date": re.compile(r"^\s*pdufa\s*goal\s*date\s*:?\s*(.+?)\s*$", re.IGNORECASE),
}

# Matches an actual date value on its own, e.g. "December 5, 2016",
# "December 5,2016" (OCR sometimes drops the space after the comma), or
# "December 5.2017" (OCR sometimes misreads the comma as a period).
# Also matches "12/05/2016" / "2016-12-05". Used to validate candidate
# values pulled from a following line/cell so a stray blank cell, a
# redaction marker like "(b) (4)", or the NEXT field's label isn't
# mistaken for the date.
DATE_VALUE_PATTERN = re.compile(
    r"(?:\d{1,2}/\d{1,2}/\d{2,4})"
    r"|(?:\d{4}-\d{1,2}-\d{1,2})"
    r"|(?:(?:January|February|March|April|May|June|July|August|September|"
    r"October|November|December)\s+\d{1,2}[.,]?\s*\d{4})",
    re.IGNORECASE,
)

# Matches the opening-paragraph phrasing of an FDA Approval Letter, e.g.:
#   "Please refer to your new drug application (NDA) received
#    January 20, 2026, and your amendments, submitted under section
#    505(b)..."
#   "Please refer to your abbreviated new drug application (ANDA)
#    received March 3, 2024..."
# The date immediately after "received" is the date the ORIGINAL
# application was submitted to FDA -- used as a fallback for the Summary
# Review's "Date of Submission" field when no Summary Review PDF is
# published for this application (see extract_submission_date_from_letter).
RECEIVED_DATE_PATTERN = re.compile(
    r"received\s+(" + DATE_VALUE_PATTERN.pattern + r")",
    re.IGNORECASE,
)


def _normalize_label(text: str) -> str:
    """Collapse all whitespace so 'Date ofSubmission' and 'Date of  Submission'
    both compare equal to 'date of submission'."""
    return re.sub(r"\s+", "", (text or "")).lower()


NORMALIZED_SUBMISSION_LABEL = _normalize_label(SUBMISSION_DATE_LABEL)
NORMALIZED_PDUFA_LABEL = _normalize_label(PDUFA_DATE_LABEL)
# "Submit Date(s)" is the header-table label used on the NDA/BLA
# Multidisciplinary Review and Evaluation document (a different template
# from the classic Summary Review). Matched with startswith() rather than
# equality below, so "Submit Date" (no "(s)") and "Submit Dates" (no
# parens, an OCR-flattened variant) are also recognized.
NORMALIZED_SUBMIT_DATES_LABEL = _normalize_label("submit date")


def _label_matches_date_of_submission(label_norm: str) -> bool:
    """True if a (whitespace-normalized) table-cell label refers to the
    submission date under either wording FDA uses across document
    templates: 'Date of Submission' (classic Summary Review) or
    'Submit Date(s)' (Multidisciplinary Review and Evaluation)."""
    return (
        label_norm.startswith(NORMALIZED_SUBMISSION_LABEL)
        or label_norm.startswith(NORMALIZED_SUBMIT_DATES_LABEL)
    )


def _looks_like_date(value: str) -> bool:
    """Reject obvious non-date junk (redaction markers, empty cells, the
    next field's own label) before accepting a value pulled from a
    neighboring line/cell."""
    value = (value or "").strip()
    if not value:
        return False
    if _normalize_label(value) in (NORMALIZED_SUBMISSION_LABEL, NORMALIZED_PDUFA_LABEL):
        return False
    return bool(DATE_VALUE_PATTERN.search(value))


def _extract_date_for_nda(value: str, nda_number: str = None) -> str:
    """
    A 'Submit Date(s)' cell on a Multidisciplinary Review's header table
    can list more than one date when the review covers multiple linked
    applications submitted together, each tagged with its own NDA number,
    e.g.:
        "[REDACTED] and January 20, 2026 (NDA 220934)"
    (the first date is redacted here, but the pattern holds generally:
    "<date> (NDA ######)" repeated, joined by 'and'/','.)

    If nda_number is given, return the date tagged with THIS application's
    number when present. Otherwise (or if no per-NDA tag is found -- the
    single-application case, where the cell is just one plain date with
    no '(NDA ...)' suffix) fall back to the first date found in the cell.
    Returns '' if no date at all can be found.
    """
    if nda_number:
        bare = re.sub(r"^[A-Za-z]+", "", nda_number).strip()
        if bare:
            tagged_pattern = re.compile(
                r"(" + DATE_VALUE_PATTERN.pattern + r")\s*\(\s*[A-Za-z]*\s*" + re.escape(bare) + r"\s*\)",
                re.IGNORECASE,
            )
            m = tagged_pattern.search(value)
            if m:
                return m.group(1).strip()

    m = DATE_VALUE_PATTERN.search(value)
    return m.group(0).strip() if m else ""


def _scan_tables_for_dates(page, result: dict, nda_number: str = None) -> None:
    """
    Try structured table extraction first. Handles both the normal case
    (label and value in separate cells) and the case where pdfplumber
    fails to detect the internal vertical divider and returns the whole
    row as a single merged cell (label and value in one string) -- which
    is common on FDA review PDFs whose table borders don't parse cleanly
    into a grid. Label comparison ignores all whitespace differences
    (e.g. missing spaces from font-kerning quirks in the source PDF).

    Recognizes the submission-date field under either FDA header-table
    wording ('Date of Submission' or 'Submit Date(s)'). For 'Submit
    Date(s)' cells specifically, the raw cell text is passed through
    _extract_date_for_nda() since that label's value can contain more
    than one date, each tagged with a different application's NDA number.
    """
    for table in page.extract_tables():
        for row in table:
            if not row:
                continue
            # Case 1: label and value are separate cells.
            if len(row) >= 2:
                label = _normalize_label(row[0])
                value = (row[1] or "").strip()
                if value:
                    if _label_matches_date_of_submission(label) and result["Date of Submission"] == "N/A":
                        extracted = _extract_date_for_nda(value, nda_number)
                        if extracted:
                            result["Date of Submission"] = extracted
                    elif label.startswith(NORMALIZED_PDUFA_LABEL) and result["PDUFA Goal Date"] == "N/A":
                        result["PDUFA Goal Date"] = value
            # Case 2: whole row collapsed into one cell, e.g.
            # "Date of Submission December 5, 2016" or
            # "Submit Date(s) [REDACTED] and January 20, 2026 (NDA 220934)".
            for cell in row:
                if not cell:
                    continue
                for field, pattern in FIELD_LINE_PATTERNS.items():
                    if result[field] == "N/A":
                        m = pattern.match(cell.strip())
                        if m and m.group(1).strip():
                            raw_value = m.group(1).strip()
                            if field == "Date of Submission":
                                extracted = _extract_date_for_nda(raw_value, nda_number)
                                if extracted:
                                    result[field] = extracted
                            else:
                                result[field] = raw_value


def _scan_text_for_dates(text: str, result: dict, nda_number: str = None) -> None:
    """
    Fallback for when table extraction finds no usable structure at all.
    Handles four shapes:
      1. 'Label   Value' on the same line (layout-preserving text
         extraction from a real, if gridless, table).
      2. Label alone on its own line, with the value on the next
         non-blank line (how OCR typically renders a table it has no
         column/row structure for -- each cell becomes its own paragraph
         rather than staying side-by-side with its neighbor).
      3. Label alone on its own line, with one or more blank lines and
         then the value further down. Guarded by _looks_like_date() so
         it won't grab the wrong line if the value is missing/redacted
         and the next real line is actually the following field's own
         label.
      4. Label itself split across two short lines by OCR (e.g. "PDUFA"
         on one line, "Goal Date" on the next) -- checked by joining
         each line with the next before comparing against the label.

    The 'Date of Submission' field is matched under either header-table
    wording ('Date of Submission' or 'Submit Date(s)'); whichever matches,
    the candidate value is run through _extract_date_for_nda() so a
    'Submit Date(s)' cell listing multiple NDA-tagged dates resolves to
    the date for THIS application.
    """
    lines = text.splitlines()
    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            continue
        for field, pattern in FIELD_LINE_PATTERNS.items():
            if result[field] != "N/A":
                continue
            m = pattern.match(stripped)
            if m and m.group(1).strip():
                candidate = m.group(1).strip()
                if field == "Date of Submission":
                    extracted = _extract_date_for_nda(candidate, nda_number)
                    if extracted:
                        result[field] = extracted
                        continue
                elif _looks_like_date(candidate):
                    result[field] = candidate
                    continue

            # Try the label as-is, then as-is joined with the next
            # non-blank line (handles a label OCR has split in two,
            # e.g. "PDUFA" / "Goal Date", or "Submit" / "Date(s)").
            label_start = i
            joined = stripped
            if field == "Date of Submission":
                matched_label = _label_matches_date_of_submission(_normalize_label(joined))
            else:
                matched_label = _normalize_label(joined) == NORMALIZED_PDUFA_LABEL
            if not matched_label:
                j = i + 1
                while j < len(lines) and not lines[j].strip():
                    j += 1
                if j < len(lines):
                    joined = f"{stripped} {lines[j].strip()}"
                    if field == "Date of Submission":
                        matched_label = _label_matches_date_of_submission(_normalize_label(joined))
                    else:
                        matched_label = _normalize_label(joined) == NORMALIZED_PDUFA_LABEL
                    if matched_label:
                        label_start = j

            if matched_label:
                for k in range(label_start + 1, min(label_start + 6, len(lines))):
                    candidate = lines[k].strip()
                    if not candidate:
                        continue
                    if field == "Date of Submission":
                        extracted = _extract_date_for_nda(candidate, nda_number)
                        if extracted:
                            result[field] = extracted
                    elif _looks_like_date(candidate):
                        result[field] = candidate
                    # Whether or not it matched, a non-blank line means
                    # we've found "the next thing" after the label --
                    # stop looking further down so we don't skip past
                    # into an unrelated field's value.
                    break


def _ocr_page_text(pdf_path: str, page_number: int) -> str:
    """
    OCR a single page (0-indexed) of a PDF and return its text. Used as a
    last resort for pages with no extractable text layer at all -- some
    FDA review PDFs have their header-table page inserted as a flattened,
    full-page scanned image rather than real text/vector content, so
    pdfplumber's text and table extraction find nothing on that page no
    matter how it's queried.

    Page rendering uses PyMuPDF (pip-installable, no external binary)
    rather than pdf2image (which requires the separately-installed
    Poppler command-line tools to be on PATH).

    OCR itself prefers EasyOCR over Tesseract because EasyOCR is entirely
    pip-installable (no separate system program to install and put on
    PATH, unlike Tesseract). Tesseract is used only as a fallback if
    EasyOCR isn't installed, since it's often faster once set up.

    150 dpi is used (rather than a higher resolution) because EasyOCR's
    model is memory-hungry; this resolution is sufficient for the FDA
    header-table text and keeps memory use manageable on modest machines.
    """
    if pymupdf is None:
        print("  pymupdf is required to render pages for OCR: "
              "pip install pymupdf --break-system-packages")
        return ""

    try:
        doc = pymupdf.open(pdf_path)
        if page_number >= len(doc):
            return ""
        page = doc[page_number]
        pix = page.get_pixmap(dpi=150)
    except Exception as e:
        print(f"  Failed to render page {page_number + 1} of {pdf_path}: {e}")
        return ""

    if easyocr is not None:
        try:
            import numpy as np
            img_array = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            reader = _get_easyocr_reader()
            lines = reader.readtext(img_array, detail=0)
            return "\n".join(lines)
        except Exception as e:
            print(f"  EasyOCR failed on page {page_number + 1} of {pdf_path}: {e}")
            # fall through to Tesseract if available

    if pytesseract is not None:
        try:
            img_bytes = pix.tobytes("png")
            from PIL import Image
            import io
            image = Image.open(io.BytesIO(img_bytes))
            return pytesseract.image_to_string(image)
        except Exception as e:
            print(f"  Tesseract OCR failed on page {page_number + 1} of {pdf_path}: {e}")
            return ""

    print("  No OCR engine available -- install one with: "
          "pip install easyocr --break-system-packages "
          "(pure pip, no system binary needed; or pip install pytesseract "
          "plus a separate Tesseract system install)")
    return ""


def extract_submission_and_pdufa_dates(pdf_path: str, nda_number: str = None) -> dict:
    """
    Open a downloaded Summary Review (or Multidisciplinary Review) PDF and
    pull 'Date of Submission' and 'PDUFA Goal Date' out of the header
    table (the two-column key/value table shown near the start of the
    document, e.g. 'Division Director Summary Review for Regulatory
    Action', 'Cross-Discipline Team Leader Review', or 'NDA
    Multidisciplinary Review and Evaluation').

    nda_number is passed through to the 'Submit Date(s)' extraction (see
    _extract_date_for_nda): on a Multidisciplinary Review, that field can
    list more than one date, each tagged with a different linked
    application's NDA number, so nda_number is needed to pick the right
    one for THIS application.

    The table's page position varies by document -- e.g. it's the very
    first content page on some Summary Reviews, but page 2+ on some
    Multidisciplinary Reviews -- so every page is scanned (not just one
    fixed page number) until both fields are found or the pages run out.
    For each page, three approaches are tried in order:
      1. Structured table extraction (handles clean and merged-cell
         tables).
      2. Layout-preserving text extraction with a whitespace-tolerant
         regex (handles tables pdfplumber can't parse as a grid at all).
      3. OCR (handles pages with no text layer whatsoever -- i.e. the
         page is actually a flattened image, which some FDA PDFs use for
         this exact header-table page).
    Returns {'Date of Submission': ..., 'PDUFA Goal Date': ...}, using
    'N/A' for any field not found anywhere in the document.
    """
    result = {"Date of Submission": "N/A", "PDUFA Goal Date": "N/A"}

    if pdfplumber is None:
        print("  pdfplumber is required to extract submission/PDUFA dates: "
              "pip install pdfplumber --break-system-packages")
        return result

    if not os.path.isfile(pdf_path):
        print(f"  Cannot extract dates -- file not found: {pdf_path}")
        return result

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page_number, page in enumerate(pdf.pages):
                _scan_tables_for_dates(page, result, nda_number)
                if result["Date of Submission"] == "N/A" or result["PDUFA Goal Date"] == "N/A":
                    text = page.extract_text(layout=True) or page.extract_text() or ""
                    if text.strip():
                        _scan_text_for_dates(text, result, nda_number)
                    else:
                        # No text layer at all on this page -- likely a
                        # flattened scanned image. OCR it as a last resort.
                        ocr_text = _ocr_page_text(pdf_path, page_number)
                        if ocr_text.strip():
                            _scan_text_for_dates(ocr_text, result, nda_number)
                        elif pymupdf is None or (pytesseract is None and easyocr is None):
                            print(f"  Page {page_number + 1} of {pdf_path} has no text layer and "
                                  f"OCR is unavailable (missing pymupdf and/or an OCR engine) -- "
                                  f"dates on this page cannot be recovered.")
                if result["Date of Submission"] != "N/A" and result["PDUFA Goal Date"] != "N/A":
                    return result
    except Exception as e:
        print(f"  Failed to extract dates from {pdf_path}: {e}")

    if result["Date of Submission"] == "N/A" or result["PDUFA Goal Date"] == "N/A":
        print(f"  Warning: could not find all fields in {pdf_path} "
              f"(Date of Submission={result['Date of Submission']!r}, "
              f"PDUFA Goal Date={result['PDUFA Goal Date']!r})")

    return result


def extract_submission_date_from_letter(pdf_path: str) -> dict:
    """
    Fallback for when no Summary Review PDF is published for this
    application. The FDA Approval Letter's opening paragraph always
    reads roughly like:
        "Please refer to your new drug application (NDA) received
         January 20, 2026, and your amendments, submitted under section
         505(b) of the Federal Food, Drug, and Cosmetic Act (FDCA)..."
    (or "abbreviated new drug application (ANDA) received ..." /
    "biologics license application (BLA) received ..." for other
    application types). The date immediately after "received" is the
    date the ORIGINAL application was submitted to FDA, used here as a
    substitute for the Summary Review's "Date of Submission" field.

    There is no letter equivalent of "PDUFA Goal Date" -- that's a
    review-document-only field -- so that key is always returned as
    'N/A' from this function.

    Only page 1 is scanned, since the "received <date>" phrasing always
    appears in the letter's opening paragraph. Falls back to OCR if page
    1 has no extractable text layer (a flattened scanned image), same as
    the Summary Review extraction above.
    """
    result = {"Date of Submission": "N/A", "PDUFA Goal Date": "N/A"}

    if pdfplumber is None:
        print("  pdfplumber is required to extract the submission date from the letter: "
              "pip install pdfplumber --break-system-packages")
        return result

    if not os.path.isfile(pdf_path):
        print(f"  Cannot extract submission date -- file not found: {pdf_path}")
        return result

    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return result
            page = pdf.pages[0]
            text = page.extract_text() or ""
            if not text.strip():
                # No text layer at all -- flattened scanned image. OCR it
                # as a last resort, same approach used elsewhere.
                text = _ocr_page_text(pdf_path, 0)

            m = RECEIVED_DATE_PATTERN.search(text)
            if m:
                result["Date of Submission"] = m.group(1).strip()
            else:
                print(f"  Could not find a 'received <date>' line on page 1 of {pdf_path} "
                      f"(letter fallback)")
    except Exception as e:
        print(f"  Failed to extract submission date from {pdf_path}: {e}")

    return result


# Matches the FDA label's section-header banners. Different labels (and
# different PDF producers/years) render the leader dots/dashes with
# different characters -- e.g.
# "------------------------DOSAGE FORMS AND STRENGTHS------------------------"
# in some labels (plain hyphens), but
# "∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙DOSAGE FORMS AND STRENGTHS∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙∙"
# in others (bullet-operator dots, U+2219). A version that only matched
# hyphens would silently find nothing on the dot-leader labels and always
# return "N/A" for them. The leader character class below covers the
# hyphen/dash variants and the dot/bullet variants seen across FDA label
# PDFs. Captures the header title so it can be compared (whitespace/
# case-insensitively) against the section name we're looking for.
SECTION_LEADER_CHARS = "\\-\u2010\u2011\u2012\u2013\u2014\u2015\u00b7\u2022\u2219\u22c5\u00b0\u2026"
SECTION_HEADER_PATTERN = re.compile(
    r"[" + SECTION_LEADER_CHARS + r"]{2,}\s*([A-Z][A-Z0-9 /,.()\-]{2,60}?)\s*["
    + SECTION_LEADER_CHARS + r"]{2,}"
)

DOSAGE_SECTION_NORM = _normalize_label("DOSAGE FORMS AND STRENGTHS")


def _extract_column_text(page, x0_frac: float, x1_frac: float) -> str:
    """
    Extract text from a horizontal slice of a page (e.g. the left half or
    right half), used to read a two-column label layout one column at a
    time in proper top-to-bottom reading order. A plain whole-page
    extraction would instead interleave both columns' lines at the same
    vertical position, since pdfplumber has no notion of column layout.
    """
    width = page.width
    height = page.height
    try:
        cropped = page.crop((width * x0_frac, 0, width * x1_frac, height))
        return cropped.extract_text(layout=True) or cropped.extract_text() or ""
    except Exception:
        return ""


# Lines that repeat on (nearly) every page of an FDA label PDF -- e.g. the
# "This label may not be the latest approved by FDA..." banner and the
# "Reference ID: ####" footer. These can end up embedded mid-section when
# a target section is the LAST header in its column: the section text then
# runs to the bottom of that column (picking up the footer) before the
# next header, which lives in the other column, is reached.
FDA_BOILERPLATE_LINE_PATTERNS = [
    # Substring (not full-line) matches: this banner is centered across
    # the FULL page width, so cropping the page at the left/right column
    # boundary chops it mid-sentence, leaving partial fragments like
    # "e latest approved by FDA." or "se visit https://..." in one crop
    # and the other half in the other crop. A full-line match would miss
    # these fragments entirely.
    re.compile(r"latest approved by fda", re.IGNORECASE),
    re.compile(r"labeling information", re.IGNORECASE),
    re.compile(r"drugsatfda", re.IGNORECASE),
    re.compile(r"reference id\s*:\s*\d+", re.IGNORECASE),
    re.compile(r"^\s*\d{1,3}\s*$"),  # lone page-number line
]


def _strip_fda_boilerplate(text: str) -> str:
    """Drop lines containing the recurring FDA label page boilerplate."""
    kept = [
        line for line in text.splitlines()
        if not any(p.search(line) for p in FDA_BOILERPLATE_LINE_PATTERNS)
    ]
    return "\n".join(kept)


def _find_section_text(text: str, section_name_norm: str):
    """
    Given linear text containing one or more FDA-style
    '----SECTION NAME----' banners, find the banner matching
    section_name_norm (whitespace-collapsed, case-insensitive) and return
    everything between it and the next banner (or end of text). Returns
    None if the section header isn't present at all.
    """
    headers = list(SECTION_HEADER_PATTERN.finditer(text))
    for i, m in enumerate(headers):
        header_norm = _normalize_label(m.group(1))
        if header_norm == section_name_norm:
            start = m.end()
            end = headers[i + 1].start() if i + 1 < len(headers) else len(text)
            return text[start:end].strip()
    return None


def extract_label_dosage_and_strengths(pdf_path: str) -> str:
    """
    Extract the 'DOSAGE FORMS AND STRENGTHS' section from the first page of
    a downloaded Label PDF -- the two-column 'Highlights of Prescribing
    Information' page. Returns the section's text (bullets collapsed into
    one line), or 'N/A' if the section isn't found or can't be read.
    """
    if pdfplumber is None:
        print("  pdfplumber is required to extract dosage forms and strengths: "
              "pip install pdfplumber --break-system-packages")
        return "N/A"

    if not os.path.isfile(pdf_path):
        print(f"  Cannot extract dosage info -- file not found: {pdf_path}")
        return "N/A"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return "N/A"
            page = pdf.pages[0]

            # Read left column then right column, in that order, rather
            # than the whole page at once. Strip the repeating page
            # boilerplate from each column BEFORE concatenating -- if the
            # target section is the last header in its column, its text
            # otherwise runs down into that column's footer before the
            # next header (found in the other column) is reached.
            left_text = _strip_fda_boilerplate(_extract_column_text(page, 0.0, 0.5))
            right_text = _strip_fda_boilerplate(_extract_column_text(page, 0.5, 1.0))
            combined = f"{left_text}\n{right_text}"

            if not combined.strip():
                # No text layer on this page at all (flattened scanned
                # image) -- fall back to OCR as a last resort. Column
                # order isn't preserved by whole-page OCR, but this at
                # least gives the regex a chance to find the section.
                combined = _ocr_page_text(pdf_path, 0)

            section_text = _find_section_text(combined, DOSAGE_SECTION_NORM)
            if section_text:
                cleaned = re.sub(r"\s*\n\s*", " ", section_text).strip()
                cleaned = re.sub(r"\s{2,}", " ", cleaned)
                # Some FDA label PDFs render bullet points with a Private
                # Use Area glyph from a symbol font (e.g. U+F0B7) rather
                # than a real Unicode bullet -- normalize those to "-" so
                # the output doesn't contain unprintable-looking chars.
                cleaned = re.sub(r"[\uE000-\uF8FF]", "-", cleaned)
                cleaned = re.sub(r"\s{2,}", " ", cleaned).strip()
                if len(cleaned) > 1000:
                    cleaned = cleaned[:1000].rstrip() + "..."
                return cleaned if cleaned else "N/A"
            else:
                print(f"  'Dosage Forms and Strengths' section not found on page 1 of {pdf_path}")
    except Exception as e:
        print(f"  Failed to extract dosage forms and strengths from {pdf_path}: {e}")

    return "N/A"


def fetch_indication(drug_name: str) -> str:
    """Best-effort single lookup of indication text from the label endpoint."""
    queries = [
        f'openfda.generic_name:"{drug_name}"',
        f'openfda.brand_name:"{drug_name}"',
    ]
    for q in queries:
        results, _total = fetch_json(LABEL_URL, q, 1)
        if results:
            indication_list = results[0].get("indications_and_usage", [])
            if indication_list:
                text = indication_list[0]
                if len(text) > 1000:
                    text = text[:1000].rstrip() + "..."
                return text
    return "N/A"


# {application_number: label records}, so each application is queried only once
_LABEL_CACHE = {}


def fetch_row_indication(application_number: str, brand: str, brand_count: int, fallback: str) -> str:
    """
    Indication for one (application, brand) row, taken from that product's own
    label. Falls back to the drug-name lookup from fetch_indication() when no
    matching label is found.
    """
    if application_number not in _LABEL_CACHE:
        results = []
        if application_number and application_number != "N/A":
            results, _total = fetch_json(LABEL_URL, f'openfda.application_number:"{application_number}"', 100)
        _LABEL_CACHE[application_number] = results

    labels = [r for r in _LABEL_CACHE[application_number] if r.get("indications_and_usage")]
    matches = [r for r in labels
               if brand.casefold() in (n.casefold() for n in r.get("openfda", {}).get("brand_name", []))]
    # With only one brand under the application, any of its labels belongs to it,
    # even if the label spells the brand differently.
    if not matches and brand_count == 1:
        matches = labels

    if matches:
        # Most recently effective label first
        best = max(matches, key=lambda r: r.get("effective_time", ""))
        text = best["indications_and_usage"][0]
        return text[:1000].rstrip() + "..." if len(text) > 1000 else text

    if fallback == "N/A":
        return "N/A"
    return f"[Fallback: drug-name match] {fallback}"


def build_rows(drug_name: str, applications: list, indication: str, review_status: dict,
               review_urls: dict, label_status: dict, label_urls: dict, review_dates: dict, dosage_info: dict,
               supplement_categories: dict = None, all_categories=None) -> list:
    """
    Flatten applications -> one row per brand.
    A single application can have multiple products (different strengths/
    forms), often sharing the same brand name; brands are de-duplicated
    within each application.

    review_status: {nda_number: local file path or status string} -- the
        Summary/Multidiscipline/Integrated Review or, on fallback, the
        Approval Letter, always downloaded to disk regardless of what's
        shown in the sheet.
    review_urls: {nda_number: the online accessdata.fda.gov URL of that
        same document, or 'N/A'} -- THIS is what populates the "NDA and
        PDUFA Evidence Source" column, so the cell can be a clickable
        hyperlink straight to the source PDF rather than a local path.
    label_urls: {nda_number: the online accessdata.fda.gov URL of the
        Label PDF, or 'N/A'} -- THIS (not label_status, which is the
        local file path) is what populates the "Label PDF" column, for
        the same reason.

    supplement_categories: {nda_number: {category: {"snda": ..., "approval_date": ...,
        "submission_date": ..., "evidence": ...}}} -- "evidence" holds the
        online URL(s) of the downloaded Letter/Label PDF(s) for that
        category (also always saved to disk; the URL is just what's shown).
    all_categories: the full set of unique 'Supplement Categories or
        Approval Type' values seen across every NDA in this run. Every row
        gets the same four columns per category (sNDA / sNDA Submission
        Date / sNDA Approval Date / Evidence) so the sheet has a
        consistent set of columns even though any single NDA usually only
        has some of the categories.
    """
    supplement_categories = supplement_categories or {}
    all_categories = all_categories or []

    rows = []
    for app in applications:
        innovator = app.get("sponsor_name", "N/A")
        nda_number = app.get("application_number", "N/A")
        approval_date = earliest_original_approval_date(app.get("submissions", []))
        review_url = review_urls.get(nda_number, "N/A")
        label_pdf = label_urls.get(nda_number, "N/A")
        dosage = dosage_info.get(nda_number, "N/A")
        dates = review_dates.get(nda_number, {"Date of Submission": "N/A", "PDUFA Goal Date": "N/A"})
        supp_data = supplement_categories.get(nda_number, {})

        products = app.get("products", [])
        brands = sorted({p.get("brand_name", "N/A") for p in products}) or ["N/A"]

        for brand in brands:
            row = {
                "Product": drug_name,
                "Brand": brand,
                "Innovator": innovator,
                "NDA Number": nda_number,
                "NDA Approval Date": approval_date,
                "Indication": fetch_row_indication(nda_number, brand, len(brands), indication),
                "NDA and PDUFA Evidence Source": review_url,
                "Label PDF": label_pdf,
                "Dosage": dosage,
                "NDA Submission Date": dates.get("Date of Submission", "N/A"),
                "PDUFA Goal Date": dates.get("PDUFA Goal Date", "N/A"),
            }
            for category in all_categories:
                info = supp_data.get(category, {})
                row[f"{category} sNDA"] = info.get("snda", "N/A")
                row[f"{category} sNDA Submission Date"] = info.get("submission_date", "N/A")
                row[f"{category} sNDA Approval Date"] = info.get("approval_date", "N/A")
                row[f"{category} Evidence"] = info.get("evidence", "N/A")
            rows.append(row)
    return rows


def build_excel(rows: list, output_path: str, all_categories=None):
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "FDA Drug Info"

    base_headers = ["Product", "Brand", "Innovator", "NDA Number", "NDA Approval Date", "Indication",
                     "NDA and PDUFA Evidence Source", "Label PDF", "Dosage", "NDA Submission Date", "PDUFA Goal Date"]
    base_widths = [20, 25, 30, 16, 18, 80, 55, 45, 60, 18, 16]

    # Four columns per unique 'Supplement Categories or Approval Type'
    # value: the sNDA number(s) that fall under it, the date(s) the
    # sponsor actually SUBMITTED it (extracted from the Letter PDF's
    # 'received <date>' opening paragraph), the date FDA APPROVED/acted
    # on it, and the online Evidence link for the downloaded Letter (PDF).
    supplement_headers = []
    supplement_widths = []
    for category in sorted(all_categories or []):
        supplement_headers.extend([
            f"{category} sNDA",
            f"{category} sNDA Submission Date",
            f"{category} sNDA Approval Date",
            f"{category} Evidence",
        ])
        supplement_widths.extend([18, 20, 20, 55])

    headers = base_headers + supplement_headers
    widths = base_widths + supplement_widths

    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    # Every downloaded PDF is still saved to disk regardless (unchanged
    # download behavior) -- these are just the columns whose cell VALUE is
    # the document's online URL rather than a local path/status string,
    # so they're the ones that get turned into a clickable hyperlink.
    evidence_columns = {"NDA and PDUFA Evidence Source", "Label PDF"} | {f"{c} Evidence" for c in (all_categories or [])}
    hyperlink_font = Font(color="0563C1", underline="single")

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, header in enumerate(headers, start=1):
            value = row.get(header, "N/A")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if header in evidence_columns and isinstance(value, str) and value.startswith("http"):
                # A cell can only carry one hyperlink target; if a
                # category has multiple submissions its "Evidence" text
                # is several URLs joined by "; " (all still visible/
                # copyable as text) -- link the first one, which is the
                # most recent submission (rows are sorted newest-first
                # upstream).
                cell.hyperlink = value.split(";")[0].strip()
                cell.font = hyperlink_font

    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    wb.save(output_path)


def process_application(nda: str, reviews_dir: str) -> dict:
    """All downloads and extraction for ONE application. Runs in a worker process."""
    out = {}
    print(f"Fetching Drugs@FDA overview page for {nda}...")
    soup, base_url = fetch_overview_soup(nda)
    if soup is None:
        out["review_status"] = "Overview page not found"
        out["review_urls"] = "N/A"
        out["label_status"] = "Overview page not found"
        out["label_urls"] = "N/A"
        return out

    print(f"Looking up Review + Label documents for {nda}...")
    docs = find_and_download_documents(nda, soup, base_url, reviews_dir)
    out["review_status"] = docs["review"]
    out["review_urls"] = docs.get("review_url", "N/A")
    out["label_status"] = docs["label"]
    out["label_urls"] = docs.get("label_url", "N/A")
    print(f"  -> Review ({docs.get('review_source', 'none')}): {docs['review']}")
    print(f"  -> Label:  {docs['label']}")

    # If a review-family document actually downloaded (result is a
    # real file path, not a status message), pull the
    # submission/PDUFA dates out of it. Which extraction function
    # to use depends on WHAT got downloaded:
    #   - a real Summary/Multidiscipline/Integrated Review ->
    #     extract_submission_and_pdufa_dates() (header table;
    #     recognizes both 'Date of Submission' and 'Submit
    #     Date(s)' wording, and is NDA-number-aware so a
    #     Multidisciplinary Review's multi-NDA 'Submit Date(s)'
    #     cell resolves to the date for THIS application).
    #   - the Approval Letter fallback -> extract_submission_
    #     date_from_letter() (opening-paragraph "received <date>"
    #     text; PDUFA Goal Date has no letter equivalent, so it
    #     stays 'N/A' in that case).
    # Log explicitly when this is skipped so a silent "N/A in the
    # spreadsheet" isn't a mystery -- e.g. if the review result is
    # a status string like "Review link not found...",
    # os.path.isfile() correctly returns False and skips
    # extraction, and previously nothing was printed to say so.
    if os.path.isfile(docs["review"]):
        if docs.get("review_source") == "letter":
            dates = extract_submission_date_from_letter(docs["review"])
        else:
            dates = extract_submission_and_pdufa_dates(docs["review"], nda)
        out["review_dates"] = dates
        print(f"  -> Date of Submission: {dates['Date of Submission']}, "
              f"PDUFA Goal Date: {dates['PDUFA Goal Date']}")
    else:
        print(f"  -> Skipping date extraction: no review/letter PDF on disk for {nda} "
              f"(status was: {docs['review']!r})")

    # Same idea for the Label PDF: pull the "Dosage Forms and
    # Strengths" section off its first page if the PDF actually
    # downloaded.
    if os.path.isfile(docs["label"]):
        dosage = extract_label_dosage_and_strengths(docs["label"])
        out["dosage_info"] = dosage
        print(f"  -> Dosage Forms and Strengths: {dosage}")
    else:
        print(f"  -> Skipping dosage extraction: no label PDF on disk for {nda} "
              f"(status was: {docs['label']!r})")

    # Supplements section: group every supplement by its real
    # 'Supplement Categories or Approval Type' value and download
    # the Letter (PDF) for each one.
    print(f"Looking up Supplements by category for {nda}...")
    cats = download_supplement_letters(nda, soup, base_url, reviews_dir)
    out["supplement_categories"] = cats
    if cats:
        for category, info in cats.items():
            print(f"  -> {category}: sNDA={info['snda']} | "
                  f"Approval Date={info['approval_date']} | Evidence={info['evidence']}")
    else:
        print("  -> No categorized supplements found")

    return out


def _run_application(nda: str, reviews_dir: str):
    """Collect one application's log so the workers' output doesn't interleave."""
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        try:
            out = process_application(nda, reviews_dir)
        except Exception:
            print(f"  FAILED to process {nda}:\n{traceback.format_exc()}")
            out = {}
    return nda, out, log.getvalue()


def _init_worker():
    # Stop each worker's OCR engine from claiming every CPU core
    try:
        import torch
        torch.set_num_threads(max(1, (os.cpu_count() or 1) // NUM_WORKERS))
    except ImportError:
        pass


def process_drug(drug_name: str, limit: int, reviews_dir: str, pool):
    """
    Run the full pipeline (search -> indication -> review/label/supplement
    downloads and extraction) for ONE drug name. Pulled out of main() so
    main() can call this once per drug when the user supplies more than
    one.

    --download-reviews is no longer optional: every run downloads and
    parses the Review/Letter, Label, and Supplement documents, regardless
    of whether that flag was passed on the command line (kept as a no-op
    flag below purely for backwards compatibility with old invocations).

    Returns (applications, indication, review_status, review_urls,
    label_status, label_urls, review_dates, dosage_info,
    supplement_categories, drug_categories) -- the same set of per-drug
    inputs build_rows() expects, plus drug_categories (the set of unique
    'Supplement Categories or Approval Type' values seen for THIS drug),
    so the caller can union it with every other drug's categories before
    building rows with a single, consistent global column set.
    """
    print(f"\n{'=' * 70}\nProcessing drug: {drug_name}\n{'=' * 70}")
    print(f"Searching Drugs@FDA for '{drug_name}'...")
    applications = search_drugsfda(drug_name, limit=limit)

    if not applications:
        print(f"No results found for '{drug_name}'.")
        return [], "N/A", {}, {}, {}, {}, {}, {}, {}, set()

    print("Fetching indication text...")
    indication = fetch_indication(drug_name)

    review_status = {}
    review_urls = {}
    label_status = {}
    label_urls = {}
    review_dates = {}
    dosage_info = {}
    supplement_categories = {}
    drug_categories = set()

    os.makedirs(reviews_dir, exist_ok=True)
    nda_numbers = sorted({app.get("application_number") for app in applications if app.get("application_number")})
    results = {"review_status": review_status, "review_urls": review_urls,
               "label_status": label_status, "label_urls": label_urls,
               "review_dates": review_dates, "dosage_info": dosage_info,
               "supplement_categories": supplement_categories}
    print(f"Processing {len(nda_numbers)} application(s) with {NUM_WORKERS} workers...")
    futures = [pool.submit(_run_application, nda, reviews_dir) for nda in nda_numbers]
    for done, future in enumerate(as_completed(futures), 1):
        nda, out, log = future.result()
        print(f"{log}[{done}/{len(futures)}] {nda} finished", flush=True)
        for name, value in out.items():
            results[name][nda] = value
        drug_categories.update(out.get("supplement_categories", {}).keys())

    # Per-row indication labels: fetch in parallel now; build_rows() reads the cache
    with ThreadPoolExecutor(NUM_WORKERS) as threads:
        list(threads.map(lambda n: fetch_row_indication(n, "", 0, "N/A"), nda_numbers))

    return (applications, indication, review_status, review_urls, label_status, label_urls,
            review_dates, dosage_info, supplement_categories, drug_categories)


def _parse_drug_names(raw_names: list) -> list:
    """
    Turn the raw positional args into a clean, de-duplicated (order-
    preserving) list of drug names. Accepts either multiple separate
    arguments (python fda_drug_lookup.py aspirin ibuprofen) or a single
    comma-separated argument (python fda_drug_lookup.py "aspirin, ibuprofen"),
    and any mix of the two -- commas are split out of every token.
    """
    names = []
    seen = set()
    for token in raw_names:
        for piece in token.split(","):
            name = piece.strip()
            if name and name.lower() not in seen:
                seen.add(name.lower())
                names.append(name)
    return names


def main():
    parser = argparse.ArgumentParser(
        description="Look up one or more drugs' brands and NDA dates in openFDA, export to a single Excel file. "
                     "Review/Letter, Label, and Supplement documents are always downloaded and parsed."
    )
    parser.add_argument("drug_names", nargs="*",
                         help="One or more drug names (generic or brand), space- and/or comma-separated, "
                              "e.g. semaglutide \"aspirin, ibuprofen\"")
    parser.add_argument("--limit", type=int, default=100, help="Max number of applications to fetch per drug (default: 100, max: 1000)")
    parser.add_argument("--output", default=None, help="Output .xlsx file path (single workbook covering every drug)")
    parser.add_argument("--download-reviews", action="store_true",
                         help="Deprecated / no-op: downloading and parsing the Review/Letter, Label, and "
                              "Supplement documents now always runs, whether or not this flag is passed.")
    parser.add_argument("--reviews-dir", default="fda_reviews",
                         help="Folder to save downloaded review/letter/label PDFs into (default: fda_reviews)")
    args = parser.parse_args()

    drug_names = _parse_drug_names(args.drug_names)
    if not drug_names:
        raw = input("Enter drug name(s), comma-separated: ").strip()
        drug_names = _parse_drug_names([raw]) if raw else []
    if not drug_names:
        print("No drug name provided. Exiting.")
        sys.exit(1)

    if args.output:
        output_path = args.output
    elif len(drug_names) == 1:
        output_path = f"{drug_names[0].replace(' ', '_')}_fda_info.xlsx"
    else:
        joined = "_".join(n.replace(" ", "_") for n in drug_names)
        if len(joined) > 80:
            joined = f"{len(drug_names)}_drugs"
        output_path = f"{joined}_fda_info.xlsx"

    # Per-drug results, collected so a single global set of supplement-
    # category columns (all_categories) can be computed BEFORE any rows
    # are built -- otherwise a category that only shows up for the 3rd
    # drug would be missing from the 1st/2nd drug's rows.
    per_drug_results = []
    all_categories = set()

    # Load the OCR model once up front, so that a first-run model download
    # doesn't happen in all the workers at the same time
    if easyocr is not None:
        _get_easyocr_reader()

    with ProcessPoolExecutor(NUM_WORKERS, initializer=_init_worker) as pool:
        for drug_name in drug_names:
            result = process_drug(drug_name, args.limit, args.reviews_dir, pool)
            per_drug_results.append((drug_name, result))
            all_categories.update(result[9])

    all_rows = []
    for drug_name, result in per_drug_results:
        (applications, indication, review_status, review_urls, label_status, label_urls,
         review_dates, dosage_info, supplement_categories, _drug_categories) = result
        if not applications:
            continue
        rows = build_rows(drug_name, applications, indication, review_status, review_urls, label_status,
                           label_urls, review_dates, dosage_info, supplement_categories, all_categories)
        all_rows.extend(rows)

    if not all_rows:
        print("No results found for any of the requested drugs.")
        sys.exit(0)

    build_excel(all_rows, output_path, all_categories)
    print(f"\nDone. {len(all_rows)} row(s) across {len(drug_names)} drug(s) written to: {output_path}")


if __name__ == "__main__":
    main()