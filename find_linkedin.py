#!/usr/bin/env python3
"""
LinkedIn profile finder for Portland Office Contacts.

Searches DuckDuckGo for each contact's LinkedIn profile.
- Saves progress every 10 contacts (resumable if interrupted).
- Flags rows where the person appears to no longer be at the listed company.
- Highlights flagged rows in red in the output Excel file.

Usage:
    python3 find_linkedin.py

Output:
    Portland Contacts With LinkedIn.xlsx  — results
    linkedin_checkpoint.json              — resume state (auto-used)
"""

import json
import os
import random
import re
import time

import openpyxl
from openpyxl.styles import PatternFill, Font
import requests
from bs4 import BeautifulSoup
from ddgs import DDGS

INPUT_FILE = "Portland Office Contacts-2026-04-19-22-29-02.xlsx"
OUTPUT_FILE = "Portland Contacts With LinkedIn.xlsx"
CHECKPOINT_FILE = "linkedin_checkpoint.json"

# Seconds to wait between DuckDuckGo requests (avoids rate-limiting/blocks).
MIN_DELAY = 2.5
MAX_DELAY = 5.5

# Save checkpoint + partial output every N contacts.
CHECKPOINT_EVERY = 10

RED_FILL = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF3CC", end_color="FFF3CC", fill_type="solid")
HEADER_FONT = Font(bold=True)

HEADERS = [
    "State",
    "Company",
    "Website",
    "First Name",
    "Last Name",
    "Title",
    "Email",
    "Address",
    "County",
    "LinkedIn URL",
    "No Longer At Company",
]


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_contacts(filepath: str) -> list[dict]:
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    contacts = []
    for r in range(15, ws.max_row + 1):
        first = ws.cell(r, 6).value
        last = ws.cell(r, 7).value
        if not (first or last):
            continue
        contacts.append(
            {
                "row": r,
                "state": ws.cell(r, 2).value or "",
                "company": ws.cell(r, 4).value or "",
                "website": ws.cell(r, 5).value or "",
                "first": first or "",
                "last": last or "",
                "title": ws.cell(r, 8).value or "",
                "email": ws.cell(r, 9).value or "",
                "address": ws.cell(r, 10).value or "",
                "county": ws.cell(r, 11).value or "",
                # Filled in during search
                "linkedin_url": "",
                "no_longer_flag": "",   # "YES – Verify", "No", ""
                "status": "pending",    # pending | done | error
            }
        )
    return contacts


# ---------------------------------------------------------------------------
# Checkpoint helpers
# ---------------------------------------------------------------------------

def load_checkpoint(contacts: list[dict]) -> list[dict]:
    if not os.path.exists(CHECKPOINT_FILE):
        return contacts
    with open(CHECKPOINT_FILE) as f:
        saved = {d["row"]: d for d in json.load(f)}
    for c in contacts:
        if c["row"] in saved:
            s = saved[c["row"]]
            c["linkedin_url"] = s.get("linkedin_url", "")
            c["no_longer_flag"] = s.get("no_longer_flag", "")
            c["status"] = s.get("status", "pending")
    return contacts


def save_checkpoint(contacts: list[dict]) -> None:
    data = [
        {
            "row": c["row"],
            "linkedin_url": c["linkedin_url"],
            "no_longer_flag": c["no_longer_flag"],
            "status": c["status"],
        }
        for c in contacts
    ]
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(data, f, indent=2)


# ---------------------------------------------------------------------------
# Search logic
# ---------------------------------------------------------------------------

# Matches "Jan 2020 – Present", "2019 – 2022", "March 2018 – Dec 2021", etc.
_MONTH = r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)'
_DATE_RANGE_RE = re.compile(
    rf'(?:{_MONTH}\.?\s+)?\d{{4}}\s*[-–—]\s*(Present|(?:{_MONTH}\.?\s+)?\d{{4}})',
    re.IGNORECASE,
)

_BROWSER_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "DNT": "1",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
}


def _extract_linkedin(results: list[dict]) -> str:
    for r in results:
        m = re.search(r"(https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[^/?&#\s]+)",
                      r.get("href", ""))
        if m:
            return m.group(1)
    return ""


def _dates_near_company(text: str, company: str) -> str:
    """
    Scan up to 300 chars after each occurrence of the company name for a
    date range.  Returns "No" (Present), "YES – Left" (past end date), or "".
    """
    needle = company.lower()
    lower  = text.lower()
    pos = 0
    while True:
        idx = lower.find(needle, pos)
        if idx == -1:
            break
        window = text[idx: idx + len(company) + 300]
        for m in _DATE_RANGE_RE.finditer(window):
            if "present" in m.group(1).lower():
                return "No"
            return "YES – Left"
        pos = idx + 1
    return ""


def _fetch_profile(url: str) -> str:
    """Fetch a LinkedIn public profile page; returns "" if redirected to login."""
    try:
        resp = requests.get(url, headers=_BROWSER_HEADERS, timeout=12, allow_redirects=True)
        if any(p in resp.url for p in ("/authwall", "/login", "/signup", "/checkpoint")):
            return ""
        return resp.text if resp.status_code == 200 else ""
    except Exception:
        return ""


def _check_profile_page(html: str, company: str) -> str:
    """
    Parse LinkedIn profile HTML for date ranges near the company name.

    Only returns a definitive "No" or "YES – Left" when actual date ranges are
    found.  Returns "" (uncertain) when the company appears but has no dates —
    this lets the snippet-based check run as a fallback rather than short-
    circuiting to "YES – Verify" on a login-wall page that contains the
    company name in its meta tags.
    """
    if not html:
        return ""
    soup = BeautifulSoup(html, "html.parser")

    # Try JSON-LD structured data first
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            raw = json.dumps(json.loads(tag.string))
            if company.lower() in raw.lower():
                result = _dates_near_company(raw, company)
                if result:
                    return result   # only definitive date-based results
        except Exception:
            pass

    page_text = soup.get_text(separator=" ")
    if company.lower() not in page_text.lower():
        return ""
    return _dates_near_company(page_text, company)  # "" if no dates found


def _check_snippets(company: str, results: list[dict]) -> str:
    """
    Extract employment status from DDG snippet text.

    Priority:
      1. Date ranges near the company name  → definitive "No" or "YES – Left"
      2. Company appears in result title    → "No"  (title = current employer)
      3. Company in body only              → "YES – Left"  (past experience)
      4. Company absent from all results   → ""  (can't tell)
    """
    needle = company.lower()
    for r in results:
        title   = r.get("title", "")
        body    = r.get("body", "")
        combined = title + " " + body
        if needle not in combined.lower():
            continue
        # Date ranges take precedence
        result = _dates_near_company(combined, company)
        if result:
            return result
        # No dates — use title vs body position as signal
        if needle in title.lower():
            return "No"        # title shows current employer
        return "YES – Left"    # body only → past experience
    return ""


def search_linkedin(contact: dict, ddgs: DDGS) -> tuple[str, str]:
    """
    Return (linkedin_url, no_longer_flag).

    no_longer_flag values:
        ""             — LinkedIn not found
        "No"           — date range shows company with "Present"
        "YES – Left"   — date range shows company with a past end date
        "YES – Verify" — URL found but no parseable dates available
    """
    name    = f"{contact['first']} {contact['last']}".strip()
    company = contact["company"].strip()

    # Query 1: exact-ish match
    q1 = f'"{name}" "{company}" site:linkedin.com/in'
    try:
        r1 = list(ddgs.text(q1, max_results=5))
    except Exception:
        r1 = []

    url = _extract_linkedin(r1)

    # Query 2: broader fallback if query 1 missed
    if not url:
        time.sleep(random.uniform(1.0, 2.0))
        q2 = f"{name} {company} linkedin profile"
        try:
            r2 = list(ddgs.text(q2, max_results=5))
        except Exception:
            r2 = []
        url = _extract_linkedin(r2)
        results_used = r2
    else:
        results_used = r1

    if not url:
        return "", ""

    # 1. Try to read actual employment dates from the profile page.
    html = _fetch_profile(url)
    if html:
        flag = _check_profile_page(html, company)
        if flag:
            return url, flag

    # 2. Fall back to date patterns in the DDG snippet text.
    flag = _check_snippets(company, results_used)
    return url, flag or "YES – Verify"


# ---------------------------------------------------------------------------
# Output writing
# ---------------------------------------------------------------------------

def write_output(contacts: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Contacts With LinkedIn"

    # Header row
    for col, header in enumerate(HEADERS, 1):
        cell = ws.cell(1, col, header)
        cell.font = HEADER_FONT

    # Freeze header row
    ws.freeze_panes = "A2"

    for row_idx, c in enumerate(contacts, 2):
        values = [
            c["state"],
            c["company"],
            c["website"],
            c["first"],
            c["last"],
            c["title"],
            c["email"],
            c["address"],
            c["county"],
            c["linkedin_url"],
            c["no_longer_flag"],
        ]
        for col, val in enumerate(values, 1):
            ws.cell(row_idx, col, val)

        # Highlight rows by status
        if c["no_longer_flag"] in ("YES – Left", "YES – Verify"):
            fill = RED_FILL
        elif c["status"] == "error":
            fill = YELLOW_FILL
        else:
            fill = None

        if fill:
            for col in range(1, len(HEADERS) + 1):
                ws.cell(row_idx, col).fill = fill

    # Auto-fit column widths (approximate)
    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=0)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)

    wb.save(OUTPUT_FILE)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    print(f"Loading contacts from '{INPUT_FILE}'...")
    contacts = load_contacts(INPUT_FILE)
    print(f"  {len(contacts)} contacts loaded.")

    contacts = load_checkpoint(contacts)

    pending = [c for c in contacts if c["status"] == "pending"]
    done_count = len(contacts) - len(pending)
    print(f"  Already processed: {done_count}  |  Remaining: {len(pending)}")

    if not pending:
        print("All contacts already processed. Writing final output...")
        write_output(contacts)
        print(f"Saved → {OUTPUT_FILE}")
        return

    print("\nStarting LinkedIn search (Ctrl+C to pause — progress is saved)...\n")

    errors = 0

    with DDGS() as ddgs:
        for i, contact in enumerate(pending):
            total_done = done_count + i + 1
            name = f"{contact['first']} {contact['last']}"
            print(
                f"[{total_done}/{len(contacts)}] {name}  @  {contact['company']}",
                end="  ",
                flush=True,
            )

            try:
                url, flag = search_linkedin(contact, ddgs)
                contact["linkedin_url"] = url
                contact["no_longer_flag"] = flag
                contact["status"] = "done"

                if url:
                    label = {"No": "still there", "YES – Left": "LEFT", "YES – Verify": "verify"}.get(flag, "?")
                    marker = f"FOUND ({label})"
                else:
                    marker = "not found"
                print(f"→ {marker}  {url or ''}")

            except KeyboardInterrupt:
                print("\n\nInterrupted by user. Saving progress...")
                save_checkpoint(contacts)
                write_output(contacts)
                print(f"Checkpoint → {CHECKPOINT_FILE}")
                print(f"Partial output → {OUTPUT_FILE}")
                return

            except Exception as exc:
                contact["status"] = "error"
                contact["linkedin_url"] = ""
                contact["no_longer_flag"] = ""
                errors += 1
                print(f"→ ERROR: {exc}")

            # Periodic checkpoint
            if (i + 1) % CHECKPOINT_EVERY == 0:
                save_checkpoint(contacts)
                write_output(contacts)
                print(f"  ↳ checkpoint saved ({total_done}/{len(contacts)})")

            # Rate-limit delay
            time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

    # Final save
    save_checkpoint(contacts)
    write_output(contacts)

    found      = sum(1 for c in contacts if c["linkedin_url"])
    still_here = sum(1 for c in contacts if c["no_longer_flag"] == "No")
    left       = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Left")
    verify     = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Verify")
    print(f"\n{'='*60}")
    print(f"Complete.  Total: {len(contacts)}  |  Found: {found}  |  Still there: {still_here}  |  Left: {left}  |  Verify: {verify}  |  Errors: {errors}")
    print(f"Output → {OUTPUT_FILE}")
    print(f"Checkpoint → {CHECKPOINT_FILE}")


if __name__ == "__main__":
    main()
