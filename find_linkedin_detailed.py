#!/usr/bin/env python3
"""
Deep LinkedIn lookup for contacts still missing a URL after find_linkedin.py.

Two key improvements over the base script:
  1. Search  — tries up to 5 query variants per person (no quotes, name-only
               site-restricted, name+title, email domain, etc.).
  2. Dating  — once a profile URL is found, fetches the page and looks for
               employment date ranges near the company name:
                 "Company · Jan 2020 – Present"  → "No" (still there)
                 "Company · Jan 2020 – Mar 2022" → "YES – Left"
               Falls back to the same date-range search in the DDG snippet
               text when the profile page redirects to LinkedIn login.

Usage:
    python find_linkedin_detailed.py

Reads:   Portland Contacts With LinkedIn.xlsx   (output from find_linkedin.py)
Updates: Portland Contacts With LinkedIn.xlsx   (only rows with an empty LinkedIn URL)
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

INPUT_OUTPUT_FILE = "Portland Contacts With LinkedIn.xlsx"
CHECKPOINT_FILE = "linkedin_detailed_checkpoint.json"

MIN_DELAY = 3.0
MAX_DELAY = 6.5
CHECKPOINT_EVERY = 10

RED_FILL = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF3CC", end_color="FFF3CC", fill_type="solid")

# Regex that matches "Month YYYY – Present" or "Month YYYY – Month YYYY" (and year-only forms).
_MONTH = r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)'
DATE_RANGE_RE = re.compile(
    rf'(?:{_MONTH}\.?\s+)?\d{{4}}\s*[-–—]\s*(Present|(?:{_MONTH}\.?\s+)?\d{{4}})',
    re.IGNORECASE,
)

# Browser-like headers so LinkedIn serves the public profile HTML.
BROWSER_HEADERS = {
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


# ---------------------------------------------------------------------------
# Loading / saving
# ---------------------------------------------------------------------------

def load_not_found(filepath: str) -> list[dict]:
    """Return contacts from the output file that still have no LinkedIn URL."""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    contacts = []
    for r in range(2, ws.max_row + 1):
        first = ws.cell(r, 4).value
        last = ws.cell(r, 5).value
        if not (first or last):
            continue
        if ws.cell(r, 10).value:   # already has a LinkedIn URL
            continue
        contacts.append({
            "row": r,
            "state":   ws.cell(r, 1).value or "",
            "company": ws.cell(r, 2).value or "",
            "website": ws.cell(r, 3).value or "",
            "first":   first or "",
            "last":    last or "",
            "title":   ws.cell(r, 6).value or "",
            "email":   ws.cell(r, 7).value or "",
            "address": ws.cell(r, 8).value or "",
            "county":  ws.cell(r, 9).value or "",
            "linkedin_url":  "",
            "no_longer_flag": "",
            "status": "pending",
        })
    return contacts


def load_checkpoint(contacts: list[dict]) -> list[dict]:
    if not os.path.exists(CHECKPOINT_FILE):
        return contacts
    with open(CHECKPOINT_FILE) as f:
        saved = {d["row"]: d for d in json.load(f)}
    for c in contacts:
        if c["row"] in saved:
            s = saved[c["row"]]
            c["linkedin_url"]   = s.get("linkedin_url", "")
            c["no_longer_flag"] = s.get("no_longer_flag", "")
            c["status"]         = s.get("status", "pending")
    return contacts


def save_checkpoint(contacts: list[dict]) -> None:
    data = [{"row": c["row"], "linkedin_url": c["linkedin_url"],
             "no_longer_flag": c["no_longer_flag"], "status": c["status"]}
            for c in contacts]
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(data, f, indent=2)


def update_workbook(contacts: list[dict]) -> None:
    """Write the LinkedIn URL and flag back into the output file."""
    wb = openpyxl.load_workbook(INPUT_OUTPUT_FILE)
    ws = wb.active
    no_fill = PatternFill(fill_type=None)

    for c in contacts:
        r = c["row"]
        ws.cell(r, 10, c["linkedin_url"])
        ws.cell(r, 11, c["no_longer_flag"])

        if c["no_longer_flag"] in ("YES – Left", "YES – Verify"):
            fill = RED_FILL
        elif c["status"] == "error":
            fill = YELLOW_FILL
        elif c["linkedin_url"]:
            fill = no_fill       # clear any leftover red from the first pass
        else:
            fill = None

        if fill is not None:
            for col in range(1, 12):
                ws.cell(r, col).fill = fill

    wb.save(INPUT_OUTPUT_FILE)


# ---------------------------------------------------------------------------
# Search helpers
# ---------------------------------------------------------------------------

def _email_domain(email: str) -> str:
    if "@" in email:
        domain = email.split("@")[1].lower()
        if domain not in ("gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "icloud.com"):
            return domain
    return ""


def _short(text: str) -> str:
    """Strip common legal suffixes and trailing punctuation."""
    return re.sub(r"\b(LLC|Inc\.?|Corp\.?|Ltd\.?|LLP)\b", "", text, flags=re.IGNORECASE).strip(" ,.")


def build_queries(c: dict) -> list[str]:
    first, last = c["first"], c["last"]
    company = c["company"]
    title   = c["title"]
    domain  = _email_domain(c["email"])

    queries = [
        # 1. Broad — no quotes, plain words
        f'{first} {last} {company} linkedin',
        # 2. Exact name, restricted to linkedin.com/in
        f'"{first} {last}" site:linkedin.com/in',
        # 3. Name + job title (finds them even if they changed company)
        f'"{first} {last}" "{_short(title.split(",")[0])}" linkedin' if title else
        f'"{first} {last}" linkedin profile',
        # 4. Email domain (strong signal for smaller companies)
        f'"{first} {last}" {domain} linkedin' if domain else
        f'{first} {last} "{_short(company)}" linkedin',
        # 5. Short company name, no quotes
        f'{first} {last} {_short(company)} linkedin profile',
    ]
    # Deduplicate while preserving order
    seen, unique = set(), []
    for q in queries:
        if q not in seen:
            seen.add(q)
            unique.append(q)
    return unique


def extract_linkedin_url(results: list[dict]) -> str:
    for r in results:
        m = re.search(r'(https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[^/?&#\s]+)',
                      r.get("href", ""))
        if m:
            return m.group(1)
    return ""


# ---------------------------------------------------------------------------
# Employment-date detection
# ---------------------------------------------------------------------------

def _dates_near_company(text: str, company: str) -> str:
    """
    Find the first date range that appears within 300 characters after a
    company mention in `text`.

    Returns "No", "YES – Left", or "" (no date found near the company).
    """
    needle = company.lower()
    text_lower = text.lower()
    pos = 0
    while True:
        idx = text_lower.find(needle, pos)
        if idx == -1:
            break
        window = text[idx: idx + len(company) + 300]
        for m in DATE_RANGE_RE.finditer(window):
            end_val = m.group(1)
            if "present" in end_val.lower():
                return "No"
            else:
                return "YES – Left"
        pos = idx + 1
    return ""


def check_snippets(company: str, results: list[dict]) -> str:
    """
    Extract employment status from DDG snippet text.

    Priority:
      1. Date ranges near the company name  → "No" or "YES – Left"
      2. Company in result title            → "No"  (title = current employer)
      3. Company in body only              → "YES – Left"  (past experience)
      4. Company absent everywhere         → ""
    """
    needle = company.lower()
    for r in results:
        title    = r.get("title", "")
        body     = r.get("body", "")
        combined = title + " " + body
        if needle not in combined.lower():
            continue
        result = _dates_near_company(combined, company)
        if result:
            return result
        if needle in title.lower():
            return "No"
        return "YES – Left"
    return ""


def fetch_profile(url: str) -> str:
    """
    Fetch a LinkedIn public profile page.
    Returns the HTML string, or "" if LinkedIn redirected to login.
    """
    try:
        resp = requests.get(url, headers=BROWSER_HEADERS, timeout=12, allow_redirects=True)
        final = resp.url
        if any(p in final for p in ("/authwall", "/login", "/signup", "/checkpoint")):
            return ""
        if resp.status_code != 200:
            return ""
        return resp.text
    except Exception:
        return ""


def check_profile_page(html: str, company: str) -> str:
    """
    Parse LinkedIn profile HTML for date ranges near the company name.

    Only returns a definitive "No" or "YES – Left" when actual date ranges
    are found.  Returns "" otherwise so the snippet check can run as a
    fallback instead of short-circuiting on a login-wall page that has the
    company in its meta tags but no dates.
    """
    if not html:
        return ""

    soup = BeautifulSoup(html, "html.parser")
    company_lower = company.lower()

    # 1. JSON-LD structured data
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            raw = json.dumps(json.loads(tag.string))
            if company_lower in raw.lower():
                result = _dates_near_company(raw, company)
                if result:
                    return result   # only definitive date-based results
        except Exception:
            pass

    # 2. Visible page text — return "" when no dates found so the caller
    #    can fall through to snippet-based detection.
    page_text = soup.get_text(separator=" ")
    if company_lower not in page_text.lower():
        return ""
    return _dates_near_company(page_text, company)


# ---------------------------------------------------------------------------
# Core deep-search function
# ---------------------------------------------------------------------------

def deep_search(contact: dict, ddgs: DDGS) -> tuple[str, str]:
    """
    Try up to 5 query variants to find a LinkedIn URL, then determine
    employment status from profile dates.

    Returns (linkedin_url, no_longer_flag).
    """
    company = contact["company"]

    for i, query in enumerate(build_queries(contact)):
        if i > 0:
            time.sleep(random.uniform(1.5, 3.0))

        try:
            results = list(ddgs.text(query, max_results=5))
        except Exception:
            results = []

        url = extract_linkedin_url(results)
        if not url:
            continue

        # Found a URL — try to read employment dates from the profile page.
        html = fetch_profile(url)
        if html:
            flag = check_profile_page(html, company)
            if flag:
                return url, flag

        # Profile page inaccessible — fall back to snippet date analysis.
        flag = check_snippets(company, results)
        if not flag:
            flag = "YES – Verify"   # URL found but status unclear

        return url, flag

    return "", ""   # truly not found after all variants


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    if not os.path.exists(INPUT_OUTPUT_FILE):
        print(f"Error: '{INPUT_OUTPUT_FILE}' not found.")
        print("Run find_linkedin.py first to generate the base output.")
        return

    print(f"Loading contacts from '{INPUT_OUTPUT_FILE}'...")
    contacts = load_not_found(INPUT_OUTPUT_FILE)
    print(f"  {len(contacts)} contacts with no LinkedIn URL.")

    contacts = load_checkpoint(contacts)
    pending    = [c for c in contacts if c["status"] == "pending"]
    done_count = len(contacts) - len(pending)
    print(f"  Already processed: {done_count}  |  Remaining: {len(pending)}")

    if not pending:
        print("All done. Updating workbook...")
        update_workbook(contacts)
        print(f"Updated → {INPUT_OUTPUT_FILE}")
        return

    print("\nStarting deep search (Ctrl+C saves progress)...\n")
    errors = 0

    with DDGS() as ddgs:
        for i, contact in enumerate(pending):
            total_done = done_count + i + 1
            name = f"{contact['first']} {contact['last']}"
            print(
                f"[{total_done}/{len(contacts)}] {name}  @  {contact['company']}",
                end="  ", flush=True,
            )

            try:
                url, flag = deep_search(contact, ddgs)
                contact["linkedin_url"]   = url
                contact["no_longer_flag"] = flag
                contact["status"]         = "done"

                if url:
                    marker = f"FOUND  ({flag or '?'})  {url}"
                else:
                    marker = "still not found"
                print(f"→ {marker}")

            except KeyboardInterrupt:
                print("\n\nInterrupted. Saving progress...")
                save_checkpoint(contacts)
                update_workbook(contacts)
                print(f"Saved → {INPUT_OUTPUT_FILE}")
                return

            except Exception as exc:
                contact["status"] = "error"
                errors += 1
                print(f"→ ERROR: {exc}")

            if (i + 1) % CHECKPOINT_EVERY == 0:
                save_checkpoint(contacts)
                update_workbook(contacts)
                print(f"  ↳ checkpoint ({total_done}/{len(contacts)})")

            time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

    save_checkpoint(contacts)
    update_workbook(contacts)

    found      = sum(1 for c in contacts if c["linkedin_url"])
    missing    = sum(1 for c in contacts if not c["linkedin_url"])
    left       = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Left")
    verify     = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Verify")
    still_here = sum(1 for c in contacts if c["no_longer_flag"] == "No")

    print(f"\n{'='*60}")
    print(f"Complete.")
    print(f"  Found:        {found}")
    print(f"  Still there:  {still_here}  (No)")
    print(f"  Left:         {left}  (YES – Left  — confirmed by dates)")
    print(f"  Verify:       {verify}  (YES – Verify — URL found, dates unclear)")
    print(f"  Not found:    {missing}")
    print(f"  Errors:       {errors}")
    print(f"Updated → {INPUT_OUTPUT_FILE}")


if __name__ == "__main__":
    main()
