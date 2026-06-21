#!/usr/bin/env python3
"""
LinkedIn profile finder + employment verifier — v2 (full pass over ALL contacts).

What's different from v1 / detailed scripts
--------------------------------------------
* Processes every contact, not just those missing a URL.
* For contacts that already have a URL → skips re-searching, goes straight to
  employment verification using that URL.
* For contacts without a URL → up to 5 query variants to find one, then verify.

Employment verification priority
---------------------------------
1. LinkedIn profile page (when served without a login redirect):
     look for date ranges near the company name.
2. Result-title parsing — LinkedIn titles follow the pattern:
     "First Last – Title at Current Company | LinkedIn"
     "First Last – Title – Current Company | LinkedIn"
   Extracting the company segment and fuzzy-matching against the expected company
   gives a reliable signal without needing to fetch the profile page.
3. Date-range patterns in DDG snippet body text.
4. Fallback: "YES – Verify" (URL known, employment status unclear).

no_longer_flag values
----------------------
  "No"           — confirmed still at company
  "YES – Left"   — confirmed left (past end-date in dates, or different company
                   appears in the LinkedIn result title)
  "YES – Verify" — URL found but status could not be determined
  ""             — no LinkedIn URL found at all

Usage
------
    python find_linkedin_v2.py

    # Parallel mode — split across 3 workers (run each in a separate terminal):
    python find_linkedin_v2.py --worker 0 --of 3
    python find_linkedin_v2.py --worker 1 --of 3
    python find_linkedin_v2.py --worker 2 --of 3
    # After all workers finish:
    python merge_checkpoints.py --of 3

Reads from:   Portland Contacts With LinkedIn.xlsx  (col 10 = existing LinkedIn URL)
Writes to:    Portland Contacts With LinkedIn.xlsx  (col 10 = URL, col 11 = flag)
Checkpoint:   linkedin_v2_checkpoint.json  (or linkedin_v2_checkpoint_W.json in parallel mode)
"""

import argparse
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
CHECKPOINT_FILE   = "linkedin_v2_checkpoint.json"

MIN_DELAY       = 3.0
MAX_DELAY       = 7.0
# In parallel mode each worker adds 2 s to its own delays so the aggregate
# DDG request rate stays roughly the same as a single-worker run.
PARALLEL_DELAY_EXTRA = 2.0

INTER_QUERY_MIN = 1.5
INTER_QUERY_MAX = 3.0
CHECKPOINT_EVERY = 10

GREEN_FILL  = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
RED_FILL    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF3CC", end_color="FFF3CC", fill_type="solid")
NO_FILL     = PatternFill(fill_type=None)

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

_MONTH = (
    r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?'
    r'|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)'
)
DATE_RANGE_RE = re.compile(
    rf'(?:{_MONTH}\.?\s+)?\d{{4}}\s*[-–—]\s*(Present|(?:{_MONTH}\.?\s+)?\d{{4}})',
    re.IGNORECASE,
)

_GENERIC_DOMAINS = frozenset({
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com",
    "icloud.com", "aol.com", "live.com", "msn.com",
    "att.net", "comcast.net", "sbcglobal.net", "verizon.net",
    "cox.net", "charter.net", "earthlink.net", "me.com",
})
_LEGAL_SUFFIX_RE = re.compile(
    r'\b(LLC|Inc\.?|Corp\.?|Ltd\.?|LLP|Co\.?|PLC|PLLC|PA|PC|DBA)\b',
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Company fuzzy matching
# ---------------------------------------------------------------------------

def _normalize_company(name: str) -> str:
    name = _LEGAL_SUFFIX_RE.sub("", name)
    name = re.sub(r"[^\w\s]", " ", name)
    return " ".join(name.lower().split())


def _company_in_text(company: str, text: str) -> bool:
    """
    Fuzzy-check whether a company name appears inside a longer text string.
    Handles punctuation differences like 'TangiTek, LLC' vs 'TangiTek LLC'.
    Requires 70%+ of the company's significant words (>3 chars) to appear.
    """
    norm_co   = _normalize_company(company)
    norm_text = _normalize_company(text[:600])
    if not norm_co or not norm_text:
        return False
    if norm_co in norm_text:
        return True
    co_words = [w for w in norm_co.split() if len(w) > 3]
    if not co_words:
        return norm_co in norm_text
    text_words = set(norm_text.split())
    return len([w for w in co_words if w in text_words]) / len(co_words) >= 0.7


def companies_match(expected: str, candidate: str) -> bool:
    e = _normalize_company(expected)
    c = _normalize_company(candidate)
    if not e or not c:
        return False
    if e == c:
        return True
    if e in c or c in e:
        return True
    e_words = set(e.split())
    c_words = set(c.split())
    shorter = e_words if len(e_words) <= len(c_words) else c_words
    longer  = c_words if len(e_words) <= len(c_words) else e_words
    if not shorter:
        return False
    return len(shorter & longer) / len(shorter) >= 0.7


# ---------------------------------------------------------------------------
# LinkedIn result-title parsing
# ---------------------------------------------------------------------------

def check_title(title: str, company: str) -> str:
    """
    Parse the LinkedIn result title for current employer.

    Handles:
      "Name – Title at Company | LinkedIn"   → "at Company" pattern
      "Name – Title – Company | LinkedIn"    → 3-part, last = company
      "Name – Company | LinkedIn"            → 2-part, last = company (if it matches)
    Returns "No", "YES – Left", or "" (inconclusive).
    """
    if re.search(r"\bformer\b", title, re.IGNORECASE):
        return "YES – Left"

    clean = re.sub(r"\s*\|\s*LinkedIn.*$", "", title, flags=re.IGNORECASE).strip()

    # "at Company" is the most explicit signal
    at_match = re.search(r"\bat\s+(.+)$", clean, re.IGNORECASE)
    if at_match:
        title_co = at_match.group(1).strip()
        if companies_match(company, title_co):
            return "No"
        # Title shows a different company but no date range — can't confirm they left
        return ""

    parts = re.split(r"\s*[–—\-]\s*", clean)

    if len(parts) >= 3:
        # "Name – Job Title – Company" → last part is reliably the company
        title_co = parts[-1].strip()
        if companies_match(company, title_co):
            return "No"
        # Different company in title but no date range — inconclusive
        return ""

    if len(parts) == 2:
        # "Name – Company" OR "Name – Job Title"
        # Only conclude "No" if the 2nd part fuzzy-matches the expected company.
        # Don't return "YES – Left" here — it could just be a job title.
        candidate = parts[-1].strip()
        if companies_match(company, candidate):
            return "No"
        # Still check if company appears anywhere else in clean title
        if companies_match(company, clean):
            return "No"
        return ""

    # Single segment — check if company appears in title at all
    if companies_match(company, clean):
        return "No"

    return ""


# ---------------------------------------------------------------------------
# Date-range detection in text
# ---------------------------------------------------------------------------

def dates_near_company(text: str, company: str) -> str:
    """
    Find the first date range within 300 chars after any mention of company.
    Returns "No", "YES – Left", or "" (none found).
    """
    needle = company.lower()
    lower  = text.lower()
    pos = 0
    while True:
        idx = lower.find(needle, pos)
        if idx == -1:
            break
        window = text[idx: idx + len(company) + 300]
        for m in DATE_RANGE_RE.finditer(window):
            if "present" in m.group(1).lower():
                return "No"
            return "YES – Left"
        pos = idx + 1
    return ""


def check_snippets(company: str, results: list[dict]) -> str:
    """
    Scan DDG result titles + bodies for employment clues.

    DDG caches LinkedIn page titles for months — a title like
    "Name – Title at Company | LinkedIn" can persist long after the person
    has left.  Title-alone is therefore NOT a reliable "No" signal.

    Priority (most to least reliable):
      1. Date ranges near company name: "Company · Jan 2020 – Present" → "No"
         or "Company · Jan 2020 – Mar 2023" → "YES – Left"
      2. "Experience: Company ·" body pattern (LinkedIn snippet) → "No"
      3. "former" keyword in title → "YES – Left"
      4. Title-based company match → "YES – Verify" (stale data risk)
    """
    needle = company.lower()
    title_match = ""   # store a title-based hit as a low-confidence fallback

    for r in results:
        title = r.get("title", "")
        body  = r.get("body", "")
        combined = title + " " + body

        # Fast exit: company not mentioned at all → skip
        if needle not in combined.lower():
            # Still capture "former" signal even without company in combined
            if re.search(r"\bformer\b", title, re.IGNORECASE):
                return "YES – Left"
            continue

        # 1. Date ranges (most reliable — actual employment timeline)
        dr = dates_near_company(combined, company)
        if dr:
            return dr

        # 2. "Experience: Company ·" LinkedIn snippet body pattern
        exp_match = re.search(r'Experience:\s*([^·\n]{2,60})', body)
        if exp_match and companies_match(company, exp_match.group(1).strip()):
            return "No"

        # 3. "former" in title
        if re.search(r"\bformer\b", title, re.IGNORECASE):
            return "YES – Left"

        # 4. Title-based check — low confidence, save as fallback only
        tr = check_title(title, company)
        if tr and not title_match:
            title_match = tr   # remember it but don't return yet

    # Only return a title-based "No" as "YES – Verify" since DDG titles are stale.
    # A title-based "YES – Left" is more trustworthy (explicit "former" or different company).
    if title_match == "YES – Left":
        return "YES – Left"
    if title_match == "No":
        return "YES – Verify"

    return ""


# ---------------------------------------------------------------------------
# Profile page fetch + parse
# ---------------------------------------------------------------------------

def fetch_profile(url: str) -> str:
    """Fetch a LinkedIn public profile; returns "" if redirected to login."""
    try:
        resp = requests.get(url, headers=BROWSER_HEADERS, timeout=12, allow_redirects=True)
        if any(p in resp.url for p in ("/authwall", "/login", "/signup", "/checkpoint")):
            return ""
        return resp.text if resp.status_code == 200 else ""
    except Exception:
        return ""


def check_profile_page(html: str, company: str) -> str:
    """
    Parse LinkedIn profile HTML for date ranges near the company name.
    Returns "No", "YES – Left", or "" (inconclusive / no dates found).
    """
    if not html:
        return ""
    soup = BeautifulSoup(html, "html.parser")

    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            raw = json.dumps(json.loads(tag.string))
            if company.lower() in raw.lower():
                result = dates_near_company(raw, company)
                if result:
                    return result
        except Exception:
            pass

    page_text = soup.get_text(separator=" ")
    if company.lower() not in page_text.lower():
        return ""
    return dates_near_company(page_text, company)


# ---------------------------------------------------------------------------
# URL extraction from search results
# ---------------------------------------------------------------------------

def extract_linkedin_url(results: list[dict], first: str = "", last: str = "") -> str:
    """
    Extract a LinkedIn /in/ URL only when the result title contains BOTH the
    person's first and last name — reducing wrong-person matches.
    Returns "" if no name-validated result is found (no fallback).
    """
    first_part = first.lower().split()[0] if first else ""
    for r in results:
        m = re.search(
            r"(https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[^/?&#\s]+)",
            r.get("href", ""),
        )
        if not m:
            continue
        url = m.group(1)
        if last:
            title_lower = r.get("title", "").lower()
            # Require last name; also require first name when available.
            # This prevents accepting wrong profiles when the last name happens
            # to appear in the company name (e.g. "Anne Duyck" @ "Duyck Machine").
            last_ok  = last.lower() in title_lower[:120]
            first_ok = (not first_part) or (first_part in title_lower[:120])
            if last_ok and first_ok:
                return url
        else:
            return url
    return ""


# ---------------------------------------------------------------------------
# Search query builder
# ---------------------------------------------------------------------------

def _email_domain(email: str) -> str:
    if "@" in email:
        d = email.split("@")[1].lower()
        if d not in _GENERIC_DOMAINS:
            return d
    return ""


def _strip_legal(text: str) -> str:
    return _LEGAL_SUFFIX_RE.sub("", text).strip(" ,.")


def build_queries(c: dict) -> list[str]:
    first, last = c["first"], c["last"]
    company     = c["company"]
    title       = c["title"]
    domain      = _email_domain(c["email"])
    short_co    = _strip_legal(company)
    first_title = title.split(",")[0].strip() if title else ""

    raw = [
        # Best: exact name + "linkedin" → DDG returns the right profile with company in title
        f'"{first} {last}" linkedin',
        # Company for disambiguation on common names
        f'{first} {last} {company} linkedin',
        # Short company name variant
        f'{first} {last} {short_co} linkedin',
        # Title-based disambiguation (person changed company but title is stable)
        (f'"{first} {last}" "{first_title}" linkedin'
         if first_title else f'"{first} {last}" linkedin profile'),
        # Email domain signal for small companies
        (f'"{first} {last}" {domain} linkedin'
         if domain else f'"{first} {last}" "{short_co}" site:linkedin.com/in'),
    ]
    seen, unique = set(), []
    for q in raw:
        if q not in seen:
            seen.add(q)
            unique.append(q)
    return unique


# ---------------------------------------------------------------------------
# Core find + verify logic
# ---------------------------------------------------------------------------

def verify_employment(url: str, company: str, ddgs: DDGS,
                      fallback_query: str) -> str:
    """
    Given a known LinkedIn URL, determine if the person is still at company.

    1. Try fetching the profile page directly.
    2. Fall back to a DDG search and parse the title / snippets.
    Returns "No", "YES – Left", "YES – Verify".
    """
    html = fetch_profile(url)
    if html:
        flag = check_profile_page(html, company)
        if flag:
            return flag

    try:
        results = list(ddgs.text(fallback_query, max_results=5))
    except Exception:
        results = []

    flag = check_snippets(company, results)
    return flag or "YES – Verify"


def find_and_verify(contact: dict, ddgs: DDGS) -> tuple[str, str]:
    """
    Returns (linkedin_url, no_longer_flag).

    If an existing URL is present, skips searching and only verifies employment.
    Otherwise runs up to 5 search queries to find a URL, then verifies.
    """
    first, last = contact["first"], contact["last"]
    company     = contact["company"]
    existing    = contact["existing_url"]

    if existing:
        # "Name linkedin" reliably returns the profile with company in title on DDG
        verify_q = f'"{first} {last}" linkedin'
        flag = verify_employment(existing, company, ddgs, verify_q)
        return existing, flag

    for i, query in enumerate(build_queries(contact)):
        if i > 0:
            time.sleep(random.uniform(INTER_QUERY_MIN, INTER_QUERY_MAX))

        try:
            results = list(ddgs.text(query, max_results=5))
        except Exception:
            results = []

        url = extract_linkedin_url(results, first, last)
        if not url:
            continue

        html = fetch_profile(url)
        if html:
            # Profile page accessible — check for company in it
            if company.lower() not in html.lower():
                # Company never appears on this profile → wrong person, try next query
                continue
            flag = check_profile_page(html, company)
            return url, flag or "YES – Verify"

        # Profile not accessible — validate via the specific result that has this URL.
        # Use fuzzy matching so "TangiTek, LLC" matches "TangiTek LLC" etc.
        url_result = next((r for r in results if url in r.get("href", "")), None)
        if url_result:
            url_text = url_result.get("title", "") + " " + url_result.get("body", "")
            if not _company_in_text(company, url_text):
                continue  # Company not in this profile's result — wrong person
        else:
            # URL found but its result isn't in the list — fall back to any result
            if not any(_company_in_text(company,
                                        r.get("title", "") + " " + r.get("body", ""))
                       for r in results):
                continue

        flag = check_snippets(company, results)
        return url, flag or "YES – Verify"

    return "", ""


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_contacts() -> list[dict]:
    wb = openpyxl.load_workbook(INPUT_OUTPUT_FILE)
    ws = wb.active
    contacts = []
    for r in range(2, ws.max_row + 1):
        first = ws.cell(r, 4).value
        last  = ws.cell(r, 5).value
        if not (first or last):
            continue
        existing = ws.cell(r, 10).value or ""
        contacts.append({
            "row":          r,
            "state":        ws.cell(r, 1).value or "",
            "company":      ws.cell(r, 2).value or "",
            "website":      ws.cell(r, 3).value or "",
            "first":        first or "",
            "last":         last  or "",
            "title":        ws.cell(r, 6).value or "",
            "email":        ws.cell(r, 7).value or "",
            "address":      ws.cell(r, 8).value or "",
            "county":       ws.cell(r, 9).value or "",
            "existing_url": existing,
            "linkedin_url": existing,   # start with whatever is already there
            "no_longer_flag": "",
            "status":       "pending",
        })
    return contacts


# ---------------------------------------------------------------------------
# Checkpoint
# ---------------------------------------------------------------------------

def load_checkpoint(contacts: list[dict], checkpoint_file: str = CHECKPOINT_FILE) -> list[dict]:
    if not os.path.exists(checkpoint_file):
        return contacts
    with open(checkpoint_file) as f:
        saved = {d["row"]: d for d in json.load(f)}
    for c in contacts:
        if c["row"] in saved:
            s = saved[c["row"]]
            c["linkedin_url"]    = s.get("linkedin_url", c["existing_url"])
            c["no_longer_flag"]  = s.get("no_longer_flag", "")
            c["status"]          = s.get("status", "pending")
    return contacts


def save_checkpoint(contacts: list[dict], checkpoint_file: str = CHECKPOINT_FILE) -> None:
    data = [
        {
            "row":           c["row"],
            "linkedin_url":  c["linkedin_url"],
            "no_longer_flag": c["no_longer_flag"],
            "status":        c["status"],
        }
        for c in contacts
    ]
    with open(checkpoint_file, "w") as f:
        json.dump(data, f, indent=2)


# ---------------------------------------------------------------------------
# Workbook update
# ---------------------------------------------------------------------------

def update_workbook(contacts: list[dict]) -> None:
    wb = openpyxl.load_workbook(INPUT_OUTPUT_FILE)
    ws = wb.active

    for c in contacts:
        r = c["row"]
        ws.cell(r, 10, c["linkedin_url"])
        ws.cell(r, 11, c["no_longer_flag"])

        flag = c["no_longer_flag"]
        if flag == "No":
            fill = GREEN_FILL
        elif flag == "YES – Left":
            fill = RED_FILL
        elif flag == "YES – Verify":
            fill = YELLOW_FILL
        elif c["status"] == "error":
            fill = YELLOW_FILL
        else:
            fill = NO_FILL

        for col in range(1, 12):
            ws.cell(r, col).fill = fill

    wb.save(INPUT_OUTPUT_FILE)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--worker",     type=int, default=0,
                        help="This worker's index (0-based). Default: 0.")
    parser.add_argument("--of",         type=int, default=1, dest="num_workers",
                        help="Total number of parallel workers. Default: 1 (no parallelism).")
    args = parser.parse_args()

    worker_id   = args.worker
    num_workers = args.num_workers
    parallel    = num_workers > 1

    if parallel and worker_id >= num_workers:
        print(f"Error: --worker must be < --of ({num_workers})")
        return

    checkpoint_file = (
        f"linkedin_v2_checkpoint_{worker_id}.json" if parallel
        else CHECKPOINT_FILE
    )
    min_delay = MIN_DELAY + (PARALLEL_DELAY_EXTRA if parallel else 0)
    max_delay = MAX_DELAY + (PARALLEL_DELAY_EXTRA if parallel else 0)

    if not os.path.exists(INPUT_OUTPUT_FILE):
        print(f"Error: '{INPUT_OUTPUT_FILE}' not found.")
        return

    prefix = f"[worker {worker_id}/{num_workers}] " if parallel else ""
    print(f"{prefix}Loading contacts from '{INPUT_OUTPUT_FILE}'...")
    all_contacts = load_contacts()

    # Each worker takes every num_workers-th contact (interleaved for even load)
    contacts = [c for i, c in enumerate(all_contacts) if i % num_workers == worker_id]

    has_url = sum(1 for c in contacts if c["existing_url"])
    print(f"  This worker's contacts: {len(contacts)}"
          f"  ({has_url} with URL, {len(contacts) - has_url} to search)")

    contacts   = load_checkpoint(contacts, checkpoint_file)
    pending    = [c for c in contacts if c["status"] == "pending"]
    done_count = len(contacts) - len(pending)
    print(f"  Already processed: {done_count}  |  Remaining: {len(pending)}\n")

    if not pending:
        print("All contacts for this worker already processed.")
        if not parallel:
            update_workbook(contacts)
            print(f"Updated → {INPUT_OUTPUT_FILE}")
        else:
            print("Run merge_checkpoints.py --of N when all workers are done.")
        return

    print(f"{prefix}Starting (Ctrl+C saves progress)...\n")
    errors = 0

    with DDGS() as ddgs:
        for i, contact in enumerate(pending):
            total_done = done_count + i + 1
            name = f"{contact['first']} {contact['last']}"
            mode = "verify" if contact["existing_url"] else "search"
            print(
                f"{prefix}[{total_done}/{len(contacts)}] {name}  @  {contact['company']}  [{mode}]",
                end="  ", flush=True,
            )

            try:
                url, flag = find_and_verify(contact, ddgs)
                contact["linkedin_url"]   = url
                contact["no_longer_flag"] = flag
                contact["status"]         = "done"

                label = {
                    "No":           "still there",
                    "YES – Left":   "LEFT",
                    "YES – Verify": "verify",
                    "":             "not found",
                }.get(flag, "?")
                print(f"→ {label}  {url or ''}")

            except KeyboardInterrupt:
                print("\n\nInterrupted. Saving checkpoint...")
                save_checkpoint(contacts, checkpoint_file)
                if not parallel:
                    update_workbook(contacts)
                print(f"Checkpoint saved → {checkpoint_file}")
                return

            except Exception as exc:
                contact["status"] = "error"
                errors += 1
                print(f"→ ERROR: {exc}")

            if (i + 1) % CHECKPOINT_EVERY == 0:
                save_checkpoint(contacts, checkpoint_file)
                if not parallel:
                    update_workbook(contacts)
                print(f"  ↳ checkpoint ({total_done}/{len(contacts)})")

            time.sleep(random.uniform(min_delay, max_delay))

    save_checkpoint(contacts, checkpoint_file)
    if not parallel:
        update_workbook(contacts)

    found      = sum(1 for c in contacts if c["linkedin_url"])
    still_here = sum(1 for c in contacts if c["no_longer_flag"] == "No")
    left       = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Left")
    verify     = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Verify")
    not_found  = sum(1 for c in contacts if not c["linkedin_url"])

    print(f"\n{'=' * 60}")
    print(f"{prefix}Complete.")
    print(f"  URL found:    {found}")
    print(f"  Still there:  {still_here}  (No)")
    print(f"  Left:         {left}  (YES – Left)")
    print(f"  Verify:       {verify}  (YES – Verify)")
    print(f"  Not found:    {not_found}")
    print(f"  Errors:       {errors}")
    if parallel:
        print(f"\nCheckpoint saved → {checkpoint_file}")
        print("Run merge_checkpoints.py --of N when all workers are done.")
    else:
        print(f"Updated → {INPUT_OUTPUT_FILE}")


if __name__ == "__main__":
    main()
