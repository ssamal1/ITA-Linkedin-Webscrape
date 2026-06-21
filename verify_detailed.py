#!/usr/bin/env python3
"""
Deep verification pass for contacts still flagged "YES – Verify".

Runs after find_linkedin_v2.py.  Targets only rows where col 11 = "YES – Verify".

Every "YES – Verify" contact already has a LinkedIn URL — we just couldn't
confirm whether they're currently at the company.  This script uses four
stages to resolve that question, in order of reliability:

Stage 1 — LinkedIn slug search (primary)
    Search the profile slug directly in DDG: `linkedin.com/in/{slug}`
    DDG returns the profile's own snippet — title "Name – Title – Company |
    LinkedIn" and body "Experience: Company · ..." — both sourced from
    LinkedIn's own profile data.  Only accepts results that contain the
    profile slug in the href (confirming it's the right profile).

Stage 2 — Mobile / alternate LinkedIn profile fetch
    Try the profile URL with a mobile User-Agent, which occasionally bypasses
    the desktop auth wall and serves parseable profile HTML with date ranges.

Stage 3 — Company team-page scrape (conservative)
    Fetch pages whose URL contains /team, /staff, /people, etc. and look for
    the person's first + last name.  ONLY used for team-structured pages —
    not the site root or blog — to avoid false positives from old mentions.

Stage 4 — Broader DDG (fallback)
    Three additional query angles without LinkedIn restrictions:
      a. "Name" "Company"   (any web mention, incl. bios and press releases)
      b. "Name" site:domain (company's own site via DDG index)
      c. "Name" "Company" linkedin  (exact company in quotes)

Flag values after this pass
----------------------------
  "No"           — confirmed still at company
  "YES – Left"   — confirmed left
  "YES – Verify" — still unresolved (all stages inconclusive)

Usage
------
    python verify_detailed.py

Reads/writes: Portland Contacts With LinkedIn.xlsx  (col 11 = flag)
Checkpoint:   linkedin_verify_checkpoint.json
"""

import json
import os
import random
import re
import time

import openpyxl
from openpyxl.styles import PatternFill
import requests
from bs4 import BeautifulSoup
from ddgs import DDGS

INPUT_OUTPUT_FILE = "Portland Contacts With LinkedIn.xlsx"
CHECKPOINT_FILE   = "linkedin_verify_checkpoint.json"

MIN_DELAY        = 2.5
MAX_DELAY        = 5.5
INTER_QUERY_MIN  = 1.5
INTER_QUERY_MAX  = 3.0
PAGE_DELAY       = 0.8
CHECKPOINT_EVERY = 10

GREEN_FILL  = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
RED_FILL    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFF3CC", end_color="FFF3CC", fill_type="solid")

DESKTOP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "DNT": "1",
    "Connection": "keep-alive",
}
MOBILE_HEADERS = {
    **DESKTOP_HEADERS,
    "User-Agent": (
        "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) "
        "AppleWebKit/605.1.15 (KHTML, like Gecko) "
        "Version/17.0 Mobile/15E148 Safari/604.1"
    ),
}

_MONTH = (
    r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?'
    r'|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)'
)
DATE_RANGE_RE = re.compile(
    rf'(?:{_MONTH}\.?\s+)?\d{{4}}\s*[-–—]\s*(Present|(?:{_MONTH}\.?\s+)?\d{{4}})',
    re.IGNORECASE,
)
_LEGAL_SUFFIX_RE = re.compile(
    r'\b(LLC|Inc\.?|Corp\.?|Ltd\.?|LLP|Co\.?|PLC|PLLC|PA|PC|DBA)\b',
    re.IGNORECASE,
)
_GENERIC_DOMAINS = frozenset({
    "gmail.com", "yahoo.com", "hotmail.com", "outlook.com",
    "icloud.com", "aol.com", "live.com", "msn.com",
})

# Only accept website results from these clearly-structured team pages
TEAM_URL_KEYWORDS = (
    "/team", "/our-team", "/meet-the-team", "/meet-our-team",
    "/staff", "/people", "/employees", "/about/team", "/about/staff",
)


# ---------------------------------------------------------------------------
# Shared helpers (mirror of find_linkedin_v2)
# ---------------------------------------------------------------------------

def _normalize_company(name: str) -> str:
    name = _LEGAL_SUFFIX_RE.sub("", name)
    name = re.sub(r"[^\w\s]", " ", name)
    return " ".join(name.lower().split())


def companies_match(expected: str, candidate: str) -> bool:
    e = _normalize_company(expected)
    c = _normalize_company(candidate)
    if not e or not c:
        return False
    if e == c or e in c or c in e:
        return True
    e_w = set(e.split())
    c_w = set(c.split())
    shorter = e_w if len(e_w) <= len(c_w) else c_w
    longer  = c_w if len(e_w) <= len(c_w) else e_w
    return bool(shorter) and len(shorter & longer) / len(shorter) >= 0.7


def dates_near_company(text: str, company: str) -> str:
    needle = company.lower()
    lower  = text.lower()
    pos = 0
    while True:
        idx = lower.find(needle, pos)
        if idx == -1:
            break
        window = text[idx: idx + len(company) + 300]
        for m in DATE_RANGE_RE.finditer(window):
            return "No" if "present" in m.group(1).lower() else "YES – Left"
        pos = idx + 1
    return ""


def check_title(title: str, company: str) -> str:
    """
    Parse a LinkedIn result title for current employer.
    Handles: "Name – Title at Company", "Name – Title – Company", "Name – Company".
    Returns "No", "YES – Left", or "" (inconclusive).
    """
    if re.search(r"\bformer\b", title, re.IGNORECASE):
        return "YES – Left"
    clean = re.sub(r"\s*\|\s*LinkedIn.*$", "", title, flags=re.IGNORECASE).strip()
    at_m  = re.search(r"\bat\s+(.+)$", clean, re.IGNORECASE)
    if at_m:
        if companies_match(company, at_m.group(1).strip()):
            return "No"
        return ""   # different company in title but no date range — inconclusive
    parts = re.split(r"\s*[–—\-]\s*", clean)
    if len(parts) >= 3:
        if companies_match(company, parts[-1].strip()):
            return "No"
        return ""   # different company in title but no date range — inconclusive
    if len(parts) == 2:
        candidate = parts[-1].strip()
        if companies_match(company, candidate) or companies_match(company, clean):
            return "No"
        return ""
    return "No" if companies_match(company, clean) else ""


def check_snippets(company: str, results: list[dict]) -> str:
    """
    Scan DDG result titles + bodies for employment signals.

    Title-alone is NOT returned as "No" — DDG caches LinkedIn titles for
    months, making them stale for recently-departed employees.  A title match
    is only used as a fallback "YES – Verify" signal.
    """
    needle = company.lower()
    title_match = ""

    for r in results:
        title = r.get("title", "")
        body  = r.get("body",  "")
        combined = title + " " + body

        if needle not in combined.lower():
            if re.search(r"\bformer\b", title, re.IGNORECASE):
                return "YES – Left"
            continue

        # Date ranges are the most reliable signal
        dr = dates_near_company(combined, company)
        if dr:
            return dr

        # "Experience: Company ·" body pattern
        exp_m = re.search(r'Experience:\s*([^·\n]{2,60})', body)
        if exp_m and companies_match(company, exp_m.group(1).strip()):
            return "No"

        if re.search(r"\bformer\b", title, re.IGNORECASE):
            return "YES – Left"

        # Title match — stale-data risk; save as low-confidence fallback
        tr = check_title(title, company)
        if tr and not title_match:
            title_match = tr

    if title_match == "YES – Left":
        return "YES – Left"
    if title_match == "No":
        return "YES – Verify"
    return ""


# ---------------------------------------------------------------------------
# Generic URL fetcher
# ---------------------------------------------------------------------------

def fetch_url(url: str, headers: dict = DESKTOP_HEADERS, timeout: int = 10) -> str:
    try:
        resp = requests.get(url, headers=headers, timeout=timeout, allow_redirects=True)
        return resp.text if resp.status_code == 200 else ""
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Domain helpers
# ---------------------------------------------------------------------------

def _extract_domain(raw: str) -> str:
    raw = raw.strip().lower()
    raw = re.sub(r'^https?://', '', raw)
    raw = re.sub(r'^www\.', '', raw)
    raw = raw.split('/')[0].split('?')[0]
    return raw if '.' in raw else ""


def _get_domain(contact: dict) -> str:
    if contact.get("website"):
        d = _extract_domain(contact["website"])
        if d:
            return d
    if "@" in contact.get("email", ""):
        d = contact["email"].split("@")[1].lower()
        if d not in _GENERIC_DOMAINS:
            return d
    return ""


def _get_slug(linkedin_url: str) -> str:
    m = re.search(r'linkedin\.com/in/([^/?&#\s]+)', linkedin_url or "")
    return m.group(1) if m else ""


# ---------------------------------------------------------------------------
# Stage 1: LinkedIn slug search
# ---------------------------------------------------------------------------

def check_linkedin_slug(contact: dict, ddgs: DDGS) -> str:
    """
    Search `linkedin.com/in/{slug}` in DDG.

    DDG returns the profile's own title ("Name – Title – Company | LinkedIn")
    and body ("Experience: Company · ...") sourced directly from LinkedIn.
    Only uses results whose href contains the profile slug, confirming it's
    the right profile and not a random LinkedIn page.

    Unlike the generic check_snippets, title-based matches ARE trusted here
    because the result's href is pinned to this person's exact profile URL —
    so the DDG title directly reflects their current LinkedIn headline.
    """
    slug    = _get_slug(contact["linkedin_url"])
    company = contact["company"]
    if not slug:
        return ""

    try:
        results = list(ddgs.text(f'linkedin.com/in/{slug}', max_results=5))
    except Exception:
        return ""

    # Only accept results whose href contains the profile slug.
    slug_results = [r for r in results if slug.lower() in r.get("href", "").lower()]
    if not slug_results:
        return ""

    for r in slug_results:
        title    = r.get("title", "")
        body     = r.get("body",  "")
        combined = title + " " + body

        # Date ranges are the strongest signal
        dr = dates_near_company(combined, company)
        if dr:
            return dr

        # "Experience: Company ·" body pattern
        exp_m = re.search(r'Experience:\s*([^·\n]{2,60})', body)
        if exp_m and companies_match(company, exp_m.group(1).strip()):
            return "No"

        if re.search(r"\bformer\b", title, re.IGNORECASE):
            return "YES – Left"

        # Title-based check: trusted here because this result IS the person's
        # own profile page entry in DDG — not a generic cached web mention.
        tr = check_title(title, company)
        if tr:
            return tr

    return ""


# ---------------------------------------------------------------------------
# Stage 2: Mobile / alternate LinkedIn profile fetch
# ---------------------------------------------------------------------------

def try_mobile_linkedin(contact: dict) -> str:
    """
    Fetch the LinkedIn profile with a mobile User-Agent.
    Mobile LinkedIn occasionally bypasses the desktop auth redirect and serves
    parseable profile HTML containing employment date ranges.
    """
    slug    = _get_slug(contact["linkedin_url"])
    company = contact["company"]
    if not slug:
        return ""

    url = f"https://www.linkedin.com/in/{slug}/"
    try:
        resp = requests.get(url, headers=MOBILE_HEADERS, timeout=12, allow_redirects=True)
        if any(p in resp.url for p in ("/authwall", "/login", "/signup", "/checkpoint")):
            return ""
        if resp.status_code != 200 or company.lower() not in resp.text.lower():
            return ""
        html = resp.text
    except Exception:
        return ""

    soup = BeautifulSoup(html, "html.parser")

    # JSON-LD structured data first — most reliable source of date ranges
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            raw = json.dumps(json.loads(tag.string))
            if company.lower() in raw.lower():
                flag = dates_near_company(raw, company)
                if flag:
                    return flag
        except Exception:
            pass

    return dates_near_company(soup.get_text(separator=" "), company)


# ---------------------------------------------------------------------------
# Stage 3: Company team-page scrape (conservative)
# ---------------------------------------------------------------------------

def check_company_website(contact: dict) -> str:
    """
    Only fetch pages whose URL contains a team/staff/people keyword.
    Accept "No" only when both first AND last name appear on such a page.
    Does NOT check the site root or generic /about pages to avoid false
    positives from blog posts, testimonials, or outdated press mentions.
    """
    domain = _get_domain(contact)
    if not domain:
        return ""

    first_l = contact["first"].lower()
    last_l  = contact["last"].lower()
    if not first_l or not last_l:
        return ""

    for path in TEAM_URL_KEYWORDS:
        url  = f"https://{domain}{path}"
        html = fetch_url(url)
        if not html:
            time.sleep(PAGE_DELAY)
            continue

        text = BeautifulSoup(html, "html.parser").get_text(separator=" ").lower()
        if first_l in text and last_l in text:
            return "No"

        time.sleep(PAGE_DELAY)

    return ""


# ---------------------------------------------------------------------------
# Stage 4: Broader DDG queries
# ---------------------------------------------------------------------------

def broader_ddg_search(contact: dict, ddgs: DDGS) -> str:
    """
    Three query angles that bypass LinkedIn's search restrictions:
      a. "Name" "Company"           — any web mention
      b. "Name" site:domain         — company's own site
      c. "Name" "Company" linkedin  — exact company name with linkedin
    """
    first, last = contact["first"], contact["last"]
    company     = contact["company"]
    domain      = _get_domain(contact)
    short_co    = _LEGAL_SUFFIX_RE.sub("", company).strip(" ,.")

    queries = [
        f'"{first} {last}" "{short_co}"',
        (f'"{first} {last}" site:{domain}'
         if domain else f'"{first} {last}" "{short_co}" -site:linkedin.com'),
        f'"{first} {last}" "{short_co}" linkedin',
    ]

    for i, q in enumerate(queries):
        if i > 0:
            time.sleep(random.uniform(INTER_QUERY_MIN, INTER_QUERY_MAX))
        try:
            results = list(ddgs.text(q, max_results=6))
        except Exception:
            continue
        flag = check_snippets(company, results)
        if flag:
            return flag

        # Catch "Name is the [title] at Company" prose patterns
        for r in results:
            combined = (r.get("title", "") + " " + r.get("body", "")).lower()
            if last.lower() not in combined:
                continue
            if re.search(
                rf'{re.escape(first.lower())}.*?{re.escape(last.lower())}.*?'
                rf'(?:is|serves as|currently).*?{re.escape(_normalize_company(company))}',
                combined,
            ):
                return "No"

    return ""


# ---------------------------------------------------------------------------
# Per-contact orchestration
# ---------------------------------------------------------------------------

def deep_verify(contact: dict, ddgs: DDGS) -> str:
    """
    Run all four stages in order; return the first definitive flag found.
    """
    # Stage 1: LinkedIn slug search — LinkedIn's own data via DDG
    flag = check_linkedin_slug(contact, ddgs)
    if flag:
        return flag, "slug"

    # Stage 2: Mobile LinkedIn profile fetch — may expose date ranges
    flag = try_mobile_linkedin(contact)
    if flag:
        return flag, "mobile-li"

    # Stage 3: Company team-page scrape — conservative, team URLs only
    flag = check_company_website(contact)
    if flag:
        return flag, "website"

    # Stage 4: Broader DDG queries — fallback
    time.sleep(random.uniform(INTER_QUERY_MIN, INTER_QUERY_MAX))
    flag = broader_ddg_search(contact, ddgs)
    if flag:
        return flag, "ddg"

    return "", ""


# ---------------------------------------------------------------------------
# Data loading / saving
# ---------------------------------------------------------------------------

def load_verify_contacts() -> list[dict]:
    wb = openpyxl.load_workbook(INPUT_OUTPUT_FILE)
    ws = wb.active
    contacts = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 11).value != "YES – Verify":
            continue
        first = ws.cell(r, 4).value
        last  = ws.cell(r, 5).value
        if not (first or last):
            continue
        contacts.append({
            "row":          r,
            "first":        first or "",
            "last":         last  or "",
            "company":      ws.cell(r, 2).value or "",
            "website":      ws.cell(r, 3).value or "",
            "email":        ws.cell(r, 7).value or "",
            "linkedin_url": ws.cell(r, 10).value or "",
            "no_longer_flag": "YES – Verify",
            "status":       "pending",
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
            c["no_longer_flag"] = s.get("no_longer_flag", "YES – Verify")
            c["status"]         = s.get("status", "pending")
    return contacts


def save_checkpoint(contacts: list[dict]) -> None:
    data = [{"row": c["row"], "no_longer_flag": c["no_longer_flag"],
             "status": c["status"]}
            for c in contacts]
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(data, f, indent=2)


def update_workbook(contacts: list[dict]) -> None:
    wb = openpyxl.load_workbook(INPUT_OUTPUT_FILE)
    ws = wb.active
    for c in contacts:
        r    = c["row"]
        flag = c["no_longer_flag"]
        ws.cell(r, 11, flag)
        if flag == "No":
            fill = GREEN_FILL
        elif flag == "YES – Left":
            fill = RED_FILL
        else:
            fill = YELLOW_FILL
        for col in range(1, 12):
            ws.cell(r, col).fill = fill
    wb.save(INPUT_OUTPUT_FILE)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    if not os.path.exists(INPUT_OUTPUT_FILE):
        print(f"Error: '{INPUT_OUTPUT_FILE}' not found.")
        return

    print(f"Loading 'YES – Verify' contacts from '{INPUT_OUTPUT_FILE}'...")
    contacts = load_verify_contacts()
    print(f"  Found {len(contacts)} contacts to deep-verify.")

    contacts   = load_checkpoint(contacts)
    pending    = [c for c in contacts if c["status"] == "pending"]
    done_count = len(contacts) - len(pending)
    print(f"  Already processed: {done_count}  |  Remaining: {len(pending)}\n")

    if not pending:
        print("All done. Updating workbook...")
        update_workbook(contacts)
        print(f"Updated → {INPUT_OUTPUT_FILE}")
        return

    print("Starting deep verification (Ctrl+C saves progress)...\n")
    resolved = 0
    errors   = 0

    with DDGS() as ddgs:
        for i, contact in enumerate(pending):
            total_done = done_count + i + 1
            name = f"{contact['first']} {contact['last']}"
            print(f"[{total_done}/{len(contacts)}] {name}  @  {contact['company']}",
                  end="  ", flush=True)

            try:
                flag, source = deep_verify(contact, ddgs)

                if flag and flag != "YES – Verify":
                    contact["no_longer_flag"] = flag
                    resolved += 1
                    label = {"No": "still there", "YES – Left": "LEFT"}.get(flag, flag)
                    print(f"→ {label}  [{source}]")
                else:
                    print("→ still unresolved")

                contact["status"] = "done"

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
                print(f"  ↳ checkpoint ({total_done}/{len(contacts)},  resolved: {resolved})")

            time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

    save_checkpoint(contacts)
    update_workbook(contacts)

    still_verify = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Verify")
    no_count     = sum(1 for c in contacts if c["no_longer_flag"] == "No")
    left_count   = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Left")

    print(f"\n{'=' * 60}")
    print(f"Deep verification complete.")
    print(f"  Resolved — still there  (No):       {no_count}")
    print(f"  Resolved — left         (YES–Left):  {left_count}")
    print(f"  Still unresolved        (YES–Verify):{still_verify}")
    print(f"  Errors:                              {errors}")
    print(f"Updated → {INPUT_OUTPUT_FILE}")


if __name__ == "__main__":
    main()
