# LinkedIn Profile Finder

Automatically finds LinkedIn profiles for a list of business contacts and flags whether each person is still employed at their listed company.

---

## What it does

Starting from an Excel spreadsheet of Oregon business contacts (name, company, email, website), the toolchain:

1. Searches DuckDuckGo for each person's LinkedIn profile URL
2. Tries to confirm their current employment status using:
   - LinkedIn profile page HTML (when accessible without login)
   - DDG snippet date ranges (`"Company · Jan 2020 – Present"`)
   - LinkedIn result title parsing (`"Name – Title at Company | LinkedIn"`)
   - Company team-page scraping
3. Writes results back to a new spreadsheet with colour-coded rows

### Employment flag values

| Flag | Meaning | Row colour |
|------|---------|------------|
| `No` | Confirmed still at the listed company | Green |
| `YES – Left` | Confirmed departed (past end-date in employment dates) | Red |
| `YES – Verify` | LinkedIn URL found but employment status could not be confirmed | Yellow |
| *(blank)* | No LinkedIn profile found | No colour |

---

## Files

### Input
| File | Description |
|------|-------------|
| `Portland Office Contacts-2026-04-19-22-29-02.xlsx` | Source spreadsheet. Columns: State, Company, Website, First Name, Last Name, Title, Email, Address, County (read from row 15 onward). |

### Output
| File | Description |
|------|-------------|
| `Portland Contacts With LinkedIn.xlsx` | Results spreadsheet. Same columns as input plus col 10 (LinkedIn URL) and col 11 (employment flag). Colour-coded by status. |

### Scripts

| Script | Purpose |
|--------|---------|
| `find_linkedin_v2.py` | **Main script.** Full pass over every contact — searches for a LinkedIn URL if none exists, then verifies current employment. Supports parallel workers. |
| `verify_detailed.py` | **Deep verification pass.** Targets only contacts still flagged `YES – Verify` after the main pass. Runs four additional stages to try to resolve the status. |
| `merge_checkpoints.py` | **Parallel-run utility.** Merges the per-worker checkpoint files produced by a parallel run into one and writes the final spreadsheet. |
| `reset_spreadsheet.py` | **Reset utility.** Clears the LinkedIn URL (col 10), flag (col 11), and row colours from the output spreadsheet so you can start a fresh run. |
| `find_linkedin.py` | *(v1 — superseded by v2)* First-generation search script. Reads from the raw input file and writes a new output file. |
| `find_linkedin_detailed.py` | *(v1 — superseded by v2)* Supplementary v1 script that ran a deeper search on contacts that v1 could not find. |

### Checkpoint files

Each script saves progress to a JSON checkpoint every 10 contacts so a run can be resumed after an interruption.

| File | Created by |
|------|-----------|
| `linkedin_v2_checkpoint.json` | `find_linkedin_v2.py` (single-worker mode) |
| `linkedin_v2_checkpoint_0.json` … `_N.json` | `find_linkedin_v2.py` (parallel mode, one file per worker) |
| `linkedin_verify_checkpoint.json` | `verify_detailed.py` |

---

## How to run

### Prerequisites

```bash
pip install openpyxl requests beautifulsoup4 ddgs
```

---

### Standard run (single machine, sequential)

**Step 1 — Reset** *(skip if running for the first time)*
```bash
python3 reset_spreadsheet.py
rm -f linkedin_v2_checkpoint*.json linkedin_verify_checkpoint.json
```

**Step 2 — Main pass** (~8–10 hours for ~5 800 contacts)
```bash
python3 find_linkedin_v2.py
```

**Step 3 — Deep verification pass**
```bash
python3 verify_detailed.py
```

---

### Parallel run (3× faster)

Open **3 terminal tabs** and run one worker in each:

```bash
# Tab 1
python3 find_linkedin_v2.py --worker 0 --of 3

# Tab 2
python3 find_linkedin_v2.py --worker 1 --of 3

# Tab 3
python3 find_linkedin_v2.py --worker 2 --of 3
```

After **all three workers finish**, merge and write the spreadsheet:

```bash
python3 merge_checkpoints.py --of 3
python3 verify_detailed.py
```

> **Note:** Each parallel worker adds 2 s to its own sleep delay so the aggregate DuckDuckGo request rate stays roughly the same as a single-worker run. Using 2–3 workers is recommended; more than 4 risks rate-limiting.

---

### Resuming an interrupted run

Both `find_linkedin_v2.py` and `verify_detailed.py` automatically resume from their checkpoint files. Just re-run the same command — already-processed contacts are skipped.

---

### Targeting only specific contacts

To re-run verification for contacts currently flagged `No` (e.g. after a logic change):

```python
# One-liner — paste into a Python shell or a script
import json
with open("linkedin_v2_checkpoint.json") as f:
    data = json.load(f)
for entry in data:
    if entry["no_longer_flag"] == "No":
        entry["status"] = "pending"
        entry["no_longer_flag"] = ""
with open("linkedin_v2_checkpoint.json", "w") as f:
    json.dump(data, f, indent=2)
```

Then re-run `find_linkedin_v2.py` as normal.

---

## How employment status is determined

The scripts use a tiered approach, stopping as soon as a confident signal is found:

1. **LinkedIn profile page HTML** — fetched directly. If accessible (not behind the auth wall), parses JSON-LD structured data and visible text for date ranges like `"TangiTek, LLC · Jan 2021 – Present"`.

2. **DDG date ranges in snippets** — looks for `"Company · Month YYYY – Present"` or `"Company · Month YYYY – Month YYYY"` patterns in DuckDuckGo snippet text.

3. **`Experience:` body pattern** — LinkedIn snippet bodies often include `"Experience: Company · …"` which directly indicates the current employer.

4. **LinkedIn result title** — titles like `"Name – Title at Company | LinkedIn"` or `"Name – Title – Company | LinkedIn"` indicate current employment. Used as a high-confidence signal only when the search was slug-specific (i.e. the DDG result's href matches the person's exact profile URL); treated as low-confidence in generic searches due to DDG caching stale titles for months.

5. **`verify_detailed.py` additional stages** — for contacts that remain `YES – Verify`, four extra methods are tried:
   - Slug-specific DDG search (`linkedin.com/in/{slug}`)
   - Mobile user-agent LinkedIn fetch (sometimes bypasses the auth wall)
   - Company team/staff page scrape (only accepted for structured `/team`, `/staff`, `/people` URLs)
   - Broader DDG queries using name + company + domain

---

## Known limitations

- **LinkedIn auth wall** — LinkedIn requires login to view full profiles. The scripts fall back to DuckDuckGo's cached snapshot when the profile page is blocked.
- **Stale DDG cache** — DuckDuckGo can cache LinkedIn titles for weeks to months. A person who recently changed jobs may still appear at their old company in search results.
- **Common names / shared surnames** — People whose last name matches part of their company name (e.g. "Anne Duyck" at "Duyck Machine") require extra care; the URL validator requires both first and last name to appear in the DDG result title.
- **Vanity URLs** — LinkedIn profile slugs set to non-name strings (e.g. `fuellevel`, `eoconductor`) are accepted when the DDG result title confirms the person's name.
