#!/usr/bin/env python3
"""
Merge partial worker checkpoints into one and write the final spreadsheet.

Run this after all parallel workers from find_linkedin_v2.py have finished:

    python merge_checkpoints.py --of 3
"""

import argparse
import json
import os
import sys

from find_linkedin_v2 import (
    INPUT_OUTPUT_FILE,
    CHECKPOINT_FILE,
    load_contacts,
    update_workbook,
)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--of", type=int, required=True, dest="num_workers",
                        help="Number of workers used (matches the --of value passed to find_linkedin_v2.py)")
    args = parser.parse_args()
    num_workers = args.num_workers

    # Load and merge all partial checkpoints
    merged: dict[int, dict] = {}
    for w in range(num_workers):
        path = f"linkedin_v2_checkpoint_{w}.json"
        if not os.path.exists(path):
            print(f"Warning: {path} not found — worker {w} may not have finished yet.")
            continue
        with open(path) as f:
            for entry in json.load(f):
                merged[entry["row"]] = entry
        print(f"  Loaded {path}  ({sum(1 for e in merged.values() if e.get('status') == 'done')} done so far)")

    if not merged:
        print("No checkpoint files found. Nothing to merge.")
        sys.exit(1)

    # Write the combined checkpoint so the single-worker flow can resume if needed
    combined = list(merged.values())
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(combined, f, indent=2)
    print(f"\nMerged {len(combined)} entries → {CHECKPOINT_FILE}")

    # Apply results to the spreadsheet
    contacts = load_contacts()
    for c in contacts:
        if c["row"] in merged:
            s = merged[c["row"]]
            c["linkedin_url"]    = s.get("linkedin_url",   c["existing_url"])
            c["no_longer_flag"]  = s.get("no_longer_flag", "")
            c["status"]          = s.get("status",         "pending")

    update_workbook(contacts)
    print(f"Spreadsheet updated → {INPUT_OUTPUT_FILE}")

    # Summary
    found      = sum(1 for c in contacts if c["linkedin_url"])
    still_here = sum(1 for c in contacts if c["no_longer_flag"] == "No")
    left       = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Left")
    verify     = sum(1 for c in contacts if c["no_longer_flag"] == "YES – Verify")
    not_found  = sum(1 for c in contacts if not c["linkedin_url"])
    pending    = sum(1 for c in contacts if c["status"] == "pending")
    errors     = sum(1 for c in contacts if c["status"] == "error")

    print(f"\n{'=' * 60}")
    print(f"  URL found:    {found}")
    print(f"  Still there:  {still_here}  (No)")
    print(f"  Left:         {left}  (YES – Left)")
    print(f"  Verify:       {verify}  (YES – Verify — run verify_detailed.py next)")
    print(f"  Not found:    {not_found}")
    print(f"  Pending:      {pending}  (not yet processed)")
    print(f"  Errors:       {errors}")


if __name__ == "__main__":
    main()
