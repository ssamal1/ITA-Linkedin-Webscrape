#!/usr/bin/env python3
"""
Clears the LinkedIn URL (col 10) and No Longer At Company (col 11) columns
from the spreadsheet, and removes all row highlight colours.
Run this before re-running find_linkedin_v2.py from scratch.
"""

import openpyxl
from openpyxl.styles import PatternFill

FILE = "Portland Contacts With LinkedIn.xlsx"
NO_FILL = PatternFill(fill_type=None)

wb = openpyxl.load_workbook(FILE)
ws = wb.active

cleared = 0
for r in range(2, ws.max_row + 1):
    if ws.cell(r, 10).value or ws.cell(r, 11).value:
        ws.cell(r, 10).value = None
        ws.cell(r, 11).value = None
        cleared += 1
    for col in range(1, 12):
        ws.cell(r, col).fill = NO_FILL

wb.save(FILE)
print(f"Cleared {cleared} rows. '{FILE}' is ready for a fresh run.")
