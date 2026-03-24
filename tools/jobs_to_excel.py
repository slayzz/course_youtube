#!/usr/bin/env python3
"""Convert scraped DailyRemote jobs JSON to an Excel file."""

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

PROJECT_ROOT = Path(__file__).resolve().parent.parent
INPUT_FILE = PROJECT_ROOT / ".tmp" / "jobs_raw.json"
OUTPUT_FILE = PROJECT_ROOT / ".tmp" / "dailyremote_jobs.xlsx"

COLUMNS = [
    ("Title", 50),
    ("Company", 25),
    ("Location", 20),
    ("Salary", 25),
    ("Date Posted", 15),
    ("Description", 80),
    ("Link", 60),
]


def main():
    if not INPUT_FILE.exists():
        print(f"Error: {INPUT_FILE} not found")
        sys.exit(1)

    with open(INPUT_FILE, "r", encoding="utf-8") as f:
        jobs = json.load(f)

    wb = Workbook()
    ws = wb.active
    ws.title = "Remote Jobs"

    # Header style
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Write headers
    for col_idx, (name, width) in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width

    # Write data
    field_keys = ["title", "company", "location", "salary", "datePosted", "description", "link"]
    for row_idx, job in enumerate(jobs, 2):
        for col_idx, key in enumerate(field_keys, 1):
            value = job.get(key, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=(key == "description"))
            cell.border = thin_border

    # Freeze header row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = ws.dimensions

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_FILE)
    print(f"Saved {len(jobs)} jobs to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
