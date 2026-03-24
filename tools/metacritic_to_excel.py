#!/usr/bin/env python3
"""Convert scraped Metacritic games JSON to a styled Excel file."""

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

PROJECT_ROOT = Path(__file__).resolve().parent.parent
INPUT_FILE = PROJECT_ROOT / ".tmp" / "metacritic_raw.json"
OUTPUT_FILE = PROJECT_ROOT / ".tmp" / "metacritic_games.xlsx"

COLUMNS = [
    ("Title", 45),
    ("Metascore", 12),
    ("User Score", 12),
    ("Platform", 10),
    ("Release Date", 15),
    ("Description", 70),
    ("Link", 60),
]


def main():
    if not INPUT_FILE.exists():
        print(f"Error: {INPUT_FILE} not found")
        sys.exit(1)

    with open(INPUT_FILE, "r", encoding="utf-8") as f:
        games = json.load(f)

    # Sort by metascore descending
    games.sort(key=lambda g: g.get("metascore", 0), reverse=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Metacritic Games"

    # Styles
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Metascore color fills
    green_fill = PatternFill(start_color="66CC33", end_color="66CC33", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFCC33", end_color="FFCC33", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    # Write headers
    for col_idx, (name, width) in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width

    # Write data
    field_keys = ["title", "metascore", "userScore", "platform", "releaseDate", "description", "link"]
    for row_idx, game in enumerate(games, 2):
        for col_idx, key in enumerate(field_keys, 1):
            value = game.get(key, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=(key == "description"))
            cell.border = thin_border

            # Color-code metascore
            if key == "metascore" and isinstance(value, (int, float)):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(bold=True, color="FFFFFF")
                if value >= 75:
                    cell.fill = green_fill
                elif value >= 50:
                    cell.fill = yellow_fill
                else:
                    cell.fill = red_fill

    # Freeze header row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = ws.dimensions

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_FILE)
    print(f"Saved {len(games)} games to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
