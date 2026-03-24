# Scrape Metacritic PC Games → Excel

## Objective
Scrape top-rated PC games (2023–2026) from Metacritic and export to a styled Excel file, sorted by metascore (highest first).

## Source
- Base URL: `https://www.metacritic.com/browse/game/pc/all/all-time/metascore/?releaseYearMin=2023&releaseYearMax=2026&page={N}`
- Pages: 1–10 (~24 games per page, ~240 total)

## Steps

### 1. Scrape pages via Firecrawl MCP

For each page (1 through 10), call `mcp__firecrawl__firecrawl_scrape`:

```
url: "https://www.metacritic.com/browse/game/pc/all/all-time/metascore/?releaseYearMin=2023&releaseYearMax=2026&page={N}"
formats: ["json"]
waitFor: 5000
jsonOptions:
  prompt: "Extract all game listings. For each game: title (string), metascore (number 0-100), userScore (string, may be 'tbd'), platform (string), releaseDate (string), description (string if available), link (full metacritic.com URL)"
  schema:
    type: array
    items:
      type: object
      properties:
        title: { type: string }
        metascore: { type: number }
        userScore: { type: string }
        platform: { type: string }
        releaseDate: { type: string }
        description: { type: string }
        link: { type: string }
```

**Cost:** ~5 Firecrawl credits per page, ~50 total.

### 2. Save raw data

1. Combine all pages into a single array
2. Deduplicate by title (keep first occurrence)
3. Sort by metascore descending
4. Save to `.tmp/metacritic_raw.json`

### 3. Generate Excel

```bash
.venv/bin/python tools/metacritic_to_excel.py
```

**Output:** `.tmp/metacritic_games.xlsx`

**Columns:** Title, Metascore (color-coded), User Score, Platform, Release Date, Description, Link

## Dependencies
- Python venv: `.venv/` with `openpyxl`
- Firecrawl API key in `.env`

## Edge Cases
- Empty page results → stop pagination early
- User Score may be "tbd" for recent releases
- If extraction fails, retry with `waitFor: 10000`
- Deduplicate by title if games appear on multiple pages
