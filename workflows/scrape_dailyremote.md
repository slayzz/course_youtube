# Scrape DailyRemote Jobs → Excel

## Objective
Scrape remote software development jobs from DailyRemote and export to Excel.

## Source
- URL: `https://dailyremote.com/remote-software-development-jobs?page={N}`
- Pages: 1–3 (~30 jobs per page, ~90 total)

## Steps

### 1. Scrape pages via Firecrawl MCP
Use `mcp__firecrawl__firecrawl_scrape` with JSON format for each page (1, 2, 3).

**Schema fields:** title, company, location, salary, datePosted, description, link

**Parameters:**
- `formats: ["json"]`
- `waitFor: 5000`
- `jsonOptions.prompt`: "Extract all job listings from this page..."

### 2. Save raw data
Combine all jobs into a single array and save to `.tmp/jobs_raw.json`.

### 3. Generate Excel
```bash
.venv/bin/python tools/jobs_to_excel.py
```

**Output:** `.tmp/dailyremote_jobs.xlsx`

**Columns:** Title, Company, Location, Salary, Date Posted, Description, Link

## Dependencies
- Python venv: `.venv/` with `openpyxl`
- Firecrawl API key in `.env`

## Edge Cases
- If page count changes, check pagination by scraping page 4+ (empty = no more pages)
- "Not Specified" / "N/A" values are normal for company and salary fields
- Firecrawl uses ~5 credits per page scrape with JSON extraction
