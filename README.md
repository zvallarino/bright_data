# Bright Data Keyword Scrapers

Two independent Python scripts for scraping TikTok and YouTube via Bright Data's API.

## Files

| File | Purpose |
|---|---|
| `tiktok_scraper.py` | Scrapes TikTok by keyword via Bright Data |
| `youtube_scraper.py` | Scrapes YouTube by keyword via Bright Data |
| `tiktok_keywords.xlsx` | Input keywords for TikTok (edit column A) |
| `youtube_keywords.xlsx` | Input keywords for YouTube (edit column A) |

## Setup

```bash
pip install openpyxl requests pandas
```

## Quick Start

1. Open the script you want to run (`tiktok_scraper.py` or `youtube_scraper.py`)
2. Replace `YOUR_BRIGHT_DATA_API_TOKEN_HERE` with your actual Bright Data API token
3. Edit the keyword Excel file — paste your keywords into column A (starting row 2)
4. Set `OUTPUT_FOLDER` to your OneDrive path
5. Run:

```bash
python3 tiktok_scraper.py
# or
python3 youtube_scraper.py
```

## Configuration Variables (top of each script)

| Variable | What it does |
|---|---|
| `API_TOKEN` | Your Bright Data bearer token |
| `DATASET_ID` | Bright Data dataset ID (pre-filled from your curl commands) |
| `COUNTRY` | Country filter ("US", "CN", "" for any) |
| `NUM_OF_POSTS` | YouTube only — how many posts per keyword |
| `START_DATE` / `END_DATE` | YouTube only — date range filter (MM-DD-YYYY) |
| `INPUT_EXCEL_PATH` | Path to your keyword Excel file |
| `OUTPUT_FOLDER` | Where results get saved (set to OneDrive path) |
| `BATCH_SIZE` | Keywords per API request (default 5) |
| `POLL_INTERVAL_SECONDS` | How often to check for async results |
| `POLL_MAX_ATTEMPTS` | Max poll attempts before timeout |

## Output

Results are saved as timestamped Excel files:
- `output/tiktok/tiktok_results_2026-04-07_143022.xlsx`
- `output/youtube/youtube_results_2026-04-07_143022.xlsx`
# bright_data
