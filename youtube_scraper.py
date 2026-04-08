#!/usr/bin/env python3
"""
YouTube Keyword Scraper via Bright Data API
=============================================
Reads keywords from an Excel file, sends them ALL in one batch to Bright Data's
YouTube discovery endpoint, polls for results, and saves output to an Excel file.

Discovery scraping is always async — expect 2-10 minutes of wait time.
"""

import requests
import time
import json
import os
import sys
from datetime import datetime
from dotenv import load_dotenv
import pandas as pd
from openpyxl import load_workbook

# Load .env file (looks for .env in the same directory as the script)
load_dotenv()

# ============================================================================
# CONFIGURATION — Edit these variables before running
# ============================================================================

# API token is loaded from .env file (BRIGHT_DATA_API_TOKEN=your_token_here)
API_TOKEN = os.getenv("BRIGHT_DATA_API_TOKEN")

# Bright Data YouTube dataset ID (from your curl command)
DATASET_ID = "gd_lk56epmy2i5g7lzu0k"

# Number of posts to collect PER KEYWORD
# Without this, Bright Data scrapes UNLIMITED posts (very slow!)
NUM_OF_POSTS = "5"
# NUM_OF_POSTS = "10"
# NUM_OF_POSTS = "20"
# NUM_OF_POSTS = "50"
# NUM_OF_POSTS = ""       # no limit (will be slow)

# Date range for YouTube search (format: MM-DD-YYYY, set to "" for no filter)
START_DATE = ""
END_DATE = ""
# START_DATE = "01-01-2024"
# END_DATE = "03-31-2024"
# START_DATE = "04-01-2024"
# END_DATE = "06-30-2024"
# START_DATE = "01-01-2025"
# END_DATE = "12-31-2025"

# Country code (e.g., "US", "GB", "CN", "" for any)
COUNTRY = ""
# COUNTRY = "US"
# COUNTRY = "GB"
# COUNTRY = "CN"

# Input Excel file path (column A should contain your keywords)
INPUT_EXCEL_PATH = "youtube_keywords.xlsx"

# Sheet name in the input Excel file (set to None to use the first sheet)
INPUT_SHEET_NAME = None

# Output folder (set this to your OneDrive path)
# Example Windows OneDrive: "C:/Users/YourName/OneDrive/BrightData/YouTube/"
# Example Mac OneDrive:     "/Users/YourName/OneDrive/BrightData/YouTube/"
# Example Ubuntu:           "/home/yourname/OneDrive/BrightData/YouTube/"
OUTPUT_FOLDER = "./output/youtube/"

# Columns to keep in the output Excel file.
# The full JSON is saved as a raw backup, then filtered to just these columns.
# Comment/uncomment columns as needed.
OUTPUT_COLUMNS = [
    "url",
    "title",
    "video_url",
    "video_id",
    "video_length",
    "date_posted",
    "description",
    "post_type",
    "likes",
    "views",
    "num_comments",
    "is_sponsored",
    # "youtuber",                # removed — user-identifying (uncomment if needed)
    # "youtuber_id",             # removed — user-identifying
    # "channel_url",             # removed — user-identifying
    # "handle_name",             # removed — user-identifying
    # "avatar_img_channel",      # removed — user-identifying
    # "subscribers",             # removed — tied to channel identity
    # "youtuber_md5",            # removed — user-identifying hash
    # "verified",                # removed — tied to channel identity
    "preview_image",
    # "related_videos",          # uncomment if you want related video data
    "music",
    # "transcript",              # uncomment if you want video transcripts
    # "formatted_transcript",    # uncomment if you want formatted transcripts
    "timestamp",
    "discovery_input.keyword",
    "discovery_input.num_of_posts",
    "discovery_input.start_date",
    "discovery_input.end_date",
    "discovery_input.country",
]

# Polling settings
# Discovery scraping typically takes 2-10 minutes.
# We poll every 30 seconds for up to 20 minutes.
POLL_INTERVAL_SECONDS = 30
POLL_MAX_ATTEMPTS = 40  # 40 * 30s = 20 minutes max wait

# ============================================================================
# END CONFIGURATION
# ============================================================================


def green(text):
    return f"\033[92m{text}\033[0m"


def yellow(text):
    return f"\033[93m{text}\033[0m"


def red(text):
    return f"\033[91m{text}\033[0m"


def elapsed_str(start_time):
    """Return a human-readable elapsed time string."""
    elapsed = int(time.time() - start_time)
    mins, secs = divmod(elapsed, 60)
    if mins > 0:
        return f"{mins}m {secs}s"
    return f"{secs}s"


def read_keywords(filepath, sheet_name=None):
    """Read keywords from column A of an Excel file."""
    wb = load_workbook(filepath, read_only=True)
    ws = wb[sheet_name] if sheet_name else wb.active
    keywords = []
    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
        val = row[0]
        if val is not None and str(val).strip():
            keywords.append(str(val).strip())
    wb.close()
    return keywords


def test_connection():
    """Quick test to verify the API token works."""
    print("\n--- Testing Bright Data Connection ---")
    print(f"  Token: {API_TOKEN[:8]}...{API_TOKEN[-4:]}")
    print(f"  Dataset: {DATASET_ID}")
    headers = {
        "Authorization": f"Bearer {API_TOKEN}",
        "Content-Type": "application/json",
    }
    payload = {
        "input": [
            {
                "keyword": "test",
                "num_of_posts": "1",
                "start_date": "",
                "end_date": "",
                "country": "",
            }
        ]
    }
    url = (
        f"https://api.brightdata.com/datasets/v3/scrape"
        f"?dataset_id={DATASET_ID}"
        f"&notify=false&include_errors=true"
        f"&type=discover_new&discover_by=keyword"
    )
    try:
        print(f"  Sending test request...")
        resp = requests.post(url, headers=headers, json=payload, timeout=120)
        print(f"  HTTP {resp.status_code}")
        if resp.status_code in (200, 201, 202):
            print(green("  ✔ Connected to Bright Data!"))
            return True
        elif resp.status_code == 401:
            print(red("  ✘ Auth failed — check your API token in .env"))
            return False
        elif resp.status_code == 403:
            print(red("  ✘ Forbidden — token may not have access to this dataset"))
            return False
        else:
            print(red(f"  ✘ Failed — HTTP {resp.status_code}: {resp.text[:300]}"))
            return False
    except requests.exceptions.Timeout:
        print(red("  ✘ Timed out (120s). Try again."))
        return False
    except requests.exceptions.RequestException as e:
        print(red(f"  ✘ Connection error: {e}"))
        return False


def scrape_all_keywords(keywords):
    """Send ALL keywords in one batch and return results."""
    headers = {
        "Authorization": f"Bearer {API_TOKEN}",
        "Content-Type": "application/json",
    }
    url = (
        f"https://api.brightdata.com/datasets/v3/scrape"
        f"?dataset_id={DATASET_ID}"
        f"&notify=false&include_errors=true"
        f"&type=discover_new&discover_by=keyword"
        f"&limit_per_input={NUM_OF_POSTS}"
    )

    input_list = [
        {
            "keyword": kw,
            "num_of_posts": NUM_OF_POSTS,
            "start_date": START_DATE,
            "end_date": END_DATE,
            "country": COUNTRY,
        }
        for kw in keywords
    ]
    payload = {"input": input_list}

    print(f"\n--- Sending {len(keywords)} keyword(s) in one batch ---")
    for i, kw in enumerate(keywords, 1):
        print(f"  {i}. {kw}")

    resp = requests.post(url, headers=headers, json=payload, timeout=120)
    print(f"\n  HTTP {resp.status_code}")

    if resp.status_code in (200, 201, 202):
        data = resp.json()
        snapshot_id = data.get("snapshot_id") if isinstance(data, dict) else None

        if isinstance(data, list):
            return data
        elif snapshot_id:
            return poll_for_results(snapshot_id)
        else:
            return data
    else:
        print(red(f"  ✘ API error HTTP {resp.status_code}: {resp.text[:300]}"))
        return {"error": resp.status_code, "message": resp.text[:500]}


def poll_for_results(snapshot_id):
    """Poll Bright Data for async results. Discovery scraping takes 2-10 min."""
    max_wait = POLL_MAX_ATTEMPTS * POLL_INTERVAL_SECONDS // 60
    print(yellow(f"\n  ⏳ Snapshot: {snapshot_id}"))
    print(yellow(f"  ⏳ Discovery scraping is async — typically takes 2-10 minutes."))
    print(yellow(f"  ⏳ Polling every {POLL_INTERVAL_SECONDS}s (max {max_wait} min). Just let it run.\n"))

    headers = {"Authorization": f"Bearer {API_TOKEN}"}
    url = f"https://api.brightdata.com/datasets/v3/snapshot/{snapshot_id}?format=json"
    start_time = time.time()

    for attempt in range(1, POLL_MAX_ATTEMPTS + 1):
        time.sleep(POLL_INTERVAL_SECONDS)
        try:
            resp = requests.get(url, headers=headers, timeout=30)
        except requests.exceptions.RequestException as e:
            print(red(f"  ✘ Poll request failed: {e} — will retry"))
            continue

        if resp.status_code == 200:
            print(green(f"\n  ✔ Results ready! (took {elapsed_str(start_time)})"))
            return resp.json()
        elif resp.status_code == 202:
            print(f"  ⏳ [{elapsed_str(start_time)}] Still processing...")
        else:
            print(red(f"  ✘ Poll error HTTP {resp.status_code}: {resp.text[:300]}"))
            return {"error": resp.status_code, "message": resp.text[:500]}

    print(red(f"\n  ✘ Timed out after {max_wait} minutes."))
    print(yellow(f"  Your snapshot ID is: {snapshot_id}"))
    print(yellow(f"  Check it manually later:"))
    print(yellow(f'  curl -H "Authorization: Bearer YOUR_TOKEN" '
                 f'"https://api.brightdata.com/datasets/v3/snapshot/{snapshot_id}?format=json"'))
    return {"error": "timeout", "snapshot_id": snapshot_id}


def save_results(all_results):
    """Save raw JSON backup + filtered Excel to output folder."""
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")

    # 1. Save raw JSON backup (full data, nothing removed)
    raw_path = os.path.join(OUTPUT_FOLDER, f"youtube_raw_{timestamp}.json")
    with open(raw_path, "w") as f:
        json.dump(all_results, f, indent=2, default=str)
    print(f"\n📦 Raw JSON backup saved to: {raw_path}")

    # 2. Flatten to DataFrame
    if isinstance(all_results, list) and len(all_results) > 0:
        if isinstance(all_results[0], dict):
            df = pd.json_normalize(all_results, max_level=2)
        else:
            df = pd.DataFrame({"raw_result": all_results})
    elif isinstance(all_results, dict):
        df = pd.json_normalize([all_results], max_level=2)
    else:
        df = pd.DataFrame({"raw_result": [str(all_results)]})

    # 3. Filter to only the columns we want
    available = [col for col in OUTPUT_COLUMNS if col in df.columns]
    missing = [col for col in OUTPUT_COLUMNS if col not in df.columns]
    if missing:
        print(yellow(f"  ⚠ These columns weren't in the data: {missing}"))
    df_filtered = df[available]

    # 4. Save filtered Excel
    output_path = os.path.join(OUTPUT_FOLDER, f"youtube_results_{timestamp}.xlsx")
    df_filtered.to_excel(output_path, index=False, engine="openpyxl")
    print(green(f"✔ Filtered Excel saved to: {output_path}"))
    print(f"  Total rows: {len(df_filtered)}")
    print(f"  Columns: {list(df_filtered.columns)}")
    return output_path


def main():
    print("=" * 60)
    print("  YouTube Keyword Scraper — Bright Data")
    print("=" * 60)

    if not API_TOKEN:
        print(red("\n✘ ERROR: BRIGHT_DATA_API_TOKEN not found in .env file!"))
        print(red("  Create a .env file with: BRIGHT_DATA_API_TOKEN=your_token_here"))
        sys.exit(1)

    if not os.path.exists(INPUT_EXCEL_PATH):
        print(red(f"\n✘ ERROR: Input file not found: {INPUT_EXCEL_PATH}"))
        sys.exit(1)

    if not test_connection():
        print(red("\nAborting — fix your API token or check Bright Data status."))
        sys.exit(1)

    keywords = read_keywords(INPUT_EXCEL_PATH, INPUT_SHEET_NAME)
    print(f"\n📋 Loaded {len(keywords)} keyword(s) from {INPUT_EXCEL_PATH}")

    if not keywords:
        print(red("✘ No keywords found in column A (starting from row 2)."))
        sys.exit(1)

    # Send ALL keywords in one batch — one snapshot to wait for
    start_time = time.time()
    results = scrape_all_keywords(keywords)

    if isinstance(results, list):
        all_results = results
    elif isinstance(results, dict) and "error" in results:
        print(red(f"\n✘ Scraping failed: {results}"))
        sys.exit(1)
    else:
        all_results = [results] if results else []

    if not all_results:
        print(red("\n✘ No results returned."))
        sys.exit(1)

    output_path = save_results(all_results)

    # JSON preview
    print(f"\n--- JSON Preview (first result) ---")
    if all_results and isinstance(all_results[0], dict):
        print(json.dumps(all_results[0], indent=2, default=str)[:2000])

    total_time = elapsed_str(start_time)
    print(green(f"\n{'=' * 60}"))
    print(green(f"  DONE — {len(all_results)} total results in {total_time}"))
    print(green(f"  Output: {output_path}"))
    print(green(f"{'=' * 60}"))


if __name__ == "__main__":
    main()
