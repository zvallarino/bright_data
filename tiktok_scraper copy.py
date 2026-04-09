#!/usr/bin/env python3
"""
TikTok Keyword Scraper via Bright Data API (Parallel + Traceable)
=================================================================
Reads keywords from an Excel file, sends them in parallel batches to Bright Data's
TikTok discovery endpoint, polls for results, and saves output per batch + combined.
 
Each batch saves immediately when done — no data lost on Ctrl+C.
A keyword→batch mapping log is saved for systematic review traceability.
"""
 
import requests
import time
import json
import os
import sys
import concurrent.futures
from datetime import datetime
from dotenv import load_dotenv
import pandas as pd
from openpyxl import load_workbook
from variables import TIKTIK_POST_IDS
 
load_dotenv()
 
# ============================================================================
# CONFIGURATION
# ============================================================================
 
API_TOKEN = os.getenv("BRIGHT_DATA_API_TOKEN")
DATASET_ID = "gd_lu702nij2f790tmv9h"
 
COUNTRY = ""
NUM_OF_POSTS = 10
 
BATCH_SIZE = 2
PARALLEL_BATCHES = 5
BATCH_TIMEOUT_MINUTES = 10  # skip a batch if it takes longer than this
 
INPUT_EXCEL_PATH = "tiktok_keywords.xlsx"
INPUT_SHEET_NAME = None
OUTPUT_FOLDER = "./output/tiktok/"
 
OUTPUT_COLUMNS = [
    "batch",                              # ← added for traceability
    "url",
    "post_id",
    "description",
    "create_time",
    "digg_count",
    "share_count",
    "collect_count",
    "comment_count",
    "play_count",
    "video_duration",
    "hashtags",
    "post_type",
    "region",
    "subtitle_format",
    "subtitle_info",
    "cdn_link",
    "timestamp",
    "discovery_input.search_keyword",
    "discovery_input.num_of_posts",
    "discovery_input.country",
]
 
POLL_INTERVAL_SECONDS = 30
POLL_MAX_ATTEMPTS = 40
 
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
    elapsed = int(time.time() - start_time)
    mins, secs = divmod(elapsed, 60)
    return f"{mins}m {secs}s" if mins > 0 else f"{secs}s"
 
 
def make_batch_label(batch_num, keywords):
    """Create a short label from batch number + keywords for filenames."""
    # Sanitize keywords for filenames: remove emojis/special chars, truncate
    clean = []
    for kw in keywords:
        sanitized = "".join(c for c in kw if c.isalnum() or c in (" ", "-", "_")).strip()
        sanitized = sanitized.replace(" ", "_")[:30]
        if sanitized:
            clean.append(sanitized)
    kw_part = "__".join(clean) if clean else "empty"
    return f"batch_{batch_num:03d}__{kw_part}"
 
 
def read_keywords(filepath, sheet_name=None):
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
    print("\n--- Testing Bright Data Connection ---")
    print(f"  Token: {API_TOKEN[:8]}...{API_TOKEN[-4:]}")
    print(f"  Dataset: {DATASET_ID}")
    headers = {
        "Authorization": f"Bearer {API_TOKEN}",
        "Content-Type": "application/json",
    }
    payload = {"input": [{"search_keyword": "test", "country": ""}]}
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
 
 
def scrape_batch(keywords):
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
            "search_keyword": kw,
            "country": COUNTRY,
            "num_of_posts": str(NUM_OF_POSTS),
            "posts_to_not_include": TIKTIK_POST_IDS,
        }
        for kw in keywords
    ]
    payload = {"input": input_list}
    resp = requests.post(url, headers=headers, json=payload, timeout=120)
 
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
        print(red(f"    ✘ API error HTTP {resp.status_code}: {resp.text[:300]}"))
        return []
 
 
def poll_for_results(snapshot_id):
    timeout_seconds = BATCH_TIMEOUT_MINUTES * 60
    max_polls = int(timeout_seconds / POLL_INTERVAL_SECONDS)
    print(yellow(f"    ⏳ Snapshot: {snapshot_id} (timeout {BATCH_TIMEOUT_MINUTES} min)"))
 
    headers = {"Authorization": f"Bearer {API_TOKEN}"}
    url = f"https://api.brightdata.com/datasets/v3/snapshot/{snapshot_id}?format=json"
    start_time = time.time()
 
    for attempt in range(1, max_polls + 1):
        time.sleep(POLL_INTERVAL_SECONDS)
        try:
            resp = requests.get(url, headers=headers, timeout=30)
        except requests.exceptions.RequestException as e:
            print(red(f"    ✘ Poll failed: {e} — retrying"))
            continue
 
        if resp.status_code == 200:
            print(green(f"    ✔ Snapshot ready ({elapsed_str(start_time)})"))
            return resp.json()
        elif resp.status_code == 202:
            print(f"    ⏳ [{elapsed_str(start_time)}] still processing...")
        else:
            print(red(f"    ✘ Poll error HTTP {resp.status_code}: {resp.text[:300]}"))
            return []
 
    print(red(f"    ✘ TIMEOUT after {BATCH_TIMEOUT_MINUTES} min — skipping snapshot {snapshot_id}"))
    return []
 
 
def save_batch_results(results, batch_label, run_folder):
    """Save one batch's raw JSON + filtered Excel immediately."""
    if not results:
        return None
 
    # Raw JSON
    raw_path = os.path.join(run_folder, f"{batch_label}_raw.json")
    with open(raw_path, "w") as f:
        json.dump(results, f, indent=2, default=str)
 
    # Filtered Excel
    if isinstance(results, list) and len(results) > 0 and isinstance(results[0], dict):
        df = pd.json_normalize(results, max_level=2)
    else:
        return raw_path
 
    df["batch"] = batch_label
    available = [col for col in OUTPUT_COLUMNS if col in df.columns]
    df_filtered = df[available]
 
    xlsx_path = os.path.join(run_folder, f"{batch_label}_results.xlsx")
    df_filtered.to_excel(xlsx_path, index=False, engine="openpyxl")
    print(green(f"    💾 Saved: {batch_label} ({len(df_filtered)} rows)"))
    return xlsx_path
 
 
def process_batch(batch_keywords, batch_num, total_batches, run_folder):
    """Process a single batch — send, poll, save immediately, return results."""
    batch_label = make_batch_label(batch_num, batch_keywords)
    kw_display = ", ".join(batch_keywords)
    print(f"\n  🚀 Batch {batch_num}/{total_batches}: [{kw_display}]")
 
    start = time.time()
    results = scrape_batch(batch_keywords)
 
    if isinstance(results, list) and results:
        save_batch_results(results, batch_label, run_folder)
        print(green(f"  ✔ Batch {batch_num}: {len(results)} results ({elapsed_str(start)})"))
        return results, batch_label
    elif isinstance(results, dict) and "error" in results:
        print(red(f"  ✘ Batch {batch_num} failed: {results}"))
        return [], batch_label
    else:
        print(yellow(f"  ⚠ Batch {batch_num}: 0 results ({elapsed_str(start)})"))
        return [], batch_label
 
 
def save_run_log(batches_info, run_folder):
    """Save a keyword → batch mapping log for the systematic review."""
    log_path = os.path.join(run_folder, "run_log.json")
    log_data = {
        "run_timestamp": datetime.now().isoformat(),
        "config": {
            "country": COUNTRY,
            "num_of_posts": NUM_OF_POSTS,
            "batch_size": BATCH_SIZE,
            "parallel_batches": PARALLEL_BATCHES,
            "batch_timeout_minutes": BATCH_TIMEOUT_MINUTES,
            "dataset_id": DATASET_ID,
        },
        "batches": batches_info,
    }
    with open(log_path, "w") as f:
        json.dump(log_data, f, indent=2)
    print(f"\n📋 Run log saved to: {log_path}")
 
 
def save_combined(run_folder):
    """Merge all per-batch Excel files into one combined file."""
    xlsx_files = sorted(
        f for f in os.listdir(run_folder)
        if f.endswith("_results.xlsx") and f != "combined_results.xlsx"
    )
    if not xlsx_files:
        print(yellow("  ⚠ No batch Excel files to combine."))
        return None
 
    dfs = []
    for fname in xlsx_files:
        df = pd.read_excel(os.path.join(run_folder, fname))
        dfs.append(df)
 
    combined = pd.concat(dfs, ignore_index=True)
    combined_path = os.path.join(run_folder, "combined_results.xlsx")
    combined.to_excel(combined_path, index=False, engine="openpyxl")
    print(green(f"✔ Combined Excel: {combined_path} ({len(combined)} total rows)"))
    return combined_path
 
 
def main():
    print("=" * 60)
    print("  TikTok Keyword Scraper — Bright Data (Parallel + Traceable)")
    print("=" * 60)
 
    if not API_TOKEN:
        print(red("\n✘ ERROR: BRIGHT_DATA_API_TOKEN not found in .env file!"))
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
 
    # Create run folder with timestamp
    run_timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    run_folder = os.path.join(OUTPUT_FOLDER, run_timestamp)
    os.makedirs(run_folder, exist_ok=True)
    print(f"📁 Run folder: {run_folder}")
 
    # Split into batches
    batches = [keywords[i:i + BATCH_SIZE] for i in range(0, len(keywords), BATCH_SIZE)]
    total_batches = len(batches)
    print(f"📦 {len(keywords)} keywords → {total_batches} batch(es) of ~{BATCH_SIZE}, {PARALLEL_BATCHES} parallel")
    print(f"⏱  Per-batch timeout: {BATCH_TIMEOUT_MINUTES} min\n")
 
    # Build the batch log upfront so we know keyword → batch mapping
    batches_info = []
    for i, batch_kws in enumerate(batches):
        batches_info.append({
            "batch_num": i + 1,
            "batch_label": make_batch_label(i + 1, batch_kws),
            "keywords": batch_kws,
            "status": "pending",
            "results_count": 0,
        })
 
    start_time = time.time()
    all_results = []
 
    with concurrent.futures.ThreadPoolExecutor(max_workers=PARALLEL_BATCHES) as executor:
        futures = {
            executor.submit(process_batch, batch, i + 1, total_batches, run_folder): i
            for i, batch in enumerate(batches)
        }
        for future in concurrent.futures.as_completed(futures):
            batch_idx = futures[future]
            try:
                batch_results, batch_label = future.result()
                all_results.extend(batch_results)
                batches_info[batch_idx]["status"] = "done" if batch_results else "empty"
                batches_info[batch_idx]["results_count"] = len(batch_results)
            except Exception as e:
                print(red(f"  ✘ Batch {batch_idx + 1} exception: {e}"))
                batches_info[batch_idx]["status"] = f"error: {e}"
 
    # Save the run log (keyword → batch mapping)
    save_run_log(batches_info, run_folder)
 
    # Save combined Excel
    if all_results:
        save_combined(run_folder)
 
    # Summary
    total_time = elapsed_str(start_time)
    done = sum(1 for b in batches_info if b["status"] == "done")
    empty = sum(1 for b in batches_info if b["status"] == "empty")
    failed = sum(1 for b in batches_info if b["status"].startswith("error"))
 
    print(green(f"\n{'=' * 60}"))
    print(green(f"  DONE in {total_time}"))
    print(green(f"  {len(all_results)} total results from {done} batches"))
    if empty:
        print(yellow(f"  {empty} batch(es) returned 0 results"))
    if failed:
        print(red(f"  {failed} batch(es) failed"))
    print(green(f"  Output: {run_folder}/"))
    print(green(f"{'=' * 60}"))
 
 
if __name__ == "__main__":
    main()