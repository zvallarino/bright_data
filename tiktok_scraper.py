#!/usr/bin/env python3
"""
TikTok Keyword Scraper — Bright Data (Production)
===================================================
Strategy: ONE keyword → ONE /trigger call → ONE snapshot.
All keywords fire concurrently (up to MAX_CONCURRENT).
All snapshots polled in parallel with asyncio + aiohttp.
Each snapshot saves immediately when ready — no data lost on Ctrl+C.
 
Why this approach:
  - Bright Data allows up to 100 concurrent discovery requests
  - One big batch = slowest keyword holds up everything
  - Individual snapshots = fast keywords return fast, slow ones don't block
  - This is the same pattern used by the unofficial Bright Data Python SDK
"""
 
import asyncio
import aiohttp
import requests
import json
import os
import sys
import time
from datetime import datetime
from dotenv import load_dotenv
import pandas as pd
from openpyxl import load_workbook
 
load_dotenv()
 
# ============================================================================
# CONFIGURATION
# ============================================================================
 
API_TOKEN = os.getenv("BRIGHT_DATA_API_TOKEN")
DATASET_ID = "gd_lu702nij2f790tmv9h"
 
COUNTRY = ""                # empty = faster, your keywords handle geo-targeting
NUM_OF_POSTS = 30           # posts per keyword
 
MAX_KEYWORDS = None         # set to None for all keywords in the file
MAX_CONCURRENT = 50         # how many /trigger calls fire at once (max 100)
POLL_INTERVAL = 15          # seconds between poll checks
POLL_TIMEOUT = 900          # 15 minutes max per snapshot
 
INPUT_EXCEL_PATH = "tiktok_keywords.xlsx"
INPUT_SHEET_NAME = None
OUTPUT_FOLDER = "./output/tiktok/"
 
OUTPUT_COLUMNS = [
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
 
# ============================================================================
# END CONFIGURATION
# ============================================================================
 
def green(text):  return f"\033[92m{text}\033[0m"
def yellow(text): return f"\033[93m{text}\033[0m"
def red(text):    return f"\033[91m{text}\033[0m"
def cyan(text):   return f"\033[96m{text}\033[0m"
 
def elapsed_str(start_time):
    elapsed = int(time.time() - start_time)
    mins, secs = divmod(elapsed, 60)
    return f"{mins}m {secs}s" if mins > 0 else f"{secs}s"
 
 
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
    headers = {
        "Authorization": f"Bearer {API_TOKEN}",
        "Content-Type": "application/json",
    }
    url = (
        f"https://api.brightdata.com/datasets/v3/trigger"
        f"?dataset_id={DATASET_ID}"
        f"&include_errors=true"
        f"&type=discover_new&discover_by=keyword"
        f"&limit_per_input=1"
    )
    try:
        resp = requests.post(url, headers=headers,
                             json=[{"search_keyword": "test", "num_of_posts": "1"}],
                             timeout=30)
        if resp.status_code in (200, 201, 202):
            print(green("  ✔ Connected!"))
            snap = resp.json().get("snapshot_id")
            if snap:
                requests.post(
                    f"https://api.brightdata.com/datasets/v3/cancel/{snap}",
                    headers={"Authorization": f"Bearer {API_TOKEN}"}, timeout=10
                )
            return True
        else:
            print(red(f"  ✘ HTTP {resp.status_code}: {resp.text[:200]}"))
            return False
    except Exception as e:
        print(red(f"  ✘ {e}"))
        return False
 
 
# ── Async engine ─────────────────────────────────────────────────────────────
 
async def trigger_one(session, keyword, semaphore):
    """Fire ONE /trigger call for ONE keyword. Returns (keyword, snapshot_id)."""
    url = (
        f"https://api.brightdata.com/datasets/v3/trigger"
        f"?dataset_id={DATASET_ID}"
        f"&include_errors=true"
        f"&type=discover_new&discover_by=keyword"
        f"&limit_per_input={NUM_OF_POSTS}"
    )
    headers = {
        "Authorization": f"Bearer {API_TOKEN}",
        "Content-Type": "application/json",
    }
    payload = [{
        "search_keyword": keyword,
        "country": COUNTRY,
        "num_of_posts": str(NUM_OF_POSTS),
    }]
 
    async with semaphore:
        try:
            async with session.post(url, headers=headers, json=payload, timeout=aiohttp.ClientTimeout(total=60)) as resp:
                if resp.status in (200, 201, 202):
                    data = await resp.json()
                    snap_id = data.get("snapshot_id")
                    return keyword, snap_id
                else:
                    text = await resp.text()
                    print(red(f"  ✘ Trigger failed for '{keyword}': HTTP {resp.status}"))
                    return keyword, None
        except Exception as e:
            print(red(f"  ✘ Trigger error for '{keyword}': {e}"))
            return keyword, None
 
 
async def trigger_all(keywords):
    """Fire all keywords concurrently, respecting MAX_CONCURRENT."""
    semaphore = asyncio.Semaphore(MAX_CONCURRENT)
    async with aiohttp.ClientSession() as session:
        tasks = [trigger_one(session, kw, semaphore) for kw in keywords]
        results = await asyncio.gather(*tasks)
    return {kw: sid for kw, sid in results if sid}
 
 
async def poll_one(session, keyword, snapshot_id, run_folder, headers):
    """Poll ONE snapshot until ready, then download + save immediately."""
    snap_url = f"https://api.brightdata.com/datasets/v3/snapshot/{snapshot_id}?format=json"
    start = time.time()
    max_attempts = int(POLL_TIMEOUT / POLL_INTERVAL)
 
    for attempt in range(max_attempts):
        await asyncio.sleep(POLL_INTERVAL)
        try:
            async with session.get(snap_url, headers=headers, timeout=aiohttp.ClientTimeout(total=30)) as resp:
                if resp.status == 200:
                    data = await resp.json()
                    records = data if isinstance(data, list) else [data]
                    # Save immediately
                    save_keyword_results(keyword, records, run_folder)
                    took = elapsed_str(start)
                    print(green(f"  ✔ '{keyword}': {len(records)} records ({took})"))
                    return keyword, records
                elif resp.status == 202:
                    # Still processing — silent unless it's been a while
                    if (attempt + 1) % 20 == 0:
                        print(yellow(f"  ⏳ '{keyword}' still running ({elapsed_str(start)})..."))
                    continue
                else:
                    text = await resp.text()
                    if attempt > 5:
                        print(red(f"  ✘ '{keyword}' poll error HTTP {resp.status}"))
                    continue
        except asyncio.TimeoutError:
            continue
        except Exception as e:
            continue
 
    print(red(f"  ✘ '{keyword}' TIMEOUT after {POLL_TIMEOUT // 60} min (snapshot: {snapshot_id})"))
    return keyword, []
 
 
async def poll_all(keyword_to_snapshot, run_folder):
    """Poll ALL snapshots concurrently."""
    headers = {"Authorization": f"Bearer {API_TOKEN}"}
    all_results = {}
 
    async with aiohttp.ClientSession() as session:
        tasks = [
            poll_one(session, kw, sid, run_folder, headers)
            for kw, sid in keyword_to_snapshot.items()
        ]
        for coro in asyncio.as_completed(tasks):
            keyword, records = await coro
            all_results[keyword] = records
 
    return all_results
 
 
# ── Save helpers ─────────────────────────────────────────────────────────────
 
def save_keyword_results(keyword, records, run_folder):
    """Save one keyword's results immediately (raw JSON)."""
    if not records:
        return
    safe_name = "".join(c for c in keyword if c.isalnum() or c in " -_").strip().replace(" ", "_")[:50]
    path = os.path.join(run_folder, "per_keyword", f"{safe_name}.json")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w") as f:
        json.dump(records, f, indent=2, default=str)
 
 
def save_combined(all_results, run_folder, keywords):
    """Merge all keyword results into one Excel + raw JSON."""
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
 
    # Flatten all records
    all_records = []
    for kw, records in all_results.items():
        all_records.extend(records)
 
    if not all_records:
        print(red("  No records to save."))
        return
 
    # Raw JSON
    raw_path = os.path.join(run_folder, f"raw_{ts}.json")
    with open(raw_path, "w") as f:
        json.dump(all_records, f, indent=2, default=str)
    print(f"📦 Raw JSON: {raw_path} ({len(all_records)} records)")
 
    # DataFrame
    df = pd.json_normalize(all_records, max_level=2)
    available = [col for col in OUTPUT_COLUMNS if col in df.columns]
    df_filtered = df[available]
 
    # Excel
    xlsx_path = os.path.join(run_folder, f"results_{ts}.xlsx")
    df_filtered.to_excel(xlsx_path, index=False, engine="openpyxl")
    print(green(f"✔ Excel: {xlsx_path} ({len(df_filtered)} rows)"))
 
    # Keyword breakdown
    print(f"\n📊 Results per keyword:")
    kw_col = "discovery_input.search_keyword"
    if kw_col in df_filtered.columns:
        counts = df_filtered[kw_col].value_counts()
        for kw, count in counts.items():
            print(f"  {kw}: {count}")
        missing_kws = [kw for kw in keywords if kw not in set(counts.index)]
        if missing_kws:
            print(yellow(f"\n  ⚠ {len(missing_kws)} keyword(s) returned 0 results"))
 
    # Run log
    log = {
        "timestamp": datetime.now().isoformat(),
        "config": {
            "country": COUNTRY, "num_of_posts": NUM_OF_POSTS,
            "max_concurrent": MAX_CONCURRENT, "total_keywords": len(keywords),
        },
        "keywords": keywords,
        "results_per_keyword": {
            kw: len(recs) for kw, recs in all_results.items()
        },
        "total_records": len(all_records),
        "keywords_with_results": sum(1 for r in all_results.values() if r),
        "keywords_without_results": sum(1 for r in all_results.values() if not r),
    }
    log_path = os.path.join(run_folder, "run_log.json")
    with open(log_path, "w") as f:
        json.dump(log, f, indent=2)
    print(f"📋 Run log: {log_path}")
 
    return xlsx_path
 
 
# ── Main ─────────────────────────────────────────────────────────────────────
 
def main():
    print("=" * 60)
    print("  TikTok Keyword Scraper — Bright Data (Production)")
    print("=" * 60)
 
    if not API_TOKEN:
        print(red("✘ BRIGHT_DATA_API_TOKEN not set in .env"))
        sys.exit(1)
 
    if not os.path.exists(INPUT_EXCEL_PATH):
        print(red(f"✘ File not found: {INPUT_EXCEL_PATH}"))
        sys.exit(1)
 
    if not test_connection():
        sys.exit(1)
 
    # Load keywords
    keywords = read_keywords(INPUT_EXCEL_PATH, INPUT_SHEET_NAME)
    if MAX_KEYWORDS:
        keywords = keywords[:MAX_KEYWORDS]
    print(f"\n📋 {len(keywords)} keyword(s)")
    print(f"📊 {NUM_OF_POSTS} posts/keyword → up to {len(keywords) * NUM_OF_POSTS} records")
    print(f"🔀 Max concurrent: {MAX_CONCURRENT}")
 
    if not keywords:
        print(red("✘ No keywords."))
        sys.exit(1)
 
    # Create run folder
    run_ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    run_folder = os.path.join(OUTPUT_FOLDER, run_ts)
    os.makedirs(os.path.join(run_folder, "per_keyword"), exist_ok=True)
    print(f"📁 Output: {run_folder}/\n")
 
    start_time = time.time()
 
    # ── Step 1: TRIGGER all keywords ──
    print(f"🚀 Triggering {len(keywords)} keywords...")
    trigger_start = time.time()
    keyword_to_snapshot = asyncio.run(trigger_all(keywords))
    triggered = len(keyword_to_snapshot)
    failed_trigger = len(keywords) - triggered
    print(green(f"\n  ✔ {triggered} snapshots triggered ({elapsed_str(trigger_start)})"))
    if failed_trigger:
        print(yellow(f"  ⚠ {failed_trigger} failed to trigger"))
 
    # Save snapshot map for resume capability
    snap_map_path = os.path.join(run_folder, "snapshot_map.json")
    with open(snap_map_path, "w") as f:
        json.dump(keyword_to_snapshot, f, indent=2)
 
    if not keyword_to_snapshot:
        print(red("✘ No snapshots triggered."))
        sys.exit(1)
 
    # ── Step 2: POLL all snapshots ──
    print(f"\n⏳ Polling {triggered} snapshots (timeout {POLL_TIMEOUT // 60} min each)...\n")
    all_results = asyncio.run(poll_all(keyword_to_snapshot, run_folder))
 
    # ── Step 3: SAVE combined ──
    print(f"\n{'─' * 40}")
    save_combined(all_results, run_folder, keywords)
 
    # Summary
    total_records = sum(len(r) for r in all_results.values())
    success = sum(1 for r in all_results.values() if r)
    empty = sum(1 for r in all_results.values() if not r)
    total_time = elapsed_str(start_time)
 
    print(green(f"\n{'=' * 60}"))
    print(green(f"  DONE — {total_records} records in {total_time}"))
    print(green(f"  {success}/{triggered} keywords returned results"))
    if empty:
        print(yellow(f"  {empty} keywords returned 0 results"))
    if failed_trigger:
        print(yellow(f"  {failed_trigger} keywords failed to trigger"))
    print(green(f"  Output: {run_folder}/"))
    print(green(f"{'=' * 60}"))
 
 
if __name__ == "__main__":
    main()