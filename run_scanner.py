#!/usr/bin/env python3
"""
Elliott Wave Scanner - Per-Index Runner
Reads INDEX_CHOICE from environment variable so GitHub Actions can run
multiple indices in PARALLEL (via matrix strategy) instead of one long
sequential scan. Each run tags its output rows with the index name so
the website can show separate tabs per index.

Usage (set by GitHub Actions matrix):
    INDEX_CHOICE=SP500 python elliott_wave_scanner.py
    INDEX_CHOICE=NASDAQ100 python elliott_wave_scanner.py
    INDEX_CHOICE=DOW30 python elliott_wave_scanner.py
    INDEX_CHOICE=SP400 python elliott_wave_scanner.py
    INDEX_CHOICE=SP600 python elliott_wave_scanner.py
"""
import os
import sys

INDEX_CHOICE = os.environ.get("INDEX_CHOICE", "CUSTOM").upper().strip()

print(f"{'='*72}")
print(f"RUNNING SCANNER FOR INDEX: {INDEX_CHOICE}")
print(f"{'='*72}")

# Import the core scanner module (contains all universe-fetch + EW logic)
import elliott_wave_core as core

if INDEX_CHOICE == "CUSTOM":
    universe_name = core.CUSTOM_UNIVERSE_NAME
    universe_code = "CUSTOM"
    universe_df = core.pd.DataFrame({
        "Ticker": list(dict.fromkeys(core.CUSTOM_TICKERS)),
    })
    universe_df["Company"] = ""
    universe_df["Sector"] = ""
    universe_df["SubIndustry"] = ""
else:
    try:
        universe_name, universe_code, fetch_fn = core.get_universe_choice(INDEX_CHOICE)
        universe_df = fetch_fn()
    except Exception as e:
        print(f"FATAL: could not resolve universe '{INDEX_CHOICE}': {e}")
        sys.exit(1)

print(f"Universe: {universe_name} ({len(universe_df)} tickers)")

results_lt, results_mt, results_st, results_mn = core.run_scan_for_universe(universe_df, universe_name)

import pandas as pd
df_long = pd.DataFrame(results_lt)
df_mid = pd.DataFrame(results_mt)
df_short = pd.DataFrame(results_st)

df_long_buys = core.build_buy_list(df_long, "LongTerm") if not df_long.empty else pd.DataFrame()
df_mid_buys = core.build_buy_list(df_mid, "MidTerm") if not df_mid.empty else pd.DataFrame()
df_short_buys = core.build_buy_list(df_short, "ShortTerm") if not df_short.empty else pd.DataFrame()

df_tomorrow_buys = pd.concat(
    [df_short_buys, df_mid_buys, df_long_buys], ignore_index=True
)
if not df_tomorrow_buys.empty:
    df_tomorrow_buys = df_tomorrow_buys.sort_values(
        ["TomorrowBuyRank", "EWScore", "Ticker"], ascending=[False, False, True]
    ).reset_index(drop=True)
    df_tomorrow_buys["Universe"] = universe_code  # TAG for per-index tabs

print(f"Tomorrow Buys generated: {len(df_tomorrow_buys)} rows for {universe_code}")

# Write to Supabase, tagged by universe
from supabase_writer import write_tomorrow_buys, write_scan_metadata
write_tomorrow_buys(df_tomorrow_buys, universe_code=universe_code)
write_scan_metadata(universe_code=universe_code, ticker_count=len(universe_df), buy_count=len(df_tomorrow_buys))

print(f"DONE: {universe_code} scan complete.")
