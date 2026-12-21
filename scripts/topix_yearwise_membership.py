"""
Builds a YEAR-BY-YEAR MARKET SEGMENT sheet for EVERY stock, across ALL
market segments found in your data - not narrowed to just Prime/TOPIX.

Your data has these MarketCodeName values (confirmed directly from your
own terminal output):
    プライム              Prime Market (current top tier, since Apr 2022)
    スタンダード          Standard Market (current, since Apr 2022)
    グロース              Growth Market (current, since Apr 2022)
    東証一部              TSE 1st Section (old top tier, pre-2022)
    東証二部              TSE 2nd Section (old 2nd tier, pre-2022)
    マザーズ              Mothers (old growth market, pre-2022, ->Growth)
    JASDAQ スタンダード   JASDAQ Standard (old, pre-2022, ->Standard)
    JASDAQ グロース       JASDAQ Growth (old, pre-2022, ->Growth)
    TOKYO PRO MARKET      Separate professional-investor market
    その他                Other / uncategorized

This script does NOT filter down to one segment - it records, for every
stock, WHICH segment it was in each year, so you can see the full picture:
Prime, Standard, Growth, and the old pre-2022 equivalents, all together.
(Use topix_yearwise_membership.py separately if you specifically want just
the Prime/TOPIX-proxy Y/N view.)

Input:  data_csv/info_2021.csv ... info_2026.csv

Outputs (in market_segments/):
    01_segments_yearwise.csv
        One row per stock, one column per year, containing the ACTUAL
        segment label for that year (blank if not listed that year)
    02_segment_changes.csv
        One row per year-over-year segment CHANGE (not just present/absent -
        also catches a stock moving Standard->Prime, Growth->Standard, etc)
    03_segment_counts_by_year.csv
        Simple pivot: how many stocks were in each segment, each year -
        useful as a sanity check and a quick market-structure overview

Usage:
    python market_segments_yearwise.py
"""

import csv
from pathlib import Path
from collections import defaultdict, Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
OUT_DIR = ROOT / "market_segments"

YEARS = [2021, 2022, 2023, 2024, 2025, 2026]


def normalize_code(raw):
    raw = (raw or "").strip()
    if len(raw) == 5 and raw.endswith("0"):
        return raw[:4]
    return raw


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    # code -> {year -> segment_label}
    segment_by_year = defaultdict(dict)
    names = {}
    years_found = []
    counts_by_year = defaultdict(Counter)

    for year in YEARS:
        path = CSV_DIR / f"info_{year}.csv"
        if not path.exists():
            print(f"  (info_{year}.csv not found, skipping)")
            continue
        years_found.append(year)

        with open(path, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                code = normalize_code(row.get("Code", ""))
                if not code:
                    continue
                segment = row.get("MarketCodeName", row.get("MarketCode", "")).strip()
                names[code] = row.get("CompanyName", names.get(code, ""))
                segment_by_year[code][year] = segment
                counts_by_year[year][segment] += 1

        print(f"  Year {year}: {len(counts_by_year[year]):,} distinct segment labels, "
              f"{sum(counts_by_year[year].values()):,} stock-rows total")

    if not years_found:
        print("\nNo info_<year>.csv files found. Nothing to build.")
        return

    all_codes = sorted(segment_by_year.keys())
    print(f"\nTotal unique stocks across all years: {len(all_codes):,}")

    # --- 1. year-wise segment sheet ---
    sheet_path = OUT_DIR / "01_segments_yearwise.csv"
    with open(sheet_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"] + [f"Segment_{y}" for y in years_found])
        for code in all_codes:
            row = [code, names.get(code, "")]
            for y in years_found:
                row.append(segment_by_year[code].get(y, ""))
            writer.writerow(row)
    print(f"Output: {sheet_path}")

    # --- 2. segment changes (any change, not just join/leave a single segment) ---
    changes_path = OUT_DIR / "02_segment_changes.csv"
    changes = []
    for code in all_codes:
        prev_segment = None
        for y in years_found:
            current_segment = segment_by_year[code].get(y, "")
            if prev_segment is not None and current_segment != prev_segment:
                changes.append((y, code, names.get(code, ""), prev_segment, current_segment))
            if current_segment:
                prev_segment = current_segment

    changes.sort(key=lambda c: (c[0], c[1]))
    with open(changes_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Year", "Code", "CompanyName", "FromSegment", "ToSegment"])
        for year, code, name, from_seg, to_seg in changes:
            writer.writerow([year, code, name, from_seg, to_seg])
    print(f"Output: {changes_path}")
    print(f"Total segment-change events detected: {len(changes):,}")

    # --- 3. simple counts-by-year pivot, for a quick market-structure overview ---
    counts_path = OUT_DIR / "03_segment_counts_by_year.csv"
    all_segments = sorted({seg for year_counts in counts_by_year.values() for seg in year_counts})
    with open(counts_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Segment"] + [str(y) for y in years_found])
        for segment in all_segments:
            row = [segment]
            for y in years_found:
                row.append(counts_by_year[y].get(segment, 0))
            writer.writerow(row)
    print(f"Output: {counts_path}")


if __name__ == "__main__":
    main()