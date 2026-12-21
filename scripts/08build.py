"""
Builds ONE wide-format price file: one row per trading date, and for every
stock code, two columns: "<code>_Open" and "<code>_Close" (split-adjusted).

This replaces the idea of per-stock or per-year files entirely - it's a
single CSV you can open and scan across all codes and all dates at once.

Uses AdjustmentOpen / AdjustmentClose (split-adjusted) rather than raw
Open/Close, since raw prices break across stock splits - adjusted prices
are what you want for return/regression/ratio calculations anyway.

Input:  data_filtered/daily_quotes_nikkei225.csv
        (falls back to data_merged/daily_quotes_all.csv if that's not found)
Output: data_master/daily_prices_wide.csv

Usage:
    python 08_build_wide_daily_prices.py
"""

import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
FILTERED_INPUT = ROOT / "data_filtered" / "daily_quotes_nikkei225.csv"
MERGED_INPUT = ROOT / "data_merged" / "daily_quotes_all.csv"
OUTPUT_DIR = ROOT / "data_master"


def normalize_code(raw: str) -> str:
    raw = raw.strip()
    if len(raw) == 5 and raw.endswith("0"):
        return raw[:4]
    return raw


def main():
    input_path = FILTERED_INPUT if FILTERED_INPUT.exists() else MERGED_INPUT
    if not input_path.exists():
        print(f"Neither {FILTERED_INPUT} nor {MERGED_INPUT} found.")
        print("Run the earlier pipeline steps first (or pass a path manually).")
        return

    print(f"Reading: {input_path}")

    # date -> code -> (open, close)
    data = {}
    codes_seen = set()

    with open(input_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        row_count = 0
        for row in reader:
            row_count += 1
            date = row.get("Date", "").strip()
            code = normalize_code(row.get("Code", ""))
            open_px = row.get("AdjustmentOpen", "")
            close_px = row.get("AdjustmentClose", "")
            if not date or not code:
                continue
            data.setdefault(date, {})[code] = (open_px, close_px)
            codes_seen.add(code)
            if row_count % 500000 == 0:
                print(f"  ... {row_count:,} rows read")

    print(f"Total rows read: {row_count:,}")
    print(f"Unique dates: {len(data):,}, unique codes: {len(codes_seen):,}")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUTPUT_DIR / "daily_prices_wide.csv"

    sorted_codes = sorted(codes_seen)
    header = ["Date"]
    for code in sorted_codes:
        header.append(f"{code}_Open")
        header.append(f"{code}_Close")

    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for date in sorted(data.keys()):
            row = [date]
            day_data = data[date]
            for code in sorted_codes:
                if code in day_data:
                    row.append(day_data[code][0])
                    row.append(day_data[code][1])
                else:
                    row.append("")
                    row.append("")
            writer.writerow(row)

    print(f"\nWritten: {out_path}")
    print(f"Shape: {len(data):,} dates x {len(sorted_codes):,} stocks "
          f"({len(header)} columns total including Date)")


if __name__ == "__main__":
    main()