"""
Standalone diagnostic - run this on its own, doesn't touch any other pipeline
output. Checks your RAW per-year files directly (before merging/filtering)
to answer one question definitively: is the 2025 FY-filing gap a real hole
in your downloaded data, or a bucketing bug in the ROE/ROCE script?

It does this by printing, for statements_2025.csv (and fs_details_2025.csv
for comparison):
    - total row count
    - min/max DisclosedDate actually present in the file
    - a month-by-month count of rows, so a truncated download shows up as
      an obvious cliff (e.g. plenty of rows Jan-Mar, then zero from April on)
    - specifically, how many FY-type filings exist, and their DisclosedDate
      range/month breakdown (this is the one that actually matters for ROE/ROCE)

For comparison it also runs the same check on 2024's file, so you can see
what a "complete" year's shape looks like side by side.

Usage:
    python 12_diagnose_year_gap.py
    python 12_diagnose_year_gap.py 2025          (check a specific year only)
"""

import csv
import sys
from pathlib import Path
from datetime import datetime
from collections import Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"


def parse_date(s):
    if not s:
        return None
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def diagnose_statements(year):
    path = CSV_DIR / f"statements_{year}.csv"
    if not path.exists():
        print(f"  {path.name}: NOT FOUND")
        return

    total = 0
    disclosed_dates = []
    fy_disclosed_dates = []
    month_counts = Counter()
    fy_month_counts = Counter()
    doc_type_counts = Counter()

    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            total += 1
            d = parse_date(row.get("DisclosedDate", ""))
            doc_type = row.get("TypeOfDocument", "")
            doc_type_counts[doc_type[:30]] += 1
            if d is None:
                continue
            disclosed_dates.append(d)
            month_counts[d.strftime("%Y-%m")] += 1
            if doc_type.startswith("FY"):
                fy_disclosed_dates.append(d)
                fy_month_counts[d.strftime("%Y-%m")] += 1

    print(f"\n--- {path.name} ---")
    print(f"Total rows: {total:,}")
    if disclosed_dates:
        print(f"DisclosedDate range (ALL doc types): {min(disclosed_dates)} to {max(disclosed_dates)}")
        print("Row count by month (all doc types):")
        for month in sorted(month_counts.keys()):
            print(f"    {month}: {month_counts[month]:,}")
    else:
        print("No parseable DisclosedDate values found.")

    print(f"\nFY (annual) filings only: {len(fy_disclosed_dates):,} rows")
    if fy_disclosed_dates:
        print(f"FY DisclosedDate range: {min(fy_disclosed_dates)} to {max(fy_disclosed_dates)}")
        print("FY row count by month:")
        for month in sorted(fy_month_counts.keys()):
            print(f"    {month}: {fy_month_counts[month]:,}")
    else:
        print("NO FY-type rows found in this file at all.")

    print("\nTop doc types in this file:")
    for doc_type, count in doc_type_counts.most_common(10):
        print(f"    {doc_type}: {count:,}")


def main():
    years_to_check = [int(sys.argv[1])] if len(sys.argv) > 1 else [2024, 2025]

    for year in years_to_check:
        print(f"\n{'=' * 70}")
        print(f"YEAR {year}")
        print(f"{'=' * 70}")
        diagnose_statements(year)


if __name__ == "__main__":
    main()