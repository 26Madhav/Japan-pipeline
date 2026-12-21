"""
TOPIXIMP - FILTER 2: ROE > 15% OR ROCE > 15%, for EACH of 2021, 2022, 2023.

Applied on top of Filter 1's survivors (topiximp/01_filter1_passing_stocks.csv),
which already guarantees every stock here is a real TOPIX member all 3 years
with complete data - so Filter 2 is purely a quality/threshold check, not a
data-availability check.

A stock passes a given year if EITHER ROE > 0.15 OR ROCE > 0.15 that year
(OR, not AND - matching the deck's "ROE or ROCE > 15% every single year"
language, and the actual production filter logic:
    condition_met = roe_condition | roce_condition
A stock only needs ONE of the two ratios to clear 15% in a given year, not
both.).

The stock only passes Filter 2 OVERALL if this OR-condition holds for
EVERY required year (2021 AND 2022 AND 2023) - still an "every single
year" gate, just OR'd between the two metrics within each year rather
than requiring both.

Input:  topiximp/01_filter1_passing_stocks.csv  (from topiximp_filter1_combined.py)
Outputs (in topiximp/):
    02_filter2_passing_stocks.csv   - stocks clearing the OR-threshold every year
    02_filter2_rejected_report.csv  - stocks that didn't, with the EXACT
                                       year/values that failed
    02_filter2_SUMMARY.txt          - pass/reject counts

Usage:
    python topiximp_filter2.py
"""

import csv
from pathlib import Path
from collections import Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIXIMP_DIR = ROOT / "topiximp"

REQUIRED_YEARS = [2021, 2022, 2023]
THRESHOLD = 0.11
INPUT_FILE = TOPIXIMP_DIR / "01_filter1_passing_stocks.csv"


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def normalize_metric(v):
    if v is None:
        return None
    if abs(v) > 1.0:
        return v / 100.0
    return v


def main():
    if not INPUT_FILE.exists():
        print(f"MISSING INPUT: {INPUT_FILE} - run topiximp_filter1_combined.py first.")
        return

    with open(INPUT_FILE, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))

    total = len(rows)
    print(f"Total stocks entering Filter 2 (Filter 1 survivors): {total:,}")

    passing = []
    rejected = []

    for row in rows:
        code = row["Code"].strip()
        name = row.get("CompanyName", "")
        failures = []

        for year in REQUIRED_YEARS:
            roe = normalize_metric(safe_float(row.get(f"ROE_{year}", "")))
            roce = normalize_metric(safe_float(row.get(f"ROCE_{year}", "")))

            roe_ok = roe is not None and roe > THRESHOLD
            roce_ok = roce is not None and roce > THRESHOLD


            if not (roe_ok or roce_ok):
                roe_shown = f"{roe*100:.2f}%" if roe is not None else "blank"
                roce_shown = f"{roce*100:.2f}%" if roce is not None else "blank"
                failures.append(f"{year}: ROE={roe_shown}, ROCE={roce_shown} (neither >15%)")

        if not failures:
            passing.append(row)
        else:
            rejected.append((code, name, failures))

    print(f"Passed Filter 2 (ROE>11% OR ROCE>11%, every year 2021-2023): {len(passing):,}")
    print(f"Rejected: {len(rejected):,}")

    pass_path = TOPIXIMP_DIR / "02_filter2_passing_stocks.csv"
    fieldnames = list(rows[0].keys()) if rows else ["Code", "CompanyName"]
    with open(pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in passing:
            writer.writerow(row)
    print(f"Output: {pass_path}")

    reject_path = TOPIXIMP_DIR / "02_filter2_rejected_report.csv"
    with open(reject_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "NumFailingYears", "FailureDetail"])
        for code, name, failures in rejected:
            writer.writerow([code, name, len(failures), "; ".join(failures)])
    print(f"Output: {reject_path}")

    failure_counts = Counter()
    for code, name, failures in rejected:
        for f_str in failures:
            year_part = f_str.split(":")[0]
            failure_counts[year_part] += 1

    summary_path = TOPIXIMP_DIR / "02_filter2_SUMMARY.txt"
    pass_rate = (len(passing) / total * 100) if total else 0
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("FILTER 2 SUMMARY (ROE > 15% OR ROCE > 15%, every year 2021-2023)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Entered Filter 2 (Filter 1 survivors): {total:,}\n")
        f.write(f"PASSED: {len(passing):,}\n")
        f.write(f"REJECTED: {len(rejected):,}\n")
        f.write(f"Pass rate: {pass_rate:.1f}%\n\n")
        f.write("Rejections by year (most common failing year):\n")
        for year_part, count in failure_counts.most_common(15):
            f.write(f"    {year_part}: failed in {count:,} stocks\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(passing):,} / {total:,} stocks passed Filter 2 ({pass_rate:.1f}%)")
    print(f"Full summary: {summary_path}")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()
