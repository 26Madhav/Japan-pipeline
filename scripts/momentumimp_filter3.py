"""
MOMENTUM FILTER 3: Minimum Profitability - AVERAGE, not every-year.

Per the deck: "Average ROE/ROCE > 10% over 5 years. Lower bar than Value
(10% vs 15%), and uses average not 'every year', since momentum focuses
more on price performance."

DIFFERENT FROM VALUE'S PROFITABILITY FILTER in two ways:
    1. Threshold is 10%, not 15%.
    2. Uses the AVERAGE of ROE (and separately, average ROCE) across all
       available years, not a per-year "every single year" check.

Still keeps the same OR relationship between ROE and ROCE as Value
(matching the production code's "roe_condition | roce_condition" pattern):
a stock passes if EITHER its average ROE > 10% OR its average ROCE > 10%.

HONEST DATA NOTE: "over 5 years" in the deck vs the 3 years (2021-2023)
actually available - the average is computed over whatever years are
present, stated plainly, not silently treated as if it were 5.

Input:  momentumimp/02_filter2_passing_stocks.csv
        topix/03_roe_all_years.csv
        topix/04_roce_all_years.csv
Outputs (in momentumimp/):
    03_filter3_passing_stocks.csv
    03_filter3_rejected_report.csv
    03_filter3_SUMMARY.txt

Usage:
    python momentumimp_filter3.py
"""

import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
# MOMENTUMIMP_DIR will be set after parsing args

import argparse

parser = argparse.ArgumentParser(description='Momentum Filter 3')
parser.add_argument('--years', type=str, default='2021,2022,2023', help='Comma-separated years (e.g., 2021,2022,2023)')
parser.add_argument('--out_dir', type=str, default='momentumimp', help='Output directory')
args, unknown = parser.parse_known_args()
AVAILABLE_YEARS = [int(y) for y in args.years.split(',') if y]
OUT_DIR = Path(args.out_dir)
MOMENTUMIMP_DIR = OUT_DIR
THRESHOLD = 0.10

INPUT_STOCKS = MOMENTUMIMP_DIR / "02_filter2_passing_stocks.csv"
ROE_FILE = TOPIX_DIR / "03_roe_all_years.csv"
ROCE_FILE = TOPIX_DIR / "04_roce_all_years.csv"


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def average_of(row, prefix, years):
    values = [safe_float(row.get(f"{prefix}_{y}", "")) for y in years]
    values = [v for v in values if v is not None]
    if not values:
        return None, 0
    return sum(values) / len(values), len(values)


def main():
    if not INPUT_STOCKS.exists():
        print(f"MISSING INPUT: {INPUT_STOCKS} - run momentumimp_filter2.py first.")
        return
    if not ROE_FILE.exists() or not ROCE_FILE.exists():
        print(f"MISSING INPUT: {ROE_FILE} or {ROCE_FILE} - run topix_build_all.py first.")
        return

    with open(INPUT_STOCKS, newline="", encoding="utf-8-sig") as f:
        stock_rows = list(csv.DictReader(f))
    stock_codes = [row["Code"].strip() for row in stock_rows]
    stock_names = {row["Code"].strip(): row.get("CompanyName", "") for row in stock_rows}
    print(f"Stocks entering Momentum Filter 3: {len(stock_codes):,}")
    print(f"Averaging over years: {AVAILABLE_YEARS} (deck specifies 5 - stated plainly if fewer)")

    with open(ROE_FILE, newline="", encoding="utf-8-sig") as f:
        roe_rows = {row["Code"].strip(): row for row in csv.DictReader(f)}
    with open(ROCE_FILE, newline="", encoding="utf-8-sig") as f:
        roce_rows = {row["Code"].strip(): row for row in csv.DictReader(f)}

    passing = []
    rejected = []

    for code in stock_codes:
        roe_row = roe_rows.get(code, {})
        roce_row = roce_rows.get(code, {})

        avg_roe, n_roe = average_of(roe_row, "ROE", AVAILABLE_YEARS)
        avg_roce, n_roce = average_of(roce_row, "ROCE", AVAILABLE_YEARS)

        roe_ok = avg_roe is not None and avg_roe > THRESHOLD
        roce_ok = avg_roce is not None and avg_roce > THRESHOLD

        if roe_ok or roce_ok:
            passing.append((code, avg_roe, n_roe, avg_roce, n_roce))
        else:
            roe_shown = f"{avg_roe*100:.2f}% (over {n_roe} yrs)" if avg_roe is not None else "no data"
            roce_shown = f"{avg_roce*100:.2f}% (over {n_roce} yrs)" if avg_roce is not None else "no data"
            rejected.append((code, roe_shown, roce_shown))

    print(f"\nPassed Momentum Filter 3 (avg ROE>10% OR avg ROCE>10%): {len(passing):,}")
    print(f"Rejected: {len(rejected):,}")

    MOMENTUMIMP_DIR.mkdir(parents=True, exist_ok=True)

    pass_path = MOMENTUMIMP_DIR / "03_filter3_passing_stocks.csv"
    with open(pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "AvgROE", "YearsUsedForROE", "AvgROCE", "YearsUsedForROCE"])
        for code, avg_roe, n_roe, avg_roce, n_roce in passing:
            writer.writerow([
                code, stock_names.get(code, ""),
                round(avg_roe, 4) if avg_roe is not None else "",
                n_roe,
                round(avg_roce, 4) if avg_roce is not None else "",
                n_roce,
            ])
    print(f"Output: {pass_path}")

    reject_path = MOMENTUMIMP_DIR / "03_filter3_rejected_report.csv"
    with open(reject_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "AvgROE", "AvgROCE"])
        for code, roe_shown, roce_shown in rejected:
            writer.writerow([code, stock_names.get(code, ""), roe_shown, roce_shown])
    print(f"Output: {reject_path}")

    total = len(stock_codes)
    pass_rate = (len(passing) / total * 100) if total else 0
    summary_path = MOMENTUMIMP_DIR / "03_filter3_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("MOMENTUM FILTER 3 SUMMARY (avg ROE>10% OR avg ROCE>10%)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Years averaged over: {AVAILABLE_YEARS}\n")
        f.write(f"Entered: {total:,}\nPASSED: {len(passing):,}\nREJECTED: {len(rejected):,}\n")
        f.write(f"Pass rate: {pass_rate:.1f}%\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(passing):,} / {total:,} stocks passed Momentum Filter 3")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()
