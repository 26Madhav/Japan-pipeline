"""
MOMENTUM FILTER 2: Alpha Screen - Risk-Adjusted Performance, YEARLY.

Per the deck: "Regress stocks on all Indices and select the ones that have
Beta > 0.7 and Alpha > 0 for minimum 1 Index. (The stock must show
positive risk-adjusted returns in every single year over the last 5
years.)"

DIFFERENT FROM VALUE'S ALPHA/BETA FILTER: Value pools all years into ONE
regression per stock-index pair. Momentum instead runs a SEPARATE
regression per year and requires EVERY year to independently pass.

For each stock (Filter 1 survivors) and EACH year separately (2021, 2022,
2023 - same honest 3-vs-5-year data limitation as Value):
    - Compute the stock's daily log returns for THAT YEAR ONLY.
    - For EVERY index/ETF (28 of them), compute the same for that year.
    - Regress stock_return ~ index_return for that year.
    - The stock passes THAT YEAR if Beta > 0.7 AND Alpha > 0 against AT
      LEAST ONE index.

A stock passes Filter 2 overall only if it passes EVERY required year.

Inputs:
    momentumimp/01_filter1_passing_stocks.csv
    topix/02_daily_prices_wide.csv
    data_csv/*_prices.csv

Outputs (in momentumimp/):
    02_filter2_passing_stocks.csv
    02_filter2_detail.csv
    02_filter2_rejected_report.csv
    02_filter2_SUMMARY.txt

Usage:
    python momentumimp_filter2.py
"""

import csv
import math
from pathlib import Path
from datetime import datetime
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
# MOMENTUMIMP_DIR will be set after parsing args
CSV_DIR = ROOT / "data_csv"

import argparse

parser = argparse.ArgumentParser(description='Momentum Filter 2')
parser.add_argument('--years', type=str, default='2021,2022,2023', help='Comma-separated years (e.g., 2021,2022,2023)')
parser.add_argument('--out_dir', type=str, default='momentumimp', help='Output directory')
args, unknown = parser.parse_known_args()
REQUIRED_YEARS = [int(y) for y in args.years.split(',') if y]
OUT_DIR = Path(args.out_dir)
MOMENTUMIMP_DIR = OUT_DIR
BETA_THRESHOLD = 0.7
ALPHA_THRESHOLD = 0.0
MIN_OVERLAPPING_DAYS = 30

INPUT_STOCKS = MOMENTUMIMP_DIR / "01_filter1_passing_stocks.csv"
STOCK_PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"


def parse_date(s):
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            continue
    return None


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        v = float(s)
        if v != v or v in (float("inf"), float("-inf")):
            return None
        return v
    except (TypeError, ValueError):
        return None


def log_returns_from_closes(dated_closes):
    returns = {}
    prev_close = None
    for d, close in dated_closes:
        if prev_close is not None and prev_close > 0 and close > 0:
            returns[d] = math.log(close / prev_close)
        prev_close = close
    return returns


def load_stock_prices():
    if not STOCK_PRICES_FILE.exists():
        print(f"MISSING INPUT: {STOCK_PRICES_FILE}")
        return None
    print(f"Loading stock prices from {STOCK_PRICES_FILE.name} ...")
    with open(STOCK_PRICES_FILE, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        header = reader.fieldnames
        codes = sorted({col[:-6] for col in header if col.endswith("_Close")})
        stock_series = {code: [] for code in codes}
        for row in reader:
            d = parse_date(row.get("Date", ""))
            if d is None:
                continue
            for code in codes:
                close = safe_float(row.get(f"{code}_Close", ""))
                if close is not None:
                    stock_series[code].append((d, close))
    for code in stock_series:
        stock_series[code].sort(key=lambda pair: pair[0])
    print(f"  Loaded price series for {len(stock_series):,} stocks.")
    return stock_series


def load_index_prices():
    index_files = sorted(CSV_DIR.glob("*_prices.csv"))
    if not index_files:
        print(f"MISSING: no *_prices.csv files found in {CSV_DIR}")
        return None
    print(f"Loading {len(index_files)} index/ETF price files ...")
    index_series = {}
    for path in index_files:
        index_name = path.stem
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            fieldnames = reader.fieldnames or []
            close_col = "Adj Close" if "Adj Close" in fieldnames else "Close"
            series = []
            for row in reader:
                d = parse_date(row.get("Date", ""))
                close = safe_float(row.get(close_col, ""))
                if d is not None and close is not None:
                    series.append((d, close))
            series.sort(key=lambda pair: pair[0])
            index_series[index_name] = series
    print(f"  Loaded {len(index_series)} index series.")
    return index_series


def ols_alpha_beta(x_returns, y_returns):
    n = len(x_returns)
    if n < 2:
        return None, None
    mean_x = sum(x_returns) / n
    mean_y = sum(y_returns) / n
    cov_xy = sum((x - mean_x) * (y - mean_y) for x, y in zip(x_returns, y_returns))
    var_x = sum((x - mean_x) ** 2 for x in x_returns)
    if var_x == 0:
        return None, None
    beta = cov_xy / var_x
    alpha = mean_y - beta * mean_x
    return alpha, beta


def main():
    if not INPUT_STOCKS.exists():
        print(f"MISSING INPUT: {INPUT_STOCKS} - run momentumimp_filter1.py first.")
        return

    with open(INPUT_STOCKS, newline="", encoding="utf-8-sig") as f:
        stock_rows = list(csv.DictReader(f))
    stock_codes = [row["Code"].strip() for row in stock_rows]
    stock_names = {row["Code"].strip(): row.get("CompanyName", "") for row in stock_rows}
    print(f"Stocks entering Momentum Filter 2: {len(stock_codes):,}")

    stock_prices = load_stock_prices()
    if stock_prices is None:
        return
    index_prices = load_index_prices()
    if index_prices is None:
        return

    def yearly_returns(dated_closes):
        by_year = defaultdict(list)
        for d, close in dated_closes:
            by_year[d.year].append((d, close))
        result = {}
        for year, series in by_year.items():
            series.sort(key=lambda pair: pair[0])
            result[year] = log_returns_from_closes(series)
        return result

    stock_yearly_returns = {code: yearly_returns(stock_prices.get(code, [])) for code in stock_codes}
    index_yearly_returns = {name: yearly_returns(series) for name, series in index_prices.items()}

    print("Running regressions (per stock x year x index)...")

    MOMENTUMIMP_DIR.mkdir(parents=True, exist_ok=True)
    detail_rows = []
    year_results = {code: {} for code in stock_codes}

    for i, code in enumerate(stock_codes):
        if (i + 1) % 50 == 0:
            print(f"  ... {i + 1:,} / {len(stock_codes):,} stocks processed")

        for year in REQUIRED_YEARS:
            stock_ret_by_date = stock_yearly_returns.get(code, {}).get(year, {})
            if not stock_ret_by_date:
                year_results[code][year] = {"passed": False, "reason": "no stock price data this year"}
                continue

            year_passed = False
            best = None

            for index_name, idx_returns_by_year in index_yearly_returns.items():
                index_ret_by_date = idx_returns_by_year.get(year, {})
                if not index_ret_by_date:
                    continue
                common_dates = sorted(set(stock_ret_by_date) & set(index_ret_by_date))
                if len(common_dates) < MIN_OVERLAPPING_DAYS:
                    continue
                x = [index_ret_by_date[d] for d in common_dates]
                y = [stock_ret_by_date[d] for d in common_dates]
                alpha, beta = ols_alpha_beta(x, y)
                if alpha is None:
                    continue
                passed_this_index = (beta > BETA_THRESHOLD) and (alpha > ALPHA_THRESHOLD)

                detail_rows.append({
                    "Code": code, "CompanyName": stock_names.get(code, ""),
                    "Year": year, "Index": index_name,
                    "Alpha": round(alpha, 6), "Beta": round(beta, 4),
                    "OverlappingDays": len(common_dates), "Passed": passed_this_index,
                })

                if passed_this_index:
                    year_passed = True
                    if best is None or beta > best[2]:
                        best = (index_name, alpha, beta)

            if year_passed:
                year_results[code][year] = {"passed": True, "best_index": best[0], "best_alpha": best[1], "best_beta": best[2]}
            else:
                year_results[code][year] = {"passed": False, "reason": "no index cleared Beta>0.7 AND Alpha>0 this year"}

    detail_path = MOMENTUMIMP_DIR / "02_filter2_detail.csv"
    with open(detail_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["Code", "CompanyName", "Year", "Index", "Alpha", "Beta", "OverlappingDays", "Passed"])
        writer.writeheader()
        writer.writerows(detail_rows)
    print(f"\nDetail file: {detail_path}")

    passing, rejected = [], []
    for code in stock_codes:
        failed_years = [y for y in REQUIRED_YEARS if not year_results[code].get(y, {}).get("passed")]
        if not failed_years:
            passing.append(code)
        else:
            rejected.append((code, failed_years))

    print(f"\nPassed Momentum Filter 2 (every year 2021-2023): {len(passing):,}")
    print(f"Rejected: {len(rejected):,}")

    pass_path = MOMENTUMIMP_DIR / "02_filter2_passing_stocks.csv"
    with open(pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        header = ["Code", "CompanyName"]
        for year in REQUIRED_YEARS:
            header += [f"BestIndex_{year}", f"Alpha_{year}", f"Beta_{year}"]
        writer.writerow(header)
        for code in passing:
            row = [code, stock_names.get(code, "")]
            for year in REQUIRED_YEARS:
                r = year_results[code][year]
                row += [r["best_index"], round(r["best_alpha"], 6), round(r["best_beta"], 4)]
            writer.writerow(row)
    print(f"Output: {pass_path}")

    reject_path = MOMENTUMIMP_DIR / "02_filter2_rejected_report.csv"
    with open(reject_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "FailedYears", "Reason"])
        for code, failed_years in rejected:
            reasons = "; ".join(f"{y}: {year_results[code][y].get('reason', '')}" for y in failed_years)
            writer.writerow([code, stock_names.get(code, ""), ";".join(str(y) for y in failed_years), reasons])
    print(f"Output: {reject_path}")

    total = len(stock_codes)
    pass_rate = (len(passing) / total * 100) if total else 0
    summary_path = MOMENTUMIMP_DIR / "02_filter2_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("MOMENTUM FILTER 2 SUMMARY (Alpha/Beta, every single year 2021-2023)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Entered: {total:,}\nPASSED: {len(passing):,}\nREJECTED: {len(rejected):,}\n")
        f.write(f"Pass rate: {pass_rate:.1f}%\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(passing):,} / {total:,} stocks passed Momentum Filter 2")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()
