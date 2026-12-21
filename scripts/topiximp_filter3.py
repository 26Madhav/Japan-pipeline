"""
TOPIXIMP - FILTER 3: Alpha/Beta regression, YEARLY, against ALL indices.

For each stock (Filter 2 survivors) and EACH of 2021, 2022, 2023 separately:
    - Compute the stock's daily log returns for that year.
    - For EVERY index/ETF fetched (28 of them), compute that index's daily
      log returns for the same year.
    - Regress stock_return ~ index_return (OLS: stock = alpha + beta * index).
    - The stock PASSES THAT YEAR if Beta > 0.7 AND Alpha > 0 against AT
      LEAST ONE index (not all 28 - just one is enough, per the deck's
      "Beta > 0.7 and Alpha > 0 for minimum 1 Index" rule).

A stock only passes Filter 3 OVERALL if it passes EVERY required year
(2021 AND 2022 AND 2023) - same "every single year" strictness as
Filters 1 and 2, applied here to the yearly Alpha/Beta check.

WHY LOG RETURNS: prices grow multiplicatively, log returns
(ln(P_t / P_t-1)) make day-to-day changes additive and roughly normal,
which is what OLS regression assumes.

Inputs:
    topiximp/02_filter2_passing_stocks.csv   (Filter 2 survivors)
    topix/02_daily_prices_wide.csv           (stock prices, wide format)
    data_csv/*_prices.csv                    (all 28 fetched index/ETF files)

Outputs (in topiximp/):
    03_filter3_passing_stocks.csv    - final stocks passing Filter 3
    03_filter3_detail.csv            - EVERY stock x year x index regression
                                        result (alpha, beta, pass/fail)
    03_filter3_rejected_report.csv   - rejected stocks, with which year(s)
                                        failed and why
    03_filter3_SUMMARY.txt           - funnel counts

Usage:
    python topiximp_filter3.py
"""

import csv
import math
from pathlib import Path
from datetime import datetime
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"
CSV_DIR = ROOT / "data_csv"

REQUIRED_YEARS = [2021, 2022, 2023]
BETA_THRESHOLD = 0.7
ALPHA_THRESHOLD = 0.0
MIN_OVERLAPPING_DAYS = 30

INPUT_STOCKS = TOPIXIMP_DIR / "02_filter2_passing_stocks.csv"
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
        print(f"MISSING INPUT: {INPUT_STOCKS} - run topiximp_filter2.py first.")
        return

    with open(INPUT_STOCKS, newline="", encoding="utf-8-sig") as f:
        stock_rows = list(csv.DictReader(f))
    stock_codes = [row["Code"].strip() for row in stock_rows]
    stock_names = {row["Code"].strip(): row.get("CompanyName", "") for row in stock_rows}
    print(f"Stocks entering Filter 3 (Filter 2 survivors): {len(stock_codes):,}")

    stock_prices = load_stock_prices()
    if stock_prices is None:
        return
    index_prices = load_index_prices()
    if index_prices is None:
        return

    print("\nComputing yearly log-return series for stocks and indices...")

    def yearly_returns(dated_closes):
        by_year = defaultdict(list)
        for d, close in dated_closes:
            by_year[d.year].append((d, close))
        result = {}
        for year, series in by_year.items():
            series.sort(key=lambda pair: pair[0])
            result[year] = log_returns_from_closes(series)
        return result

    stock_yearly_returns = {}
    for code in stock_codes:
        series = stock_prices.get(code, [])
        stock_yearly_returns[code] = yearly_returns(series) if series else {}

    index_yearly_returns = {}
    for name, series in index_prices.items():
        index_yearly_returns[name] = yearly_returns(series)

    print("Running regressions (slow part - one per stock x year x index)...")

    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)
    detail_path = TOPIXIMP_DIR / "03_filter3_detail.csv"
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
                    "OverlappingDays": len(common_dates),
                    "Passed": passed_this_index,
                })

                if passed_this_index:
                    year_passed = True
                    if best is None or beta > best[2]:
                        best = (index_name, alpha, beta)

            if year_passed:
                year_results[code][year] = {
                    "passed": True, "best_index": best[0],
                    "best_alpha": best[1], "best_beta": best[2],
                }
            else:
                year_results[code][year] = {"passed": False, "reason": "no index cleared Beta>0.7 AND Alpha>0 this year"}

    with open(detail_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["Code", "CompanyName", "Year", "Index", "Alpha", "Beta", "OverlappingDays", "Passed"])
        writer.writeheader()
        writer.writerows(detail_rows)
    print(f"\nDetail file (every stock x year x index regression): {detail_path}")

    passing = []
    rejected = []

    for code in stock_codes:
        failed_years = [y for y in REQUIRED_YEARS if not year_results[code].get(y, {}).get("passed")]
        if not failed_years:
            passing.append(code)
        else:
            rejected.append((code, failed_years))

    print(f"\nPassed Filter 3 (Beta>0.7 AND Alpha>0 vs >=1 index, EVERY year 2021-2023): {len(passing):,}")
    print(f"Rejected: {len(rejected):,}")

    pass_path = TOPIXIMP_DIR / "03_filter3_passing_stocks.csv"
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

    reject_path = TOPIXIMP_DIR / "03_filter3_rejected_report.csv"
    with open(reject_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "FailedYears", "Reason"])
        for code, failed_years in rejected:
            reasons = "; ".join(f"{y}: {year_results[code][y].get('reason', '')}" for y in failed_years)
            writer.writerow([code, stock_names.get(code, ""), ";".join(str(y) for y in failed_years), reasons])
    print(f"Output: {reject_path}")

    total = len(stock_codes)
    pass_rate = (len(passing) / total * 100) if total else 0
    summary_path = TOPIXIMP_DIR / "03_filter3_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("FILTER 3 SUMMARY (Alpha/Beta vs all indices, every year 2021-2023)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Entered Filter 3 (Filter 2 survivors): {total:,}\n")
        f.write(f"PASSED: {len(passing):,}\n")
        f.write(f"REJECTED: {len(rejected):,}\n")
        f.write(f"Pass rate: {pass_rate:.1f}%\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(passing):,} / {total:,} stocks passed Filter 3 ({pass_rate:.1f}%)")
    print(f"Full summary: {summary_path}")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()