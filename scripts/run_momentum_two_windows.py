import os, sys, csv
import pandas as pd
import numpy as np
import openpyxl
from pathlib import Path
from datetime import datetime, date
import subprocess
import shutil

# Import the Excel writer used by the value pipeline
import run_value_pipeline_and_backtest as value_backtest

ROOT = Path(__file__).resolve().parent.parent
TOPIX_DIR = ROOT / "topix"
CSV_DIR = ROOT / "data_csv"

# Core data files (same as value pipeline)
UNIVERSE_FILE = TOPIX_DIR / "01_topix_universe.csv"
PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"
ROE_FILE = TOPIX_DIR / "03_roe_all_years.csv"
ROCE_FILE = TOPIX_DIR / "04_roce_all_years.csv"
PEPBPS_FILE = TOPIX_DIR / "05_pe_pb_ps_all_years.csv"
MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"
TOPIX_INDEX_PRICE_FILE = ROOT / "data_csv" / "topix_etf_1306_prices.csv"

# Back‑test parameters (same as before)
ENTRY_TARGET = pd.Timestamp(date(2024, 4, 1))
CHECKPOINT_2 = pd.Timestamp(date(2026, 4, 1))
TOTAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252

def load_core_data():
    universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
    prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
    roe = pd.read_csv(ROE_FILE, dtype={"Code": str})
    roce = pd.read_csv(ROCE_FILE, dtype={"Code": str})
    pepbps = pd.read_csv(PEPBPS_FILE, dtype={"Code": str})
    membership = pd.read_csv(MEMBERSHIP_FILE, dtype={"Code": str})
    return universe, prices, roe, roce, pepbps, membership

def first_trading_day_on_or_after(dates, target):
    valid = dates[dates >= target]
    return valid.min() if len(valid) else None

def simulate_equal_weight(codes, prices, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].copy()
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]
    if not close_cols:
        return pd.Series(dtype=float)
    entry_prices = window.iloc[0][close_cols]
    shares = (capital / len(close_cols)) / entry_prices
    portfolio = (window[close_cols] * shares).sum(axis=1)
    portfolio.index = window["Date"]
    return portfolio

def compute_metrics(portfolio):
    v = portfolio.dropna()
    daily_ret = v.pct_change().dropna()
    initial, final = v.iloc[0], v.iloc[-1]
    n_days = len(v) - 1
    total_return = (final / initial - 1) * 100
    ann_return = ((final / initial) ** (TRADING_DAYS_PER_YEAR / n_days) - 1) * 100 if n_days else np.nan
    ann_vol = daily_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100
    neg_ret = daily_ret[daily_ret < 0]
    downside_vol = neg_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100 if len(neg_ret) else np.nan
    running_peak = v.cummax()
    drawdown = (v - running_peak) / running_peak
    max_dd = drawdown.min() * 100
    trough_date = drawdown.idxmin()
    peak_date = v.loc[:trough_date].idxmax()
    post = v.loc[trough_date:]
    recovered = post[post >= running_peak.loc[trough_date]]
    recovery_date = recovered.index.min() if len(recovered) else None
    accuracy = (daily_ret > 0).mean() * 100
    pos_avg = daily_ret[daily_ret > 0].mean()
    neg_avg = daily_ret[daily_ret < 0].mean()
    gain_loss = pos_avg / abs(neg_avg) if neg_avg else np.nan
    calmar = ann_return / abs(max_dd) if max_dd else np.nan
    sharpe = ann_return / ann_vol if ann_vol else np.nan
    sortino = ann_return / downside_vol if downside_vol else np.nan
    return {
        "series": v,
        "initial": initial,
        "final": final,
        "total_return": total_return,
        "n_days": n_days,
        "ann_return": ann_return,
        "ann_vol": ann_vol,
        "downside_vol": downside_vol,
        "max_dd": max_dd,
        "peak_date": peak_date,
        "trough_date": trough_date,
        "recovery_date": recovery_date,
        "accuracy": accuracy,
        "gain_loss": gain_loss,
        "calmar": calmar,
        "sharpe": sharpe,
        "sortino": sortino,
    }

def load_stage_codes(path):
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [row["Code"].strip() for row in csv.DictReader(f)]

def run_window(years, valuation_year, label):
    # Run the four momentum filter scripts, using the default output folder (momentumimp)
    subprocess.check_call([
        sys.executable, "scripts/momentumimp_filter1.py",
        f"--years={','.join(str(y) for y in years)}",
        "--out_dir=momentumimp"
    ])
    subprocess.check_call([
        sys.executable, "scripts/momentumimp_filter2.py",
        f"--years={','.join(str(y) for y in years)}",
        "--out_dir=momentumimp"
    ])
    subprocess.check_call([
        sys.executable, "scripts/momentumimp_filter3.py",
        f"--years={','.join(str(y) for y in years)}",
        "--out_dir=momentumimp"
    ])
    subprocess.check_call([
        sys.executable, "scripts/momentumimp_filter4.py",
        f"--valuation_year={valuation_year}",
        "--out_dir=momentumimp"
    ])
    # Load stage code lists from the shared output folder
    out_dir = ROOT / "momentumimp"
    stage_codes = {
        "Filter 1 (3yr data avail)": load_stage_codes(out_dir / "01_filter1_passing_stocks.csv"),
        "Filter 2 (Profitability)": load_stage_codes(out_dir / "02_filter2_passing_stocks.csv"),
        "Filter 3 (Alpha/Beta)": load_stage_codes(out_dir / "03_filter3_passing_stocks.csv"),
        "Filter 4 (Valuation)": load_stage_codes(out_dir / "04_filter4_passing_stocks.csv"),
    }
    funnel = {
        "label": label,
        "years": years,
        "valuation_year": valuation_year,
        "stages": [(name, codes) for name, codes in stage_codes.items()]
    }
    return funnel, stage_codes

def main():
    # Load core data (used for back‑test of the first window only)
    universe, prices, roe, roce, pepbps, membership = load_core_data()

    # Run both windows and collect funnel data
    funnel_2123, stage_codes_2123 = run_window([2021, 2022, 2023], 2023, "2021-23 window")
    funnel_2224, stage_codes_2224 = run_window([2022, 2023, 2024], 2024, "2022-24 window")

    # Back‑test – use the first window's stage lists (identical to value pipeline's approach)
    portfolio_results = {}
    for stage_name, codes in stage_codes_2123.items():
        print(f"Simulating {stage_name} ({len(codes)} stocks)...")
        series = simulate_equal_weight(codes, prices, ENTRY_TARGET, CHECKPOINT_2, TOTAL_CAPITAL)
        portfolio_results[stage_name] = compute_metrics(series)
    # TOPIX benchmark (same as value script)
    topix_df = pd.read_csv(TOPIX_INDEX_PRICE_FILE, parse_dates=["Date"])
    entry_date = first_trading_day_on_or_after(prices["Date"], ENTRY_TARGET)
    exit_date = first_trading_day_on_or_after(prices["Date"], CHECKPOINT_2)
    topix_prices = topix_df[(topix_df["Date"] >= entry_date) & (topix_df["Date"] <= exit_date)].copy()
    close_col = "Adj Close" if "Adj Close" in topix_prices.columns else "Close"
    topix_series = topix_prices.set_index("Date")[close_col]
    topix_portfolio = topix_series * (TOTAL_CAPITAL / topix_series.iloc[0])
    portfolio_results["TOPIX Index"] = compute_metrics(topix_portfolio)

    # Write final Excel using the same writer as the value pipeline for identical layout
    # Save the report in a dedicated output folder (preserves the file after cleanup)
    output_dir = ROOT / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / "momentum_backtest_two_windows_report.xlsx"
    value_backtest.write_excel_report(portfolio_results, [funnel_2123, funnel_2224], str(out_path))
    print(f"\nDone. Report written to {out_path}")
    # Clean up intermediate CSV files – the folder is no longer needed after the report is written
    shutil.rmtree(ROOT / "momentumimp")

if __name__ == "__main__":
    main()
