import os, sys, csv
import run_value_pipeline_and_backtest as value_backtest
import pandas as pd
import numpy as np
import openpyxl
from pathlib import Path
from datetime import datetime, date

# Constants – same as value but using momentum stage files
ROOT = Path(__file__).resolve().parent.parent
TOPIX_DIR = ROOT / "topix"
MOMENTUM_DIR = ROOT / "momentumimp"
CSV_DIR = ROOT / "data_csv"

# Data files
UNIVERSE_FILE = TOPIX_DIR / "01_topix_universe.csv"
PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"
ROE_FILE = TOPIX_DIR / "03_roe_all_years.csv"
ROCE_FILE = TOPIX_DIR / "04_roce_all_years.csv"
PEPBPS_FILE = TOPIX_DIR / "05_pe_pb_ps_all_years.csv"
MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"

# Momentum stage files (outputs of the momentum filter scripts)
MOM_FILTER1 = MOMENTUM_DIR / "01_filter1_passing_stocks.csv"
MOM_FILTER2 = MOMENTUM_DIR / "02_filter2_passing_stocks.csv"
MOM_FILTER3 = MOMENTUM_DIR / "03_filter3_passing_stocks.csv"
MOM_FILTER4 = MOMENTUM_DIR / "04_filter4_passing_stocks.csv"

# Back‑test parameters
ENTRY_TARGET = pd.Timestamp(date(2024, 4, 1))
CHECKPOINT_2 = pd.Timestamp(date(2026, 4, 1))
TOTAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252

def load_data():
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
    # Build column list for those codes present in the wide price file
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
    ann_return = ((final / initial) ** (TRADING_DAYS_PER_YEAR / n_days) - 1) * 100 if n_days > 0 else np.nan
    ann_vol = daily_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100
    neg_ret = daily_ret[daily_ret < 0]
    downside_vol = neg_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100 if len(neg_ret) else np.nan
    # drawdown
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
        print(f"Missing stage file {path}")
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        return [row["Code"].strip() for row in reader]

def write_excel(portfolio_results, stage_counts, out_path):
    wb = openpyxl.Workbook()
    # Funnel sheet – we just list stage counts
    fs = wb.active
    fs.title = "Funnel"
    stages = ["Filter1", "Filter2", "Filter3", "Filter4", "TOPIX"]
    for i, stage in enumerate(stages, start=1):
        fs.cell(row=i, column=1, value=stage)
        count = stage_counts.get(stage)
        if count is not None:
            fs.cell(row=i, column=2, value=count)
        else:
            fs.cell(row=i, column=2, value="")
    # Daily Values – similar to value script (simplified)
    dv = wb.create_sheet("Daily Values")
    dates = None
    for label, res in portfolio_results.items():
        if dates is None:
            dates = res["series"].index
        else:
            dates = dates.union(res["series"].index)
    dates = sorted(dates)
    dv.cell(row=1, column=1, value="Date")
    col = 2
    col_map = {}
    for label in portfolio_results:
        dv.cell(row=1, column=col, value=f"{label} Value")
        dv.cell(row=1, column=col+1, value=f"{label} Return")
        col_map[label] = (col, col+1)
        col += 2
    for r, d in enumerate(dates, start=2):
        dv.cell(row=r, column=1, value=d.strftime('%Y-%m-%d'))
        for label, (vcol, rcol) in col_map.items():
            val = portfolio_results[label]["series"].get(d)
            dv.cell(row=r, column=vcol, value=val)
            if r > 2:
                prev = dv.cell(row=r-1, column=vcol).value
                if prev is not None and val is not None:
                    dv.cell(row=r, column=rcol, value=(val/prev)-1)
    # Summary sheet
    sm = wb.create_sheet("Summary")
    metrics = ["Initial Capital", "Final Capital", "Total Return %", "Days Simulated", "Annualized Return %", "Annualized Volatility %", "Max Drawdown %", "Accuracy %", "Gain/Loss Ratio", "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio"]
    sm.cell(row=1, column=1, value="Metric")
    for i, label in enumerate(portfolio_results, start=2):
        sm.cell(row=1, column=i, value=label)
    for r, metric in enumerate(metrics, start=2):
        sm.cell(row=r, column=1, value=metric)
        for c, label in enumerate(portfolio_results, start=2):
            res = portfolio_results[label]
            if metric == "Initial Capital":
                val = res["initial"]
            elif metric == "Final Capital":
                val = res["final"]
            elif metric == "Total Return %":
                val = res["total_return"]
            elif metric == "Days Simulated":
                val = res["n_days"]
            elif metric == "Annualized Return %":
                val = res["ann_return"]
            elif metric == "Annualized Volatility %":
                val = res["ann_vol"]
            elif metric == "Max Drawdown %":
                val = res["max_dd"]
            elif metric == "Accuracy %":
                val = res["accuracy"]
            elif metric == "Gain/Loss Ratio":
                val = res["gain_loss"]
            elif metric == "Calmar Ratio":
                val = res["calmar"]
            elif metric == "Sharpe Ratio":
                val = res["sharpe"]
            elif metric == "Sortino Ratio":
                val = res["sortino"]
            else:
                val = None
            sm.cell(row=r, column=c, value=val)
    out_path = Path(out_path)
    os.makedirs(out_path.parent, exist_ok=True)
    wb.save(out_path)
    print(f"Workbook saved to {out_path}")

def main():
    # Load core data
    universe, prices, roe, roce, pepbps, membership = load_data()
    # Load stage code lists (raw stage identifiers)
    stage_codes_raw = {
        "Filter1": load_stage_codes(MOM_FILTER1),
        "Filter2": load_stage_codes(MOM_FILTER2),
        "Filter3": load_stage_codes(MOM_FILTER3),
        "Filter4": load_stage_codes(MOM_FILTER4),
    }
    # Friendly stage names matching the Value script's naming convention
    stage_names = [
        "Filter 1 (3yr data avail)",
        "Filter 2 (Profitability)",
        "Filter 3 (Alpha/Beta)",
        "Filter 4 (Valuation)"
    ]
    # Map friendly names to code lists
    stage_codes = {
        name: stage_codes_raw[raw_name]
        for name, raw_name in zip(stage_names, ["Filter1", "Filter2", "Filter3", "Filter4"])
    }
    # TOPIX benchmark (same as value)
    # Load TOPIX index price series using corrected file
    TOPIX_INDEX_PRICE_FILE = ROOT / "data_csv" / "topix_etf_1306_prices.csv"
    topix_df = pd.read_csv(TOPIX_INDEX_PRICE_FILE, parse_dates=["Date"])
    # Determine entry and exit dates
    entry_date = first_trading_day_on_or_after(prices["Date"], ENTRY_TARGET)
    exit_date = first_trading_day_on_or_after(prices["Date"], CHECKPOINT_2)
    if entry_date is None or exit_date is None:
        print("Could not find entry/exit dates in price data.")
        sys.exit(1)
    print(f"Entry: {entry_date}, Exit: {exit_date}")
    # Simulate portfolios for each stage using friendly names
    portfolio_results = {}
    for stage_name, codes in stage_codes.items():
        print(f"Simulating {stage_name} with {len(codes)} stocks")
        series = simulate_equal_weight(codes, prices, entry_date, exit_date, TOTAL_CAPITAL)
        portfolio_results[stage_name] = compute_metrics(series)
    # TOPIX benchmark (named consistent with value script)
    topix_prices = topix_df[(topix_df["Date"] >= entry_date) & (topix_df["Date"] <= exit_date)].copy()
    close_col = "Adj Close" if "Adj Close" in topix_prices.columns else "Close"
    topix_series = topix_prices.set_index("Date")[close_col]
    units = TOTAL_CAPITAL / topix_series.iloc[0]
    topix_portfolio = topix_series * units
    portfolio_results["TOPIX Index"] = compute_metrics(topix_portfolio)
    # Construct a funnel dict matching the format expected by the Value script's writer
    funnel = {
        "label": "Momentum 2021-23 window",
        "years": [2021, 2022, 2023],
        "valuation_year": 2023,
        "stages": [(name, stage_codes[name]) for name in stage_names]
    }
    # Write Excel report using the same writer as the Value script for identical layout
    out_path = ROOT / "momentumimp" / "momentum_backtest_report.xlsx"
    value_backtest.write_excel_report(portfolio_results, [funnel], str(out_path))

if __name__ == "__main__":
    main()
