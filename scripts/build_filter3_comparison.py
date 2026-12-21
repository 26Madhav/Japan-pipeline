import os
import sys
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# Config
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOPIX_DIR = os.path.join(BASE_DIR, "topix")
TOPIXIMP_DIR = os.path.join(BASE_DIR, "topiximp")

UNIVERSE_FILE = os.path.join(TOPIX_DIR, "00_topix_membership_yearwise.csv")
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_adjusted.csv")
INDEX_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")

ENTRY_1 = pd.Timestamp("2024-04-01")
MID = pd.Timestamp("2025-04-01")
EXIT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
TRADING_DAYS = 252

# Load Data
print("Loading data...")
universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
universe["Code"] = universe["Code"].str.strip()
prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])

def load_codes(filename):
    path = os.path.join(TOPIXIMP_DIR, filename)
    df = pd.read_csv(path, dtype={"Code": str})
    return df["Code"].str.strip().tolist()

def get_p4_codes(y4):
    mask = (universe[f"TOPIX_{y4}"] == 'Y')
    return universe.loc[mask, "Code"].tolist()

# Define Sets
f2_p1 = load_codes("02_filter2_passing_stocks_2024.csv")
f3_p1 = load_codes("03_filter3_passing_stocks_2024.csv")
p4_p1_codes = get_p4_codes(2024)

f2_p2 = load_codes("02_filter2_passing_stocks_2025.csv")
f3_p2 = load_codes("03_filter3_passing_stocks_2025.csv")
p4_p2_codes = get_p4_codes(2025)

p2_p1_codes = f3_p1
p3_p1_codes = list(set(f2_p1) - set(f3_p1))

p2_p2_codes = f3_p2
p3_p2_codes = list(set(f2_p2) - set(f3_p2))

print(f"Period 1 (2024):")
print(f"  P2 (Filter 3 Pass): {len(p2_p1_codes)}")
print(f"  P3 (Rejected by F3): {len(p3_p1_codes)}")
print(f"  P4 (All TOPIX): {len(p4_p1_codes)}")

# Simulation Functions
def simulate_equal_weight(codes, entry_date, exit_date, capital):
    if not codes:
        return pd.Series([capital]*2, index=[entry_date, exit_date]), 0
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]
    
    if not close_cols: raise ValueError("No usable price data")
    
    entry_prices = window.iloc[0][close_cols]
    valid_mask = entry_prices.notna()
    valid_cols = [c for i, c in enumerate(close_cols) if valid_mask.iloc[i]]
    entry_prices = entry_prices[valid_cols]
    
    if not valid_cols:
        return pd.Series([capital]*len(window), index=window["Date"]), 0
        
    shares = (capital / len(valid_cols)) / entry_prices
    portfolio_value = (window[valid_cols].ffill() * shares).sum(axis=1)
    portfolio_value.index = window["Date"]
    return portfolio_value, len(valid_cols)

def simulate_index(entry_date, exit_date, capital):
    df = pd.read_csv(INDEX_FILE, parse_dates=["Date"])
    close_col = "Adj Close" if "Adj Close" in df.columns else "Close"
    
    ret = df[close_col].pct_change()
    bad_idx = ret[ret.abs() > 0.15].index
    for idx in bad_idx:
        if idx > 0 and idx < len(df) - 1:
            df.loc[idx, close_col] = (df.loc[idx-1, close_col] + df.loc[idx+1, close_col]) / 2.0
            
    df = df[(df["Date"] >= entry_date) & (df["Date"] <= exit_date)].sort_values("Date").dropna(subset=[close_col])
    entry_price = df.iloc[0][close_col]
    units = capital / entry_price
    portfolio_value = df[close_col] * units
    portfolio_value.index = df["Date"]
    return portfolio_value, "N/A"

def run_strategy(name, is_index, p1_codes, p2_codes):
    print(f"Simulating {name}...")
    if is_index:
        s1, n1 = simulate_index(ENTRY_1, MID, INITIAL_CAPITAL)
        proceeds = float(s1.iloc[-1])
        s2, n2 = simulate_index(MID, EXIT_2, proceeds)
    else:
        s1, n1 = simulate_equal_weight(p1_codes, ENTRY_1, MID, INITIAL_CAPITAL)
        proceeds = float(s1.iloc[-1])
        s2, n2 = simulate_equal_weight(p2_codes, MID, EXIT_2, proceeds)
        
    full = pd.concat([s1.iloc[:-1], s2])
    return {"name": name, "s1": s1, "s2": s2, "full": full, "n1": n1, "n2": n2, "n_full": f"{n1} -> {n2}" if n1 != "N/A" else "N/A"}

strategies = [
    run_strategy("Actual TOPIX Index", True, None, None),
    run_strategy("Filter 3 Pass (Alpha/Beta)", False, p2_p1_codes, p2_p2_codes),
    run_strategy("Rejected by Filter 3", False, p3_p1_codes, p3_p2_codes),
    run_strategy("All TOPIX (Equal Weight)", False, p4_p1_codes, p4_p2_codes)
]

def compute_metrics(strat, period):
    if period == "Period 1":
        v = strat["s1"].dropna()
        n_stocks = strat["n1"]
    elif period == "Period 2":
        v = strat["s2"].dropna()
        n_stocks = strat["n2"]
    else:
        v = strat["full"].dropna()
        n_stocks = strat["n_full"]

    if n_stocks == 0:
        return [strat["name"], 0, INITIAL_CAPITAL, INITIAL_CAPITAL, 0, 0, 0, 0, 0, 0, "N/A", "N/A", "N/A", 0, 0, 0, 0, 0]

    daily_ret = v.pct_change().dropna()
    initial = v.iloc[0]
    final = v.iloc[-1]
    n_days = len(v) - 1
    
    tot_ret = (final / initial - 1) * 100
    ann_ret = ((final / initial) ** (TRADING_DAYS / n_days) - 1) * 100 if n_days > 0 else np.nan
    ann_vol = daily_ret.std() * np.sqrt(TRADING_DAYS) * 100
    
    neg_ret = daily_ret[daily_ret < 0]
    down_vol = neg_ret.std() * np.sqrt(TRADING_DAYS) * 100 if len(neg_ret) else np.nan
    
    running_peak = v.cummax()
    drawdown = (v - running_peak) / running_peak
    max_dd = drawdown.min() * 100
    trough_date = drawdown.idxmin()
    peak_date = v.loc[:trough_date].idxmax()
    post_trough = v.loc[trough_date:]
    recovered = post_trough[post_trough >= running_peak.loc[trough_date]]
    rec_date = recovered.index.min() if len(recovered) else None
    
    acc = (daily_ret > 0).mean() * 100
    pos_avg = daily_ret[daily_ret > 0].mean()
    neg_avg = daily_ret[daily_ret < 0].mean()
    gl = (pos_avg / abs(neg_avg)) if neg_avg else np.nan
    
    calmar = ann_ret / abs(max_dd) if max_dd else np.nan
    sharpe = ann_ret / ann_vol if ann_vol else np.nan
    sortino = ann_ret / down_vol if down_vol else np.nan
    
    return [
        strat["name"],
        n_stocks,
        initial,
        final,
        tot_ret,
        ann_ret,
        n_days,
        ann_vol,
        down_vol,
        max_dd,
        peak_date.strftime("%Y-%m-%d") if peak_date else "N/A",
        trough_date.strftime("%Y-%m-%d") if trough_date else "N/A",
        rec_date.strftime("%Y-%m-%d") if rec_date else "Not Recovered",
        acc,
        gl,
        calmar,
        sharpe,
        sortino
    ]

# Write to Excel
print("\nCalculating metrics and writing Excel...")
out_file = os.path.join(TOPIXIMP_DIR, "filter3_4way_comparison.xlsx")
wb = openpyxl.Workbook()
wb.remove(wb.active)

labels = [
    "Metric", "No. of Stocks", "Initial Capital", "Final Capital", "Total Return %",
    "Annualized Return %", "Days Simulated", "Annualized Volatility %", "Downside Volatility %",
    "Max Drawdown %", "Max Drawdown Start", "Max Drawdown Trough", "Max Drawdown Recovery",
    "% of positive return days", "Gain/Loss Ratio", "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio"
]

periods_to_write = ["Period 1", "Period 2", "Combined"]

for period_name in periods_to_write:
    ws = wb.create_sheet(period_name)
    
    for r, label in enumerate(labels, 1):
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)

    for c, strat in enumerate(strategies, 2):
        metrics = compute_metrics(strat, period_name)
        for r, val in enumerate(metrics, 1):
            cell = ws.cell(row=r, column=c, value=val)
            if r in [3, 4] and type(val) in [int, float]:
                cell.number_format = '#,##0.00'

wb.save(out_file)
print(f"Saved: {out_file}")
