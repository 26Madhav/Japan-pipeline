import os
import sys
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font

# Config
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOPIX_DIR = os.path.join(BASE_DIR, "topix")
TOPIXIMP_DIR = os.path.join(BASE_DIR, "topiximp")

UNIVERSE_FILE = os.path.join(TOPIX_DIR, "00_topix_membership_yearwise.csv")
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_adjusted.csv")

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

ROE_FILE = os.path.join(BASE_DIR, "imp", "03_roe_all_years.csv")
ROCE_FILE = os.path.join(BASE_DIR, "imp", "04_roce_all_years.csv")
roe_df = pd.read_csv(ROE_FILE, dtype={"Code": str}).set_index("Code")
roce_df = pd.read_csv(ROCE_FILE, dtype={"Code": str}).set_index("Code")

def get_bucket_codes(min_val, max_val, y1, y2, y3, y4):
    mask = (universe[f"TOPIX_{y1}"] == 'Y') & \
           (universe[f"TOPIX_{y2}"] == 'Y') & \
           (universe[f"TOPIX_{y3}"] == 'Y') & \
           (universe[f"TOPIX_{y4}"] == 'Y')
    f1_pass = universe.loc[mask, "Code"].tolist()
    
    passing = []
    roe_cols = [f"ROE_{y1}", f"ROE_{y2}", f"ROE_{y3}"]
    roce_cols = [f"ROCE_{y1}", f"ROCE_{y2}", f"ROCE_{y3}"]
    
    for code in f1_pass:
        if code in roe_df.index and code in roce_df.index:
            r = pd.to_numeric(roe_df.loc[code, roe_cols], errors='coerce')
            rc = pd.to_numeric(roce_df.loc[code, roce_cols], errors='coerce')
            if r.isna().any() and rc.isna().any(): continue
            
            if max_val is None:
                if (r > min_val).all() or (rc > min_val).all():
                    passing.append(code)
            else:
                if ((r >= min_val) & (r <= max_val)).all() or ((rc >= min_val) & (rc <= max_val)).all():
                    passing.append(code)
                    
    rejected = list(set(f1_pass) - set(passing))
    return passing, rejected

def simulate_equal_weight(codes, entry_date, exit_date, capital):
    if not codes: return None, 0
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]
    
    if not close_cols: return None, 0
    
    entry_prices = window.iloc[0][close_cols]
    valid_mask = entry_prices.notna()
    valid_cols = [c for i, c in enumerate(close_cols) if valid_mask.iloc[i]]
    if not valid_cols: return None, 0
    
    entry_prices = entry_prices[valid_cols]
    shares = (capital / len(valid_cols)) / entry_prices
    portfolio_value = (window[valid_cols].ffill() * shares).sum(axis=1)
    portfolio_value.index = window["Date"]
    return portfolio_value, len(valid_cols)

def run_strategy(p1_codes, p2_codes):
    s1, n1 = simulate_equal_weight(p1_codes, ENTRY_1, MID, INITIAL_CAPITAL)
    if s1 is None: return None, "N/A"
    proceeds = float(s1.iloc[-1])
    s2, n2 = simulate_equal_weight(p2_codes, MID, EXIT_2, proceeds)
    if s2 is None: return None, "N/A"
    
    full = pd.concat([s1.iloc[:-1], s2])
    return full, f"{n1} -> {n2}"

def compute_metrics(v, n_stocks):
    if v is None or len(v) < 2:
        return [n_stocks] + [np.nan]*13
        
    v = v.dropna()
    daily_ret = v.pct_change().dropna()
    initial = v.iloc[0]
    final = v.iloc[-1]
    n_days = len(v) - 1
    
    tot_ret = (final / initial - 1) * 100
    ann_ret = ((final / initial) ** (TRADING_DAYS / n_days) - 1) * 100 if n_days > 0 else np.nan
    ann_vol = daily_ret.std() * np.sqrt(TRADING_DAYS) * 100
    
    neg_ret = daily_ret[daily_ret < 0]
    down_vol = neg_ret.std() * np.sqrt(TRADING_DAYS) * 100 if len(neg_ret) else np.nan
    
    cum_max = v.cummax()
    drawdown = (v - cum_max) / cum_max
    max_dd = drawdown.min() * 100
    
    acc = (daily_ret > 0).mean() * 100
    pos_avg = daily_ret[daily_ret > 0].mean()
    neg_avg = daily_ret[daily_ret < 0].mean()
    gl = (pos_avg / abs(neg_avg)) if neg_avg else np.nan
    
    calmar = ann_ret / abs(max_dd) if max_dd else np.nan
    sharpe = ann_ret / ann_vol if ann_vol else np.nan
    sortino = ann_ret / down_vol if down_vol else np.nan
    
    return [
        n_stocks, initial, final, tot_ret, ann_ret, n_days, ann_vol, down_vol,
        max_dd, acc, gl, calmar, sharpe, sortino
    ]

buckets = [
    ("Level > 4%", 0.04, None),
    ("Level > 8%", 0.08, None),
    ("Level > 12%", 0.12, None),
    ("Level > 20%", 0.20, None),
    ("Range 0% to 4%", 0.0, 0.04),
    ("Range 0% to 8%", 0.0, 0.08),
    ("Range 0% to 12%", 0.0, 0.12),
    ("Range 0% to 16%", 0.0, 0.16),
    ("Range 0% to 20%", 0.0, 0.20),
    ("Range 4% to 8%", 0.04, 0.08),
    ("Range 4% to 12%", 0.04, 0.12),
    ("Range 8% to 12%", 0.08, 0.12),
]

results = []
for name, min_v, max_v in buckets:
    print(f"Simulating {name}...")
    p1_pass, p1_rej = get_bucket_codes(min_v, max_v, 2021, 2022, 2023, 2024)
    p2_pass, p2_rej = get_bucket_codes(min_v, max_v, 2022, 2023, 2024, 2025)
    
    full_pass, n_pass = run_strategy(p1_pass, p2_pass)
    results.append([f"{name} (Pass)"] + compute_metrics(full_pass, n_pass))
    
    full_rej, n_rej = run_strategy(p1_rej, p2_rej)
    results.append([f"{name} (Reject)"] + compute_metrics(full_rej, n_rej))

out_file = os.path.join(TOPIXIMP_DIR, "filter2_sweep_results.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Full Period (2024-2026)"

labels = [
    "Name", "No. of Stocks", "Initial Capital", "Final Capital", "Total Return %",
    "Annualized Return %", "Days Simulated", "Annualized Volatility %", "Downside Volatility %",
    "Max Drawdown %", "% of positive return days", "Gain/Loss Ratio", "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio"
]
ws.append(labels)
for r in results:
    ws.append(r)

for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=r, column=c)
        if r == 1:
            cell.font = Font(bold=True)
        elif c > 2:
            cell.number_format = '0.00'

wb.save(out_file)
print(f"Saved: {out_file}")
