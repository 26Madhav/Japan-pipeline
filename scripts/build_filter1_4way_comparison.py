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

def get_f1_codes(y1, y2, y3, y4):
    # Filter 1 Pass: Present in TOPIX for past 3 years (i.e. y1, y2, y3) AND present in y4
    mask = (universe[f"TOPIX_{y1}"] == 'Y') & \
           (universe[f"TOPIX_{y2}"] == 'Y') & \
           (universe[f"TOPIX_{y3}"] == 'Y') & \
           (universe[f"TOPIX_{y4}"] == 'Y')
    return universe.loc[mask, "Code"].tolist()

def get_p4_codes(y4):
    mask = (universe[f"TOPIX_{y4}"] == 'Y')
    return universe.loc[mask, "Code"].tolist()

p2_p1_codes = get_f1_codes(2021, 2022, 2023, 2024)
p4_p1_codes = get_p4_codes(2024)
p3_p1_codes = list(set(p4_p1_codes) - set(p2_p1_codes))

p2_p2_codes = get_f1_codes(2022, 2023, 2024, 2025)
p4_p2_codes = get_p4_codes(2025)
p3_p2_codes = list(set(p4_p2_codes) - set(p2_p2_codes))

# Simulation Functions
def simulate_equal_weight(codes, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]
    
    if not close_cols: raise ValueError("No usable price data")
    
    entry_prices = window.iloc[0][close_cols]
    shares = (capital / len(close_cols)) / entry_prices
    portfolio_value = (window[close_cols].ffill() * shares).sum(axis=1)
    portfolio_value.index = window["Date"]
    return portfolio_value

def simulate_actual_topix(entry, exit_date, capital):
    df = pd.read_csv(INDEX_FILE, parse_dates=["Date"])
    df = df[(df["Date"] >= entry) & (df["Date"] <= exit_date)].sort_values("Date")
    entry_price = df.iloc[0]["Close"]
    units = capital / entry_price
    val = df["Close"] * units
    val.index = df["Date"]
    return val

print("Simulating Actual TOPIX Index...")
topix_s1 = simulate_actual_topix(ENTRY_1, MID, INITIAL_CAPITAL)
topix_s2 = simulate_actual_topix(MID, EXIT_2, float(topix_s1.iloc[-1]))
topix_full = pd.concat([topix_s1.iloc[:-1], topix_s2])

def simulate_strategy(codes_p1, codes_p2, name):
    print(f"Simulating {name}...")
    s1 = simulate_equal_weight(codes_p1, ENTRY_1, MID, INITIAL_CAPITAL)
    s2 = simulate_equal_weight(codes_p2, MID, EXIT_2, s1.iloc[-1])
    full = pd.concat([s1.iloc[:-1], s2])
    return s1, s2, full, len(codes_p1), len(codes_p2)

s_p2 = simulate_strategy(p2_p1_codes, p2_p2_codes, "Filter 1 Pass (3-Year Member)")
s_p3 = simulate_strategy(p3_p1_codes, p3_p2_codes, "Rejected by Filter 1")
s_p4 = simulate_strategy(p4_p1_codes, p4_p2_codes, "All TOPIX (Equal Weight)")

strategies = [
    (topix_s1, topix_s2, topix_full, "N/A", "N/A"),
    s_p2,
    s_p3,
    s_p4
]

def compute_metrics(strat_tuple, period_name):
    if period_name == "Period 1":
        v = strat_tuple[0]
        n_stocks = strat_tuple[3]
    elif period_name == "Period 2":
        v = strat_tuple[1]
        n_stocks = strat_tuple[4]
    else:
        v = strat_tuple[2]
        if strat_tuple[3] != "N/A":
            n_stocks = f"{strat_tuple[3]} -> {strat_tuple[4]}"
        else:
            n_stocks = "N/A"
            
    v = v.dropna()
    initial = v.iloc[0]
    final = v.iloc[-1]
    
    ret = v.pct_change().dropna()
    n_days = len(v) - 1
    
    tot_ret = (final / initial - 1) * 100
    ann_ret = ((final / initial) ** (TRADING_DAYS / n_days) - 1) * 100 if n_days > 0 else np.nan
    ann_vol = ret.std() * np.sqrt(TRADING_DAYS) * 100
    
    neg_ret = ret[ret < 0]
    down_vol = neg_ret.std() * np.sqrt(TRADING_DAYS) * 100 if len(neg_ret) else np.nan
    
    cum_max = v.cummax()
    drawdown = (v - cum_max) / cum_max
    max_dd = drawdown.min() * 100
    
    trough_date = drawdown.idxmin() if len(drawdown) else None
    if trough_date:
        peak_date = v.loc[:trough_date].idxmax()
        recovery = v.loc[trough_date:]
        recovery = recovery[recovery >= v.loc[peak_date]]
        rec_date = recovery.index[0] if len(recovery) else None
    else:
        peak_date = None
        rec_date = None
        
    pos_days = (ret > 0).sum() / len(ret) * 100 if len(ret) else 0
    avg_gain = ret[ret > 0].mean() if len(ret[ret > 0]) else 0
    avg_loss = abs(ret[ret < 0].mean()) if len(ret[ret < 0]) else 1
    gl = avg_gain / avg_loss if avg_loss != 0 else np.nan
    
    calmar = ann_ret / abs(max_dd) if max_dd != 0 else np.nan
    sharpe = ann_ret / ann_vol if ann_vol != 0 else np.nan
    sortino = ann_ret / down_vol if down_vol != 0 else np.nan
    
    return [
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
        pos_days,
        gl,
        calmar,
        sharpe,
        sortino
    ]

# Write to Excel
print("\nCalculating metrics and writing Excel...")
out_file = os.path.join(TOPIXIMP_DIR, "Filter1_4way_matrix.xlsx")
wb = openpyxl.Workbook()
wb.remove(wb.active) # Remove default sheet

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
        if label in ["No. of Stocks", "Total Return %", "Annualized Return %"]:
            ws.cell(row=r, column=1).font = Font(bold=True, color="FF0000")

    ws.cell(row=1, column=2, value="Actual TOPIX Index")
    ws.cell(row=1, column=3, value="Filter 1 Pass (3-Year Member) (Equal Weight)")
    ws.cell(row=1, column=4, value="Rejected by Filter 1 (Equal Weight)")
    ws.cell(row=1, column=5, value="All TOPIX (Equal Weight)")

    for c, strat in enumerate(strategies, 2):
        metrics = compute_metrics(strat, period_name)
        for r, val in enumerate(metrics, 2):
            cell = ws.cell(row=r, column=c, value=val)
            if r in [3, 12, 13, 14]:
                pass
            elif r in [4, 5]:
                cell.number_format = '#,##0.00'
            elif r == 8:
                cell.number_format = '0'
            else:
                cell.number_format = '0.00'

    for col in range(1, 6):
        ws.column_dimensions[get_column_letter(col)].width = 25

wb.save(out_file)
print(f"Saved: {out_file} with multiple sheets.")
