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

ENTRY_DATE = pd.Timestamp("2024-04-01")
EXIT_DATE = pd.Timestamp("2026-04-01")

# Load Data
print("Loading data...")
universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
universe["Code"] = universe["Code"].str.strip()

prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
prices_window = prices[(prices["Date"] >= ENTRY_DATE) & (prices["Date"] <= EXIT_DATE)].sort_values("Date")
prices_window = prices_window.set_index("Date")

ROE_FILE = os.path.join(BASE_DIR, "imp", "03_roe_all_years.csv")
ROCE_FILE = os.path.join(BASE_DIR, "imp", "04_roce_all_years.csv")
roe_df = pd.read_csv(ROE_FILE, dtype={"Code": str}).set_index("Code")
roce_df = pd.read_csv(ROCE_FILE, dtype={"Code": str}).set_index("Code")

def get_bucket_codes(min_val, max_val):
    y1, y2, y3, y4 = 2021, 2022, 2023, 2024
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

def get_stock_metrics(code):
    metrics = {
        "Code": code,
        "Total Return %": np.nan,
        "ROE_2021": np.nan,
        "ROE_2022": np.nan,
        "ROE_2023": np.nan,
        "ROCE_2021": np.nan,
        "ROCE_2022": np.nan,
        "ROCE_2023": np.nan
    }
    
    # Fundamentals
    if code in roe_df.index:
        for y in [2021, 2022, 2023]:
            v = roe_df.loc[code, f"ROE_{y}"]
            metrics[f"ROE_{y}"] = float(v) if pd.notna(v) else np.nan
    if code in roce_df.index:
        for y in [2021, 2022, 2023]:
            v = roce_df.loc[code, f"ROCE_{y}"]
            metrics[f"ROCE_{y}"] = float(v) if pd.notna(v) else np.nan
            
    # Price Return (Full 2-Year)
    price_col = f"{code}_Close"
    if price_col in prices_window.columns:
        s = prices_window[price_col].dropna()
        if len(s) > 1:
            initial = s.iloc[0]
            final = s.iloc[-1]
            if initial > 0:
                metrics["Total Return %"] = (final / initial - 1) * 100
                
    return metrics

buckets = [
    ("Level > 4%", "L_gt_4", 0.04, None),
    ("Level > 8%", "L_gt_8", 0.08, None),
    ("Level > 12%", "L_gt_12", 0.12, None),
    ("Level > 20%", "L_gt_20", 0.20, None),
    ("Range 0% to 4%", "R_0_to_4", 0.0, 0.04),
    ("Range 0% to 8%", "R_0_to_8", 0.0, 0.08),
    ("Range 0% to 12%", "R_0_to_12", 0.0, 0.12),
    ("Range 0% to 16%", "R_0_to_16", 0.0, 0.16),
    ("Range 0% to 20%", "R_0_to_20", 0.0, 0.20),
    ("Range 4% to 8%", "R_4_to_8", 0.04, 0.08),
    ("Range 4% to 12%", "R_4_to_12", 0.04, 0.12),
    ("Range 8% to 12%", "R_8_to_12", 0.08, 0.12),
]

out_file = os.path.join(TOPIXIMP_DIR, "filter2_sweep_stock_details.xlsx")
wb = openpyxl.Workbook()
wb.remove(wb.active)

headers = ["Code", "Total Return %", "ROE_2021", "ROE_2022", "ROE_2023", "ROCE_2021", "ROCE_2022", "ROCE_2023"]

for name, short_name, min_v, max_v in buckets:
    print(f"Processing {name}...")
    passing, rejected = get_bucket_codes(min_v, max_v)
    
    # Create Pass Sheet
    ws_pass = wb.create_sheet(f"{name} (Pass)")
    ws_pass.append(headers)
    for code in passing:
        metrics = get_stock_metrics(code)
        ws_pass.append([metrics[h] for h in headers])
        
    # Create Reject Sheet
    ws_rej = wb.create_sheet(f"{name} (Reject)")
    ws_rej.append(headers)
    for code in rejected:
        metrics = get_stock_metrics(code)
        ws_rej.append([metrics[h] for h in headers])

print("\nFormatting sheets...")
for ws in wb.worksheets:
    for c in range(1, len(headers) + 1):
        ws.cell(row=1, column=c).font = Font(bold=True)
    
wb.save(out_file)
print(f"Saved stock details to: {out_file}")
