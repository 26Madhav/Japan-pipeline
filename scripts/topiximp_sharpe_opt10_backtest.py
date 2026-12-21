"""
TOPIXIMP - Sharpe-Optimized 10-Stock Selection & 3-Portfolio Compounding Backtest

Methodology:
1. Trailing Lookback Window:
   - Trailing 252 trading days strictly BEFORE the entry date (2024-04-01 and 2025-04-01).
2. Stage 1 - Max Sharpe Ratio Optimization:
   - Annualized mean returns and covariance matrix over lookback window.
   - Minimize negative Sharpe ratio using scipy.optimize.minimize (SLSQP).
3. Stage 2 - Greedy Correlation Diversification Filtering:
   - Rank stocks by Stage-1 optimized weight.
   - Greedily pick up to 10 stocks such that pairwise correlation < CORRELATION_THRESHOLD (0.70 default).
   - Relax threshold by 0.05 if fewer than 10 pass.
4. Export Auditable CSVs for both entry dates (weights, correlation matrix, selected stocks).
5. Run 2-Period Compounding Backtest comparing:
   - Optimized 10 Portfolio
   - All Filter-4 Stocks Portfolio (33 stocks)
   - TOPIX Benchmark Portfolio
6. Output Excel report: topiximp/backtest_optimized10_vs_all33_vs_topix_compounded_report.xlsx
"""

import sys
import csv
import math
from pathlib import Path
from datetime import datetime, date
import numpy as np
import pandas as pd
from scipy.optimize import minimize

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

# Configuration Parameters (Top-level named constants)
LOOKBACK_TRADING_DAYS = 252
CORRELATION_THRESHOLD = 0.70
RISK_FREE_RATE = 0.0
TARGET_STOCK_COUNT = 10

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"

MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"
STOCK_PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"
F4_2024_FILE = TOPIXIMP_DIR / "04_filter4_passing_stocks_2024.csv"
F4_2025_FILE = TOPIXIMP_DIR / "04_filter4_passing_stocks_2025.csv"

ENTRY_2024 = date(2024, 4, 1)
ENTRY_2025 = date(2025, 4, 1)
EXIT_2026 = date(2026, 4, 1)

INITIAL_CAPITAL = 100000.0

FONT_NAME = "Arial"
BLUE = Font(name=FONT_NAME, color="0000FF")
BLACK = Font(name=FONT_NAME, color="000000")
BOLD_HEADER = Font(name=FONT_NAME, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
LABEL_FONT = Font(name=FONT_NAME, bold=True)


def col_letter(idx):
    return get_column_letter(idx)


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


def load_filter4_stocks(path):
    if not path.exists():
        return []
    results = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            results.append({
                "Code": row["Code"].strip(),
                "CompanyName": row.get("CompanyName", "").strip(),
            })
    return results


def load_topix_membership(year):
    if not MEMBERSHIP_FILE.exists():
        return []
    col = f"TOPIX_{year}"
    codes = []
    with open(MEMBERSHIP_FILE, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if row.get(col, "").strip() == "Y":
                codes.append(row["Code"].strip())
    return codes


def load_all_prices():
    """Loads wide price CSV into pandas DataFrame with DatetimeIndex and Code columns."""
    if not STOCK_PRICES_FILE.exists():
        raise FileNotFoundError(f"Missing price file: {STOCK_PRICES_FILE}")

    df = pd.read_csv(STOCK_PRICES_FILE, encoding="utf-8-sig")
    df["Date"] = pd.to_datetime(df["Date"])
    df.set_index("Date", inplace=True)
    df.sort_index(inplace=True)

    # Convert column names from "{Code}_Close" to "{Code}"
    price_cols = [c for c in df.columns if c.endswith("_Close")]
    rename_dict = {c: c.replace("_Close", "") for c in price_cols}
    df_prices = df[price_cols].rename(columns=rename_dict)
    return df_prices


def run_portfolio_optimization_and_selection(f4_stocks, df_prices, entry_date, year_label):
    print(f"\n=======================================================")
    print(f"  Portfolio Optimization & Selection for {year_label} (Entry: {entry_date})")
    print(f"=======================================================")

    # 1. Get trailing lookback price dates strictly before entry_date
    entry_dt = pd.Timestamp(entry_date)
    hist_prices = df_prices[df_prices.index < entry_dt]

    if len(hist_prices) < LOOKBACK_TRADING_DAYS:
        raise ValueError(f"Insufficient historical dates before {entry_date}: {len(hist_prices)} < {LOOKBACK_TRADING_DAYS}")

    lookback_df = hist_prices.tail(LOOKBACK_TRADING_DAYS)
    actual_start_dt = lookback_df.index[0].date()
    actual_end_dt = lookback_df.index[-1].date()
    print(f"Lookback window ({LOOKBACK_TRADING_DAYS} trading days): {actual_start_dt} to {actual_end_dt}")

    # Check data completeness for universe stocks
    universe_codes = [s["Code"] for s in f4_stocks]
    code_to_name = {s["Code"]: s["CompanyName"] for s in f4_stocks}

    valid_codes = []
    excluded_stocks = []

    for code in universe_codes:
        if code not in lookback_df.columns:
            excluded_stocks.append((code, code_to_name[code], "Price column missing"))
            continue
        series = lookback_df[code].dropna()
        if len(series) < LOOKBACK_TRADING_DAYS:
            excluded_stocks.append((code, code_to_name[code], f"Only {len(series)}/{LOOKBACK_TRADING_DAYS} prices available"))
        else:
            valid_codes.append(code)

    for code, name, reason in excluded_stocks:
        print(f"  [EXCLUDED] Stock {code} ({name}): {reason}")

    print(f"Valid stocks for optimization: {len(valid_codes)} / {len(universe_codes)}")

    sub_prices = lookback_df[valid_codes]
    # Compute daily returns
    daily_returns = sub_prices.pct_change().dropna()
    N = len(valid_codes)

    # Annualized mean returns vector and covariance matrix
    mean_daily_ret = daily_returns.mean().values
    cov_daily = daily_returns.cov().values

    mu = mean_daily_ret * 252.0
    sigma = cov_daily * 252.0

    # 2. Stage 1 - Max Sharpe Ratio Optimization
    def negative_sharpe(w, mean_ret, cov_matrix, rf=RISK_FREE_RATE):
        p_ret = np.dot(w, mean_ret)
        p_var = np.dot(w.T, np.dot(cov_matrix, w))
        p_vol = np.sqrt(max(p_var, 1e-12))
        return -(p_ret - rf) / p_vol

    w0 = np.full(N, 1.0 / N)
    bounds = [(0.0, 1.0) for _ in range(N)]
    constraints = [{'type': 'eq', 'fun': lambda w: np.sum(w) - 1.0}]

    res = minimize(
        negative_sharpe,
        w0,
        args=(mu, sigma, RISK_FREE_RATE),
        method='SLSQP',
        bounds=bounds,
        constraints=constraints,
        options={'maxiter': 1000, 'ftol': 1e-9}
    )

    if not res.success:
        print(f"  [WARNING] Optimization warning: {res.message}")

    opt_weights = res.x
    # Normalize small numerical inaccuracies
    opt_weights = np.clip(opt_weights, 0, 1)
    opt_weights /= np.sum(opt_weights)

    # 3. Stage 2 - Correlation-based Diversification Filtering
    corr_df = daily_returns.corr()

    # Rank valid stocks by optimized weight descending
    ranked_indices = np.argsort(-opt_weights)
    ranked_codes = [valid_codes[i] for i in ranked_indices]
    ranked_weights = [opt_weights[i] for i in ranked_indices]

    current_threshold = CORRELATION_THRESHOLD
    selected_codes = []
    selection_log = {}

    while len(selected_codes) < TARGET_STOCK_COUNT:
        selected_codes = []
        selection_log = {}

        for code, weight in zip(ranked_codes, ranked_weights):
            if len(selected_codes) >= TARGET_STOCK_COUNT:
                selection_log[code] = ("Skipped", f"Target size {TARGET_STOCK_COUNT} already reached")
                continue

            if not selected_codes:
                selected_codes.append(code)
                selection_log[code] = ("Selected", f"Top weight ({weight:.4f})")
            else:
                # Check correlation with already selected stocks
                corrs = [corr_df.loc[code, sel] for sel in selected_codes]
                max_c = max(corrs)
                if max_c < current_threshold:
                    selected_codes.append(code)
                    selection_log[code] = ("Selected", f"Max pairwise corr {max_c:.3f} < {current_threshold:.2f}")
                else:
                    high_corr_sel = selected_codes[np.argmax(corrs)]
                    selection_log[code] = ("Skipped", f"Corr {max_c:.3f} >= {current_threshold:.2f} with {high_corr_sel}")

        if len(selected_codes) < TARGET_STOCK_COUNT:
            new_threshold = round(current_threshold + 0.05, 2)
            print(f"  [LOG] Only {len(selected_codes)} stocks passed threshold {current_threshold:.2f}. Relaxing threshold to {new_threshold:.2f}")
            current_threshold = new_threshold

    print(f"Selected {len(selected_codes)} stocks with final correlation threshold = {current_threshold:.2f}")

    # 4. Save Audit Files
    # a) Full Ranked Weights CSV
    weights_csv = TOPIXIMP_DIR / f"05_opt10_weights_{year_label}.csv"
    with open(weights_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Rank", "Code", "CompanyName", "Stage1_OptimizedWeight", "SelectionStatus", "Reason"])
        for rank, (code, weight) in enumerate(zip(ranked_codes, ranked_weights), start=1):
            status, reason = selection_log[code]
            writer.writerow([rank, code, code_to_name[code], f"{weight:.6f}", status, reason])
        for code, name, reason in excluded_stocks:
            writer.writerow(["-", code, name, "0.000000", "Excluded", reason])
    print(f"Saved weights audit: {weights_csv.name}")

    # b) 33x33 Correlation Matrix CSV
    corr_csv = TOPIXIMP_DIR / f"05_opt10_corr_matrix_{year_label}.csv"
    corr_df.to_csv(corr_csv, encoding="utf-8-sig")
    print(f"Saved correlation matrix audit: {corr_csv.name}")

    # c) Selected 10 Stocks CSV
    sel_csv = TOPIXIMP_DIR / f"05_opt10_selected_{year_label}.csv"
    sel_corr = corr_df.loc[selected_codes, selected_codes]
    with open(sel_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "Stage1_Weight", "Equal_Weight"] + selected_codes)
        for code in selected_codes:
            w_opt = opt_weights[valid_codes.index(code)]
            row = [code, code_to_name[code], f"{w_opt:.6f}", "0.100000"]
            for col in selected_codes:
                row.append(f"{sel_corr.loc[code, col]:.4f}")
            writer.writerow(row)
    print(f"Saved selected 10 audit: {sel_csv.name}")

    return selected_codes


def build_period_simulation(stock_codes, df_prices, entry_date, exit_date, start_capital):
    entry_dt = pd.Timestamp(entry_date)
    exit_dt = pd.Timestamp(exit_date)

    period_df = df_prices[(df_prices.index >= entry_dt) & (df_prices.index <= exit_dt)]

    valid_codes = [c for c in stock_codes if c in period_df.columns and not pd.isna(period_df.loc[entry_dt, c])]
    if not valid_codes:
        raise ValueError(f"No valid price data on {entry_date} for codes: {stock_codes}")

    per_stock_cap = start_capital / len(valid_codes)
    entry_prices = period_df.loc[entry_dt, valid_codes]
    shares = {c: per_stock_cap / entry_prices[c] for c in valid_codes}

    val_series = {}
    for d, row in period_df.iterrows():
        total_val = 0.0
        for c in valid_codes:
            p = row[c]
            if pd.isna(p):
                # Backfill with previous known price if missing on single day
                p = period_df.loc[:d, c].dropna().iloc[-1]
            total_val += shares[c] * p
        val_series[d.date()] = total_val

    return val_series, len(valid_codes)


def compute_drawdown_dates(val_series, dates_window):
    if not dates_window or len(dates_window) < 2:
        return {"start": None, "trough": None, "recovery": None}

    vals = [val_series[d] for d in dates_window]
    peak = vals[0]
    peak_date = dates_window[0]

    max_dd = 0.0
    best_peak_date = dates_window[0]
    best_trough_date = dates_window[0]
    best_trough_idx = 0

    for i, (d, v) in enumerate(zip(dates_window, vals)):
        if v > peak:
            peak = v
            peak_date = d
        dd = (peak - v) / peak
        if dd > max_dd:
            max_dd = dd
            best_peak_date = peak_date
            best_trough_date = d
            best_trough_idx = i

    if max_dd == 0.0:
        return {"start": None, "trough": None, "recovery": None}

    peak_val_at_start = val_series[best_peak_date]
    recovery_date = None
    for d in dates_window[best_trough_idx + 1:]:
        if val_series[d] >= peak_val_at_start:
            recovery_date = d
            break

    return {"start": best_peak_date, "trough": best_trough_date, "recovery": recovery_date}


def main():
    print("Loading Filter-4 stocks and price matrix ...")
    f4_2024 = load_filter4_stocks(F4_2024_FILE)
    if not f4_2024:
        f4_2024 = load_filter4_stocks(TOPIXIMP_DIR / "04_filter4_passing_stocks.csv")
    f4_2025 = load_filter4_stocks(F4_2025_FILE)

    topix_codes_2024 = load_topix_membership(2024)
    topix_codes_2025 = load_topix_membership(2025)

    df_prices = load_all_prices()

    # Stage 1 + Stage 2 Selection for 2024 and 2025
    opt10_codes_2024 = run_portfolio_optimization_and_selection(f4_2024, df_prices, ENTRY_2024, "2024")
    opt10_codes_2025 = run_portfolio_optimization_and_selection(f4_2025, df_prices, ENTRY_2025, "2025")

    f4_codes_2024 = [s["Code"] for s in f4_2024]
    f4_codes_2025 = [s["Code"] for s in f4_2025]

    print("\n-------------------------------------------------------")
    print("Running Two-Period Compounding Backtest Simulation ...")
    print("-------------------------------------------------------")

    # Period 1 Simulation (2024-04-01 -> 2025-04-01)
    opt10_p1, n_opt10_p1 = build_period_simulation(opt10_codes_2024, df_prices, ENTRY_2024, ENTRY_2025, INITIAL_CAPITAL)
    f4_p1, n_f4_p1 = build_period_simulation(f4_codes_2024, df_prices, ENTRY_2024, ENTRY_2025, INITIAL_CAPITAL)
    topix_p1, n_topix_p1 = build_period_simulation(topix_codes_2024, df_prices, ENTRY_2024, ENTRY_2025, INITIAL_CAPITAL)

    p1_dates = sorted(opt10_p1.keys())
    opt10_cap_p2 = opt10_p1[p1_dates[-1]]
    f4_cap_p2 = f4_p1[p1_dates[-1]]
    topix_cap_p2 = topix_p1[p1_dates[-1]]

    print(f"Period 1 ({p1_dates[0]} to {p1_dates[-1]}): {len(p1_dates)} dates.")
    print(f"  Optimized 10 Portfolio (N={n_opt10_p1}): {INITIAL_CAPITAL:,.2f} -> {opt10_cap_p2:,.2f} ({(opt10_cap_p2/INITIAL_CAPITAL-1)*100:.2f}%)")
    print(f"  All Filter-4 Portfolio (N={n_f4_p1}): {INITIAL_CAPITAL:,.2f} -> {f4_cap_p2:,.2f} ({(f4_cap_p2/INITIAL_CAPITAL-1)*100:.2f}%)")
    print(f"  TOPIX Benchmark Portfolio (N={n_topix_p1}): {INITIAL_CAPITAL:,.2f} -> {topix_cap_p2:,.2f} ({(topix_cap_p2/INITIAL_CAPITAL-1)*100:.2f}%)")

    # Period 2 Simulation (2025-04-01 -> 2026-04-01)
    opt10_p2, n_opt10_p2 = build_period_simulation(opt10_codes_2025, df_prices, ENTRY_2025, EXIT_2026, opt10_cap_p2)
    f4_p2, n_f4_p2 = build_period_simulation(f4_codes_2025, df_prices, ENTRY_2025, EXIT_2026, f4_cap_p2)
    topix_p2, n_topix_p2 = build_period_simulation(topix_codes_2025, df_prices, ENTRY_2025, EXIT_2026, topix_cap_p2)

    p2_dates = sorted(opt10_p2.keys())
    print(f"\nPeriod 2 ({p2_dates[0]} to {p2_dates[-1]}): {len(p2_dates)} dates.")
    print(f"  Optimized 10 Portfolio (N={n_opt10_p2}): {opt10_cap_p2:,.2f} -> {opt10_p2[p2_dates[-1]]:,.2f} ({(opt10_p2[p2_dates[-1]]/opt10_cap_p2-1)*100:.2f}%)")
    print(f"  All Filter-4 Portfolio (N={n_f4_p2}): {f4_cap_p2:,.2f} -> {f4_p2[p2_dates[-1]]:,.2f} ({(f4_p2[p2_dates[-1]]/f4_cap_p2-1)*100:.2f}%)")
    print(f"  TOPIX Benchmark Portfolio (N={n_topix_p2}): {topix_cap_p2:,.2f} -> {topix_p2[p2_dates[-1]]:,.2f} ({(topix_p2[p2_dates[-1]]/topix_cap_p2-1)*100:.2f}%)")

    # Full Period Continuous Series
    full_dates = p1_dates + [d for d in p2_dates if d > ENTRY_2025]

    opt10_full, f4_full, topix_full = {}, {}, {}
    for d in full_dates:
        if d <= ENTRY_2025:
            opt10_full[d] = opt10_p1[d]
            f4_full[d] = f4_p1[d]
            topix_full[d] = topix_p1[d]
        else:
            opt10_full[d] = opt10_p2[d]
            f4_full[d] = f4_p2[d]
            topix_full[d] = topix_p2[d]

    print(f"\nFull Compounded Period ({full_dates[0]} to {full_dates[-1]}): {len(full_dates)} dates.")
    print(f"  Optimized 10 Portfolio: {INITIAL_CAPITAL:,.2f} -> {opt10_full[full_dates[-1]]:,.2f} ({(opt10_full[full_dates[-1]]/INITIAL_CAPITAL-1)*100:.2f}%)")
    print(f"  All Filter-4 Portfolio: {INITIAL_CAPITAL:,.2f} -> {f4_full[full_dates[-1]]:,.2f} ({(f4_full[full_dates[-1]]/INITIAL_CAPITAL-1)*100:.2f}%)")
    print(f"  TOPIX Benchmark:        {INITIAL_CAPITAL:,.2f} -> {topix_full[full_dates[-1]]:,.2f} ({(topix_full[full_dates[-1]]/INITIAL_CAPITAL-1)*100:.2f}%)")

    # Build Excel Report
    print("\nCreating Excel Workbook with 3 Side-by-Side Strategy Comparisons ...")
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    # SHEET 1: Daily Values
    ws_dv = wb.create_sheet("Daily Values")
    headers = [
        "Date", "Opt10 Value", "Phase",
        "Opt10 Daily Return", "Opt10 Running Peak", "Opt10 Drawdown %",
        "Filter4 Value", "Filter4 Daily Return", "Filter4 Running Peak", "Filter4 Drawdown %",
        "TOPIX Value", "TOPIX Daily Return", "TOPIX Running Peak", "TOPIX Drawdown %"
    ]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws_dv.cell(row=1, column=c_idx, value=h)
        cell.font = BOLD_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    date_to_row = {}
    for i, d in enumerate(full_dates):
        row = i + 2
        date_to_row[d] = row
        phase_str = "Period 1 (2024-2025)" if d <= ENTRY_2025 else "Period 2 (2025-2026)"

        # Date
        ws_dv.cell(row=row, column=1, value=d).font = BLUE
        ws_dv.cell(row=row, column=1).number_format = "yyyy-mm-dd"

        # Opt10 (Cols 2-6)
        ws_dv.cell(row=row, column=2, value=round(opt10_full[d], 4)).font = BLUE
        ws_dv.cell(row=row, column=2).number_format = "#,##0.00"
        ws_dv.cell(row=row, column=3, value=phase_str).font = BLUE

        if row == 2:
            ws_dv.cell(row=row, column=4, value="").font = BLACK
            ws_dv.cell(row=row, column=5, value=f"=B{row}").font = BLACK
        else:
            ws_dv.cell(row=row, column=4, value=f"=B{row}/B{row-1}-1").font = BLACK
            ws_dv.cell(row=row, column=5, value=f"=MAX(E{row-1},B{row})").font = BLACK
        ws_dv.cell(row=row, column=4).number_format = "0.00%"
        ws_dv.cell(row=row, column=6, value=f"=B{row}/E{row}-1").font = BLACK
        ws_dv.cell(row=row, column=6).number_format = "0.00%"

        # Filter4 (Cols 7-10)
        ws_dv.cell(row=row, column=7, value=round(f4_full[d], 4)).font = BLUE
        ws_dv.cell(row=row, column=7).number_format = "#,##0.00"

        if row == 2:
            ws_dv.cell(row=row, column=8, value="").font = BLACK
            ws_dv.cell(row=row, column=9, value=f"=G{row}").font = BLACK
        else:
            ws_dv.cell(row=row, column=8, value=f"=G{row}/G{row-1}-1").font = BLACK
            ws_dv.cell(row=row, column=9, value=f"=MAX(I{row-1},G{row})").font = BLACK
        ws_dv.cell(row=row, column=8).number_format = "0.00%"
        ws_dv.cell(row=row, column=10, value=f"=G{row}/I{row}-1").font = BLACK
        ws_dv.cell(row=row, column=10).number_format = "0.00%"

        # TOPIX (Cols 11-14)
        ws_dv.cell(row=row, column=11, value=round(topix_full[d], 4)).font = BLUE
        ws_dv.cell(row=row, column=11).number_format = "#,##0.00"

        if row == 2:
            ws_dv.cell(row=row, column=12, value="").font = BLACK
            ws_dv.cell(row=row, column=13, value=f"=K{row}").font = BLACK
        else:
            ws_dv.cell(row=row, column=12, value=f"=K{row}/K{row-1}-1").font = BLACK
            ws_dv.cell(row=row, column=13, value=f"=MAX(M{row-1},K{row})").font = BLACK
        ws_dv.cell(row=row, column=12).number_format = "0.00%"
        ws_dv.cell(row=row, column=14, value=f"=K{row}/M{row}-1").font = BLACK
        ws_dv.cell(row=row, column=14).number_format = "0.00%"

    for c in range(1, 15):
        ws_dv.column_dimensions[col_letter(c)].width = 20

    # SHEET 2: Summary (9 Comparison Columns)
    ws_summary = wb.create_sheet("Summary")

    cols_config = [
        # Period 1
        {"col": 2, "name": "Period 1: Optimized 10", "portfolio": "Opt10", "p1": True, "full": False, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": p1_dates},
        {"col": 3, "name": "Period 1: All Filter-4", "portfolio": "Filter4", "p1": True, "full": False, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": p1_dates},
        {"col": 4, "name": "Period 1: TOPIX Benchmark", "portfolio": "TOPIX", "p1": True, "full": False, "val_col": "K", "ret_col": "L", "dd_col": "N", "dates": p1_dates},
        # Period 2
        {"col": 5, "name": "Period 2: Optimized 10", "portfolio": "Opt10", "p1": False, "full": False, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": p2_dates},
        {"col": 6, "name": "Period 2: All Filter-4", "portfolio": "Filter4", "p1": False, "full": False, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": p2_dates},
        {"col": 7, "name": "Period 2: TOPIX Benchmark", "portfolio": "TOPIX", "p1": False, "full": False, "val_col": "K", "ret_col": "L", "dd_col": "N", "dates": p2_dates},
        # Full Period
        {"col": 8, "name": "Full Period: Optimized 10", "portfolio": "Opt10", "p1": False, "full": True, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": full_dates},
        {"col": 9, "name": "Full Period: All Filter-4", "portfolio": "Filter4", "p1": False, "full": True, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": full_dates},
        {"col": 10, "name": "Full Period: TOPIX Benchmark", "portfolio": "TOPIX", "p1": False, "full": True, "val_col": "K", "ret_col": "L", "dd_col": "N", "dates": full_dates},
    ]

    metrics_labels = [
        "Start Date",
        "End Date",
        "Initial Capital",
        "Final Capital",
        "Total Returns",
        "Days Simulated",
        "Annualized Returns",
        "Annualized Volatility",
        "Downside Volatility",
        "Max Drawdown",
        "Max Drawdown Start",
        "Max Drawdown Trough",
        "Max Drawdown Recovery",
        "Max Drawdown Period (days)",
        "Accuracy",
        "Gain/Loss Ratio",
        "Calmar Ratio",
        "Sharpe Ratio",
        "Sortino Ratio",
    ]

    ws_summary.cell(row=1, column=1, value="Metric / Strategy").font = BOLD_HEADER
    ws_summary.cell(row=1, column=1).fill = HEADER_FILL
    for cfg in cols_config:
        cell = ws_summary.cell(row=1, column=cfg["col"], value=cfg["name"])
        cell.font = BOLD_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    label_to_row = {}
    for idx, lbl in enumerate(metrics_labels, start=2):
        cell = ws_summary.cell(row=idx, column=1, value=lbl)
        cell.font = LABEL_FONT
        label_to_row[lbl] = idx

    # Pre-compute drawdown dates for Python comment writing
    dd_infos = {}
    for cfg in cols_config:
        if cfg["portfolio"] == "Opt10":
            s_dict = opt10_full
        elif cfg["portfolio"] == "Filter4":
            s_dict = f4_full
        else:
            s_dict = topix_full
        dd_infos[cfg["col"]] = compute_drawdown_dates(s_dict, cfg["dates"])

    dv_sheet = "'Daily Values'"

    for cfg in cols_config:
        col = cfg["col"]
        col_let = col_letter(col)
        start_r = date_to_row[cfg["dates"][0]]
        end_r = date_to_row[cfg["dates"][-1]]
        v_col = cfg["val_col"]
        r_col = cfg["ret_col"]
        d_col = cfg["dd_col"]

        # 1. Start Date
        r = label_to_row["Start Date"]
        ws_summary.cell(row=r, column=col, value=f"={dv_sheet}!A{start_r}").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "yyyy-mm-dd"

        # 2. End Date
        r = label_to_row["End Date"]
        ws_summary.cell(row=r, column=col, value=f"={dv_sheet}!A{end_r}").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "yyyy-mm-dd"

        # 3. Initial Capital
        r = label_to_row["Initial Capital"]
        if cfg["p1"] or cfg["full"]:
            ws_summary.cell(row=r, column=col, value=INITIAL_CAPITAL).font = BLUE
        else:
            # Period 2: Link directly to Period 1 Final Capital cell in the matching portfolio column!
            # Period 1 matching column is col - 3 (Opt10: 5 -> 2, Filter4: 6 -> 3, TOPIX: 7 -> 4)
            prev_col_let = col_letter(col - 3)
            fc_row = label_to_row["Final Capital"]
            ws_summary.cell(row=r, column=col, value=f"={prev_col_let}{fc_row}").font = BLACK
            ws_summary.cell(row=r, column=col).comment = Comment(
                "This is Period 1's Final Capital cell, referenced directly — the Period 2 position "
                "is seeded with the actual Period 1 liquidation value, not a fresh capital injection.",
                "Backtest script"
            )
        ws_summary.cell(row=r, column=col).number_format = "#,##0.00"
        ic_cell_ref = f"{col_let}{r}"

        # 4. Final Capital
        r = label_to_row["Final Capital"]
        ws_summary.cell(row=r, column=col, value=f"={dv_sheet}!{v_col}{end_r}").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "#,##0.00"
        fc_cell_ref = f"{col_let}{r}"

        # 5. Total Returns
        r = label_to_row["Total Returns"]
        ws_summary.cell(row=r, column=col, value=f"={fc_cell_ref}/{ic_cell_ref}-1").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"

        # 6. Days Simulated
        r = label_to_row["Days Simulated"]
        ws_summary.cell(row=r, column=col, value=f"=COUNT({dv_sheet}!{r_col}{start_r+1}:{r_col}{end_r})").font = BLACK
        days_cell_ref = f"{col_let}{r}"

        # 7. Annualized Returns
        r = label_to_row["Annualized Returns"]
        ws_summary.cell(row=r, column=col, value=f"=({fc_cell_ref}/{ic_cell_ref})^(252/{days_cell_ref})-1").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"
        ar_cell_ref = f"{col_let}{r}"

        # 8. Annualized Volatility (Using STDEVP, not STDEV.P)
        r = label_to_row["Annualized Volatility"]
        ret_range = f"{dv_sheet}!{r_col}{start_r+1}:{r_col}{end_r}"
        ws_summary.cell(row=r, column=col, value=f"=STDEVP({ret_range})*SQRT(252)").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"
        av_cell_ref = f"{col_let}{r}"

        # 9. Downside Volatility
        r = label_to_row["Downside Volatility"]
        ws_summary.cell(row=r, column=col, value=(
            f"=IFERROR(SQRT(SUMPRODUCT(({ret_range}<0)*({ret_range})^2)/"
            f"SUMPRODUCT(--({ret_range}<0)))*SQRT(252),0)"
        )).font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"
        dv_cell_ref = f"{col_let}{r}"

        # 10. Max Drawdown
        r = label_to_row["Max Drawdown"]
        dd_range = f"{dv_sheet}!{d_col}{start_r}:{d_col}{end_r}"
        ws_summary.cell(row=r, column=col, value=f"=-MIN({dd_range})").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"
        md_cell_ref = f"{col_let}{r}"

        # 11-13. Max Drawdown Dates
        info = dd_infos[col]
        r11 = label_to_row["Max Drawdown Start"]
        ws_summary.cell(row=r11, column=col, value=info["start"]).font = BLACK
        ws_summary.cell(row=r11, column=col).number_format = "yyyy-mm-dd"
        ws_summary.cell(row=r11, column=col).comment = Comment(
            "Computed programmatically (Python) from Drawdown % column — peak date preceding largest drawdown.",
            "Backtest script"
        )

        r12 = label_to_row["Max Drawdown Trough"]
        ws_summary.cell(row=r12, column=col, value=info["trough"]).font = BLACK
        ws_summary.cell(row=r12, column=col).number_format = "yyyy-mm-dd"
        ws_summary.cell(row=r12, column=col).comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start.", "Backtest script")

        r13 = label_to_row["Max Drawdown Recovery"]
        if info["recovery"] is not None:
            ws_summary.cell(row=r13, column=col, value=info["recovery"]).font = BLACK
            ws_summary.cell(row=r13, column=col).number_format = "yyyy-mm-dd"
        else:
            ws_summary.cell(row=r13, column=col, value="NOT YET RECOVERED").font = BLACK
        ws_summary.cell(row=r13, column=col).comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start.", "Backtest script")

        # 14. Max Drawdown Period (days)
        r14 = label_to_row["Max Drawdown Period (days)"]
        start_date_ref = f"{col_let}{r11}"
        rec_date_ref = f"{col_let}{r13}"
        if info["recovery"] is not None:
            ws_summary.cell(row=r14, column=col, value=f"={rec_date_ref}-{start_date_ref}").font = BLACK
        else:
            ws_summary.cell(row=r14, column=col, value="").font = BLACK

        # 15. Accuracy
        r = label_to_row["Accuracy"]
        ws_summary.cell(row=r, column=col, value=f"=COUNTIF({ret_range},\">0\")/COUNT({ret_range})").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00%"

        # 16. Gain/Loss Ratio
        r = label_to_row["Gain/Loss Ratio"]
        ws_summary.cell(row=r, column=col, value=(
            f"=IFERROR(AVERAGEIF({ret_range},\">0\")/ABS(AVERAGEIF({ret_range},\"<0\")),\"\")"
        )).font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00"

        # 17. Calmar Ratio
        r = label_to_row["Calmar Ratio"]
        ws_summary.cell(row=r, column=col, value=f"=IFERROR({ar_cell_ref}/{md_cell_ref},\"\")").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00"

        # 18. Sharpe Ratio
        r = label_to_row["Sharpe Ratio"]
        ws_summary.cell(row=r, column=col, value=f"=IFERROR({ar_cell_ref}/{av_cell_ref},\"\")").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00"

        # 19. Sortino Ratio
        r = label_to_row["Sortino Ratio"]
        ws_summary.cell(row=r, column=col, value=f"=IFERROR({ar_cell_ref}/{dv_cell_ref},\"\")").font = BLACK
        ws_summary.cell(row=r, column=col).number_format = "0.00"

    ws_summary.column_dimensions["A"].width = 30
    for cfg in cols_config:
        ws_summary.column_dimensions[col_letter(cfg["col"])].width = 26

    out_xlsx = TOPIXIMP_DIR / "backtest_optimized10_vs_all33_vs_topix_compounded_report.xlsx"
    wb.save(out_xlsx)
    print(f"\nSuccessfully generated final Excel report: {out_xlsx}")


if __name__ == "__main__":
    main()
