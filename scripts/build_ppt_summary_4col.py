"""
Consolidated PPT-ready summary — exactly 4 columns as specified:
    TOPIX | TOPIX EW | Filter Pass | Filter Rejected

Layout: CUMULATIVE (Full Period) results first, then PERIODIC
(Period 1, Period 2) results after — matches the exact spec given for
the results deck.

Groups:
    TOPIX           = the real free-float-weighted TOPIX index (actual
                       daily price series, not a constituent basket)
    TOPIX EW        = every TOPIX universe stock, equal-weight
    Filter Pass     = Filter 1 passing stocks (real TOPIX member every
                       required year + complete ROE/ROCE/PE/PB/PS)
    Filter Rejected = Filter 1 "data gap" rejects — stocks that WERE
                       genuine TOPIX members every required year but got
                       excluded only for incomplete fundamentals data
                       (stocks that failed for not being a real TOPIX
                       member at all are excluded entirely, per the
                       established project convention)

Same two-period compounding schedule as the rest of this project, applied
identically to all 4 groups:
    Buy   1 Apr 2024, equal-weight Rs 1,00,000.
    Sell  1 Apr 2025 (Period 1 ends).
    Rebuy 1 Apr 2025, reinvesting the FULL sale proceeds (compounding),
          equal-weight across each group's independently re-derived
          2025-entry list.
    Sell  1 Apr 2026 (Period 2 ends).

Output: one Excel file, one sheet, summary-only (no Daily Values formula
blocks — this is built specifically for pulling numbers into a deck, kept
lean and readable).

ASSUMPTIONS TO CONFIRM
--------------------------------------------------------------------------
1. File paths below match your topix/ and data_csv/ folder layout.
2. This script has NOT been run against your real data in this session —
   run it locally and check the printed diagnostics before trusting output.
"""

import os
import sys
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment

# ---------------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOPIX_DIR = os.path.join(BASE_DIR, "topix")
TOPIXIMP_DIR = os.path.join(BASE_DIR, "topiximp")

UNIVERSE_FILE = os.path.join(TOPIX_DIR, "01_topix_universe.csv")
MEMBERSHIP_FILE = os.path.join(TOPIX_DIR, "00_topix_membership_yearwise.csv")
ROE_FILE = os.path.join(TOPIX_DIR, "03_roe_all_years.csv")
ROCE_FILE = os.path.join(TOPIX_DIR, "04_roce_all_years.csv")
PEPBPS_FILE = os.path.join(TOPIX_DIR, "05_pe_pb_ps_all_years.csv")
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_wide.csv")

TOPIX_INDEX_PRICE_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")
TOPIX_INDEX_DATE_COL = "Date"
TOPIX_INDEX_CLOSE_COL = "Adj Close"

YEARS_BY_ENTRY = {2024: [2021, 2022, 2023], 2025: [2022, 2023, 2024]}

ENTRY_1 = pd.Timestamp("2024-04-01")
MID = pd.Timestamp("2025-04-01")
EXIT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252
OUTLIER_DAILY_RETURN_THRESHOLD = 0.15

OUT_FILE = os.path.join(TOPIXIMP_DIR, "ppt_summary_4col.xlsx")

GROUP_ORDER = ["TOPIX", "TOPIX EW", "Filter Pass", "Filter Rejected"]


# ---------------------------------------------------------------------------
# Filter 1 pass/reject derivation (same logic as build_filter1_passing_vs_rejected_backtest.py)
# ---------------------------------------------------------------------------
def _is_member_value(v):
    if pd.isna(v):
        return False
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, (int, float, np.integer, np.floating)):
        return v == 1
    s = str(v).strip().upper()
    return s in ("Y", "YES", "TRUE", "1")


def derive_filter1_pass_reject(universe, membership, roe, roce, pepbps, years):
    mem_cols = [f"TOPIX_{y}" for y in years]
    roe_cols = [f"ROE_{y}" for y in years]
    roce_cols = [f"ROCE_{y}" for y in years]
    pe_cols = [f"PE_{y}" for y in years]
    pb_cols = [f"PB_{y}" for y in years]
    ps_cols = [f"PS_{y}" for y in years]

    missing_mem_cols = [c for c in mem_cols if c not in membership.columns]
    mem_idx = membership.set_index("Code") if "Code" in membership.columns else None
    roe_idx = roe.set_index("Code")
    roce_idx = roce.set_index("Code")
    pepbps_idx = pepbps.set_index("Code")

    passing, rejected_data_gap, rejected_not_member = [], [], []
    for _, urow in universe.iterrows():
        code = urow["Code"]

        stage_a_pass = True
        if mem_idx is not None and code in mem_idx.index and not missing_mem_cols:
            for col in mem_cols:
                if not _is_member_value(mem_idx.loc[code, col]):
                    stage_a_pass = False
                    break
        else:
            stage_a_pass = False

        stage_b_pass = True
        if code in roe_idx.index:
            if any(c not in roe_idx.columns or pd.isna(roe_idx.loc[code, c]) for c in roe_cols):
                stage_b_pass = False
        else:
            stage_b_pass = False
        if code in roce_idx.index:
            if any(c not in roce_idx.columns or pd.isna(roce_idx.loc[code, c]) for c in roce_cols):
                stage_b_pass = False
        else:
            stage_b_pass = False
        if code in pepbps_idx.index:
            if any(c not in pepbps_idx.columns or pd.isna(pepbps_idx.loc[code, c])
                   for c in pe_cols + pb_cols + ps_cols):
                stage_b_pass = False
        else:
            stage_b_pass = False

        if stage_a_pass and stage_b_pass:
            passing.append(code)
        elif stage_a_pass and not stage_b_pass:
            rejected_data_gap.append(code)
        else:
            rejected_not_member.append(code)

    return passing, rejected_data_gap, rejected_not_member


def first_trading_day_on_or_after(dates, target):
    valid = dates[dates >= target]
    return valid.min() if len(valid) else None


def usable_codes_for_window(universe_codes, prices, entry_date, exit_date):
    checks = prices[prices["Date"].isin([entry_date, exit_date])]
    usable = []
    for code in universe_codes:
        col = f"{code}_Close"
        if col in checks.columns and checks[col].notna().sum() == 2:
            usable.append(code)
    return usable


# ---------------------------------------------------------------------------
# Simulation
# ---------------------------------------------------------------------------
def simulate_equal_weight(codes, prices, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]
    if not close_cols:
        raise ValueError(f"No usable price data for any of {len(codes)} codes between "
                          f"{entry_date.date()} and {exit_date.date()}.")
    entry_prices = window.iloc[0][close_cols]
    shares = (capital / len(close_cols)) / entry_prices
    portfolio_value = (window[close_cols].ffill() * shares).sum(axis=1)
    portfolio_value.index = window["Date"]
    return portfolio_value


def _clean_index_price_series(df, close_col, date_col):
    df = df.sort_values(date_col).reset_index(drop=True)
    ret = df[close_col].pct_change()
    bad_idx = ret[ret.abs() > OUTLIER_DAILY_RETURN_THRESHOLD].index.tolist()
    if not bad_idx:
        return df
    print(f"    WARNING: {len(bad_idx)} implausible single-day move(s) in TOPIX index price data.")
    corrected = df.copy()
    for idx in bad_idx:
        if idx == 0 or idx >= len(df) - 1:
            continue
        prev_val = df.loc[idx - 1, close_col]
        next_idx = idx + 1
        while next_idx < len(df) and abs(df.loc[next_idx, close_col] / prev_val - 1) > OUTLIER_DAILY_RETURN_THRESHOLD:
            next_idx += 1
        if next_idx >= len(df):
            continue
        next_val = df.loc[next_idx, close_col]
        n_steps = next_idx - (idx - 1)
        for step, i in enumerate(range(idx, next_idx), start=1):
            corrected.loc[i, close_col] = prev_val + (next_val - prev_val) * (step / n_steps)
    return corrected


def simulate_topix_index_weighted(entry_date, exit_date, capital):
    df = pd.read_csv(TOPIX_INDEX_PRICE_FILE, parse_dates=[TOPIX_INDEX_DATE_COL])
    close_col = TOPIX_INDEX_CLOSE_COL if TOPIX_INDEX_CLOSE_COL in df.columns else "Close"
    df = _clean_index_price_series(df, close_col, TOPIX_INDEX_DATE_COL)
    df = df[(df[TOPIX_INDEX_DATE_COL] >= entry_date) & (df[TOPIX_INDEX_DATE_COL] <= exit_date)]
    df = df.sort_values(TOPIX_INDEX_DATE_COL).dropna(subset=[close_col])
    entry_price = df.iloc[0][close_col]
    units = capital / entry_price
    portfolio_value = df[close_col] * units
    portfolio_value.index = df[TOPIX_INDEX_DATE_COL]
    return portfolio_value


def two_period_compounding(period1_fn, period2_fn):
    s1 = period1_fn()
    proceeds = float(s1.iloc[-1])
    s2 = period2_fn(proceeds)
    full = pd.concat([s1.iloc[:-1], s2])
    return s1, s2, full


# ---------------------------------------------------------------------------
# Metrics
# ---------------------------------------------------------------------------
def compute_metrics(portfolio_value):
    v = portfolio_value.dropna()
    daily_ret = v.pct_change().dropna()
    initial, final = v.iloc[0], v.iloc[-1]
    n_days = len(v) - 1

    total_return = (final / initial - 1) * 100
    ann_return = ((final / initial) ** (TRADING_DAYS_PER_YEAR / n_days) - 1) * 100 if n_days > 0 else np.nan
    ann_vol = daily_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100
    neg_ret = daily_ret[daily_ret < 0]
    downside_vol = neg_ret.std() * np.sqrt(TRADING_DAYS_PER_YEAR) * 100 if len(neg_ret) else np.nan

    running_peak = v.cummax()
    drawdown = (v - running_peak) / running_peak
    max_dd = drawdown.min() * 100
    trough_date = drawdown.idxmin()
    peak_date = v.loc[:trough_date].idxmax()
    post_trough = v.loc[trough_date:]
    recovered = post_trough[post_trough >= running_peak.loc[trough_date]]
    recovery_date = recovered.index.min() if len(recovered) else None

    accuracy = (daily_ret > 0).mean() * 100
    pos_avg = daily_ret[daily_ret > 0].mean()
    neg_avg = daily_ret[daily_ret < 0].mean()
    gain_loss = pos_avg / abs(neg_avg) if neg_avg else np.nan

    calmar = ann_return / abs(max_dd) if max_dd else np.nan
    sharpe = ann_return / ann_vol if ann_vol else np.nan
    sortino = ann_return / downside_vol if downside_vol else np.nan

    return {
        "Initial Capital": round(initial, 2), "Final Capital": round(final, 2),
        "Total Return %": round(total_return, 2), "Days Simulated": n_days,
        "Annualized Return %": round(ann_return, 2), "Annualized Volatility %": round(ann_vol, 2),
        "Downside Volatility %": round(downside_vol, 2), "Max Drawdown %": round(max_dd, 2),
        "Max Drawdown Start": peak_date.strftime("%Y-%m-%d"),
        "Max Drawdown Trough": trough_date.strftime("%Y-%m-%d"),
        "Max Drawdown Recovery": recovery_date.strftime("%Y-%m-%d") if recovery_date is not None else "NOT YET RECOVERED",
        "Accuracy %": round(accuracy, 2),
        "Gain/Loss Ratio": round(gain_loss, 2) if not np.isnan(gain_loss) else None,
        "Calmar Ratio": round(calmar, 2) if not np.isnan(calmar) else None,
        "Sharpe Ratio": round(sharpe, 2) if not np.isnan(sharpe) else None,
        "Sortino Ratio": round(sortino, 2) if not np.isnan(sortino) else None,
    }


METRIC_ORDER = ["Initial Capital", "Final Capital", "Total Return %", "Annualized Return %",
                "Days Simulated", "Annualized Volatility %", "Downside Volatility %",
                "Max Drawdown %", "Max Drawdown Start", "Max Drawdown Trough",
                "Max Drawdown Recovery", "Accuracy %", "Gain/Loss Ratio",
                "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio"]


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
    membership = pd.read_csv(MEMBERSHIP_FILE, dtype={"Code": str})
    roe = pd.read_csv(ROE_FILE, dtype={"Code": str})
    roce = pd.read_csv(ROCE_FILE, dtype={"Code": str})
    pepbps = pd.read_csv(PEPBPS_FILE, dtype={"Code": str})
    prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
    print(f"Universe: {len(universe)} stocks | Prices: {prices.shape}")

    entry_1 = first_trading_day_on_or_after(prices["Date"], ENTRY_1)
    mid = first_trading_day_on_or_after(prices["Date"], MID)
    exit_2 = first_trading_day_on_or_after(prices["Date"], EXIT_2)
    if entry_1 is None or mid is None or exit_2 is None:
        print("ERROR: entry/mid/exit dates not found in price data range.")
        sys.exit(1)
    print(f"\nSchedule: buy {entry_1.date()} -> sell {mid.date()} -> rebuy {mid.date()} -> sell {exit_2.date()}")

    universe_codes = universe["Code"].dropna().astype(str).str.strip().tolist()

    print("\nDeriving Filter 1 Pass / Rejected (data-gap) lists...")
    pass_2024, reject_2024, _ = derive_filter1_pass_reject(universe, membership, roe, roce, pepbps,
                                                             YEARS_BY_ENTRY[2024])
    pass_2025, reject_2025, _ = derive_filter1_pass_reject(universe, membership, roe, roce, pepbps,
                                                             YEARS_BY_ENTRY[2025])
    print(f"  2024-entry: {len(pass_2024)} pass, {len(reject_2024)} rejected (data-gap)")
    print(f"  2025-entry: {len(pass_2025)} pass, {len(reject_2025)} rejected (data-gap)")

    print("\nDetermining TOPIX EW eligible stock lists per period...")
    ew_codes_p1 = usable_codes_for_window(universe_codes, prices, entry_1, mid)
    ew_codes_p2 = usable_codes_for_window(universe_codes, prices, mid, exit_2)
    print(f"  Period 1: {len(ew_codes_p1)} usable | Period 2: {len(ew_codes_p2)} usable")

    print("\nSimulating all 4 groups (two-period compounding)...")
    series = {}

    print("  TOPIX (weighted)...")
    series["TOPIX"] = two_period_compounding(
        lambda: simulate_topix_index_weighted(entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_topix_index_weighted(mid, exit_2, capital),
    )

    print("  TOPIX EW (all constituents)...")
    series["TOPIX EW"] = two_period_compounding(
        lambda: simulate_equal_weight(ew_codes_p1, prices, entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_equal_weight(ew_codes_p2, prices, mid, exit_2, capital),
    )

    if pass_2024 and pass_2025:
        print("  Filter Pass...")
        series["Filter Pass"] = two_period_compounding(
            lambda: simulate_equal_weight(pass_2024, prices, entry_1, mid, INITIAL_CAPITAL),
            lambda capital: simulate_equal_weight(pass_2025, prices, mid, exit_2, capital),
        )
    else:
        print("  SKIPPING Filter Pass — 0 stocks in one or both entry years.")

    if reject_2024 and reject_2025:
        print("  Filter Rejected...")
        series["Filter Rejected"] = two_period_compounding(
            lambda: simulate_equal_weight(reject_2024, prices, entry_1, mid, INITIAL_CAPITAL),
            lambda capital: simulate_equal_weight(reject_2025, prices, mid, exit_2, capital),
        )
    else:
        print("  SKIPPING Filter Rejected — 0 stocks in one or both entry years.")

    active_groups = [g for g in GROUP_ORDER if g in series]
    if len(active_groups) == 0:
        print("\nERROR: no groups produced results — check data/paths above.")
        sys.exit(1)

    # --- Write Excel: CUMULATIVE (Full Period) first, then PERIODIC (Period 1, Period 2) ---
    os.makedirs(TOPIXIMP_DIR, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PPT Summary"
    bold = Font(bold=True)
    section_font = Font(bold=True, size=13)
    center = Alignment(horizontal="center")

    r = 1
    ws.cell(row=r, column=1, value="CUMULATIVE (FULL PERIOD)").font = section_font
    r += 1
    ws.cell(row=r, column=1, value="Metric")
    for j, group in enumerate(active_groups, start=2):
        ws.cell(row=r, column=j, value=group).font = bold
        ws.cell(row=r, column=j).alignment = center
    r += 1

    full_metrics = {g: compute_metrics(series[g][2]) for g in active_groups}   # index 2 = full series
    for metric in METRIC_ORDER:
        ws.cell(row=r, column=1, value=metric)
        for j, group in enumerate(active_groups, start=2):
            ws.cell(row=r, column=j, value=full_metrics[group].get(metric))
        r += 1

    r += 2
    ws.cell(row=r, column=1, value="PERIODIC RESULTS").font = section_font
    r += 1

    for period_idx, period_name in [(0, "Period 1"), (1, "Period 2")]:
        ws.cell(row=r, column=1, value=period_name).font = bold
        r += 1
        ws.cell(row=r, column=1, value="Metric")
        for j, group in enumerate(active_groups, start=2):
            ws.cell(row=r, column=j, value=group).font = bold
            ws.cell(row=r, column=j).alignment = center
        r += 1

        period_metrics = {g: compute_metrics(series[g][period_idx]) for g in active_groups}
        for metric in METRIC_ORDER:
            ws.cell(row=r, column=1, value=metric)
            for j, group in enumerate(active_groups, start=2):
                ws.cell(row=r, column=j, value=period_metrics[group].get(metric))
            r += 1
        r += 1

    ws.column_dimensions["A"].width = 24
    for col_letter in ["B", "C", "D", "E"]:
        ws.column_dimensions[col_letter].width = 18

    wb.save(OUT_FILE)
    print(f"\nSaved: {OUT_FILE}")


if __name__ == "__main__":
    main()
