"""
TOPIX Equal-Weight (ALL Constituents) benchmark — invests Rs 1,00,000
EQUALLY across every stock in the TOPIX universe (not weighted by market
cap/free-float like the real index), so it's a genuine apples-to-apples
comparison against your equal-weighted filter portfolios.

Why this matters: the real TOPIX index is free-float market-cap weighted,
so its return is disproportionately driven by whichever handful of mega-cap
stocks did well. Comparing an EQUAL-WEIGHT filter strategy against that
weighted index conflates "did the filter pick good stocks" with "did large
caps do well this period" — two different questions. This script isolates
the first question by using an equal-weight benchmark instead.

This ALSO directly tests the free-float/market-cap-concentration hypothesis:
if this equal-weight-all-constituents portfolio returns much LESS than the
real weighted TOPIX index over the same period, that's direct evidence a
small number of large-cap stocks are driving the index's headline number,
not broad-based market strength.

Same two-period compounding schedule as the rest of this project:
    Buy   1 Apr 2024, equal-weight Rs 1,00,000 across every TOPIX universe
          stock with usable price data.
    Sell  1 Apr 2025 (Period 1 ends).
    Rebuy 1 Apr 2025, reinvesting the FULL sale proceeds (compounding),
          equal-weight across every TOPIX universe stock with usable price
          data (re-checked fresh, in case a stock delisted/gained coverage).
    Sell  1 Apr 2026 (Period 2 ends).

Also simulates the REAL weighted TOPIX index (from your existing price
file) on the same schedule, so both sit side by side in the output —
directly answering "is the good return coming from cap-weighting or from
broad market strength."

Output: one Excel file, one sheet, Daily Values blocks (Period 1 / Period 2
/ Full Period) + Summary — "TOPIX Equal-Weight (All Constituents)" vs
"TOPIX Index (Weighted)".

ASSUMPTIONS TO CONFIRM
--------------------------------------------------------------------------
1. File paths below match your topix/ folder layout.
2. A stock is included only if it has valid price data on the entry, mid,
   AND exit date of whichever period it's being drawn for — stocks that
   delisted or lack coverage are excluded with a logged count, not silently
   causing a crash.
3. This script has NOT been run against your real data in this session —
   run it locally and check the printed diagnostics before trusting output.
"""

import os
import sys
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font
from openpyxl.comments import Comment

# ---------------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOPIX_DIR = os.path.join(BASE_DIR, "topix")
TOPIXIMP_DIR = os.path.join(BASE_DIR, "topiximp")

UNIVERSE_FILE = os.path.join(TOPIX_DIR, "01_topix_universe.csv")
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_wide.csv")

TOPIX_INDEX_PRICE_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")
TOPIX_INDEX_DATE_COL = "Date"
TOPIX_INDEX_CLOSE_COL = "Adj Close"

ENTRY_1 = pd.Timestamp("2024-04-01")
MID = pd.Timestamp("2025-04-01")
EXIT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252
OUTLIER_DAILY_RETURN_THRESHOLD = 0.15

OUT_FILE = os.path.join(TOPIXIMP_DIR, "backtest_topix_equalweight_vs_weighted.xlsx")


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------
def load_universe_codes():
    df = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
    codes = df["Code"].dropna().astype(str).str.strip().tolist()
    print(f"  Universe: {len(codes)} stocks")
    return codes


def load_prices():
    print(f"Loading stock prices from {PRICES_FILE} ...")
    prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
    print(f"  Prices shape: {prices.shape}")
    return prices


def first_trading_day_on_or_after(dates, target):
    valid = dates[dates >= target]
    return valid.min() if len(valid) else None


def usable_codes_for_window(universe_codes, prices, entry_date, exit_date):
    """Only include stocks with a valid price on both the entry and exit
    date of this specific window — excludes delisted/no-coverage stocks
    with a logged count instead of silently distorting the equal-weight
    split or crashing."""
    checks = prices[prices["Date"].isin([entry_date, exit_date])]
    usable = []
    for code in universe_codes:
        col = f"{code}_Close"
        if col in checks.columns and checks[col].notna().sum() == 2:
            usable.append(code)
    excluded = len(universe_codes) - len(usable)
    print(f"    {len(usable)} / {len(universe_codes)} universe stocks usable for "
          f"{entry_date.date()} -> {exit_date.date()} ({excluded} excluded — delisted/no price coverage)")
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
        "series": v, "initial": initial, "final": final, "total_return": total_return,
        "n_days": n_days, "ann_return": ann_return, "ann_vol": ann_vol,
        "downside_vol": downside_vol, "max_dd": max_dd, "peak_date": peak_date,
        "trough_date": trough_date, "recovery_date": recovery_date, "accuracy": accuracy,
        "gain_loss": gain_loss, "calmar": calmar, "sharpe": sharpe, "sortino": sortino,
    }


# ---------------------------------------------------------------------------
# Excel writer — Daily Values (3 period blocks) + Summary, one sheet
# ---------------------------------------------------------------------------
def write_sheet(wb, sheet_name, period_series):
    ws = wb.create_sheet(sheet_name)
    blue = Font(color="0000FF")
    black = Font(color="000000")
    bold = Font(bold=True)

    labels = ("TOPIX Equal-Weight (All Constituents)", "TOPIX Index (Weighted)")
    period_metrics = {}
    block_refs = {}

    row = 1
    for period_name, (eq_series, wt_series) in period_series.items():
        ws.cell(row=row, column=1, value=period_name).font = bold
        row += 1
        header_row = row
        ws.cell(row=header_row, column=1, value="Date")
        col = 2
        col_map = {}
        for label, series in zip(labels, (eq_series, wt_series)):
            ws.cell(row=header_row, column=col, value=f"{label}: Value")
            ws.cell(row=header_row, column=col + 1, value=f"{label}: Daily Return")
            ws.cell(row=header_row, column=col + 2, value=f"{label}: Running Peak")
            ws.cell(row=header_row, column=col + 3, value=f"{label}: Drawdown %")
            col_map[label] = (col, col + 1, col + 2, col + 3)
            col += 4

        dates = eq_series.index.union(wt_series.index).sort_values()
        data_start = header_row + 1
        for i, d in enumerate(dates, start=data_start):
            ws.cell(row=i, column=1, value=d.strftime("%Y-%m-%d"))
            for label, series in zip(labels, (eq_series, wt_series)):
                vcol, rcol, pcol, dcol = col_map[label]
                v = series.get(d, None)
                c = ws.cell(row=i, column=vcol, value=float(v) if v is not None else None)
                c.font = blue
                v_letter = openpyxl.utils.get_column_letter(vcol)
                r_letter = openpyxl.utils.get_column_letter(rcol)
                p_letter = openpyxl.utils.get_column_letter(pcol)
                d_letter = openpyxl.utils.get_column_letter(dcol)
                if i > data_start:
                    ws.cell(row=i, column=rcol,
                            value=f"=IFERROR({v_letter}{i}/{v_letter}{i-1}-1,\"\")").font = black
                    ws.cell(row=i, column=pcol,
                            value=f"=MAX({p_letter}{i-1},{v_letter}{i})").font = black
                    ws.cell(row=i, column=dcol,
                            value=f"=IFERROR(({v_letter}{i}-{p_letter}{i})/{p_letter}{i},\"\")").font = black
                else:
                    ws.cell(row=i, column=pcol, value=f"={v_letter}{i}").font = black

        last_row = data_start + len(dates) - 1
        block_refs[period_name] = {label: (*col_map[label], data_start, last_row) for label in labels}
        period_metrics[period_name] = {
            "TOPIX Equal-Weight (All Constituents)": compute_metrics(eq_series),
            "TOPIX Index (Weighted)": compute_metrics(wt_series),
        }
        row = last_row + 3

    summary_start = row + 1
    ws.cell(row=summary_start, column=1, value="SUMMARY").font = bold
    header_row = summary_start + 1
    ws.cell(row=header_row, column=1, value="Metric")
    col = 2
    period_names = list(period_series.keys())
    for period_name in period_names:
        for label in labels:
            ws.cell(row=header_row, column=col, value=f"{period_name}: {label}")
            col += 1

    note = ("Computed in Python — a robust single Excel formula for this needs a fragile "
             "multi-condition lookup; see project handoff Sec 6.3.")

    formula_metric_rows = ["Initial Capital", "Final Capital", "Total Return %", "Days Simulated",
                            "Annualized Volatility %", "Accuracy %", "Max Drawdown %"]
    r = header_row + 1
    for metric in formula_metric_rows:
        ws.cell(row=r, column=1, value=metric)
        col = 2
        for period_name in period_names:
            for label in labels:
                vcol, rcol, pcol, dcol, data_start, last_row = block_refs[period_name][label]
                v_letter = openpyxl.utils.get_column_letter(vcol)
                r_letter = openpyxl.utils.get_column_letter(rcol)
                d_letter = openpyxl.utils.get_column_letter(dcol)
                if metric == "Initial Capital":
                    f = f"='{ws.title}'!{v_letter}{data_start}"
                elif metric == "Final Capital":
                    f = f"='{ws.title}'!{v_letter}{last_row}"
                elif metric == "Total Return %":
                    f = f"=('{ws.title}'!{v_letter}{last_row}/'{ws.title}'!{v_letter}{data_start}-1)*100"
                elif metric == "Days Simulated":
                    f = f"={last_row}-{data_start}"
                elif metric == "Annualized Volatility %":
                    f = f"=STDEVP('{ws.title}'!{r_letter}{data_start+1}:{r_letter}{last_row})*SQRT(252)*100"
                elif metric == "Accuracy %":
                    f = (f"=COUNTIF('{ws.title}'!{r_letter}{data_start+1}:{r_letter}{last_row},\">0\")"
                         f"/COUNT('{ws.title}'!{r_letter}{data_start+1}:{r_letter}{last_row})*100")
                elif metric == "Max Drawdown %":
                    f = f"=MIN('{ws.title}'!{d_letter}{data_start+1}:{d_letter}{last_row})*100"
                c = ws.cell(row=r, column=col, value=f)
                c.font = black
                col += 1
        r += 1

    python_metric_rows = [
        ("Max Drawdown Start", "peak_date"),
        ("Max Drawdown Trough", "trough_date"),
        ("Max Drawdown Recovery", "recovery_date"),
        ("Gain/Loss Ratio", "gain_loss"),
        ("Calmar Ratio", "calmar"),
        ("Sharpe Ratio", "sharpe"),
        ("Sortino Ratio", "sortino"),
        ("Annualized Return %", "ann_return"),
    ]
    for metric, key in python_metric_rows:
        ws.cell(row=r, column=1, value=metric)
        col = 2
        for period_name in period_names:
            for label in labels:
                val = period_metrics[period_name][label][key]
                if hasattr(val, "strftime"):
                    cell_val = val.strftime("%Y-%m-%d")
                elif val is None:
                    cell_val = "NOT YET RECOVERED"
                else:
                    cell_val = round(val, 2)
                c = ws.cell(row=r, column=col, value=cell_val)
                if key in ("peak_date", "trough_date", "recovery_date"):
                    c.comment = Comment(note, "pipeline script")
                col += 1
        r += 1

    return ws


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    universe_codes = load_universe_codes()
    prices = load_prices()

    entry_1 = first_trading_day_on_or_after(prices["Date"], ENTRY_1)
    mid = first_trading_day_on_or_after(prices["Date"], MID)
    exit_2 = first_trading_day_on_or_after(prices["Date"], EXIT_2)
    if entry_1 is None or mid is None or exit_2 is None:
        print("ERROR: entry/mid/exit dates not found in price data range.")
        sys.exit(1)
    print(f"\nSchedule: buy {entry_1.date()} -> sell {mid.date()} -> rebuy {mid.date()} -> sell {exit_2.date()}")

    print("\nDetermining usable stock lists per period (equal-weight ALL constituents)...")
    codes_p1 = usable_codes_for_window(universe_codes, prices, entry_1, mid)
    codes_p2 = usable_codes_for_window(universe_codes, prices, mid, exit_2)
    if not codes_p1 or not codes_p2:
        print("ERROR: no usable stocks found for one or both periods.")
        sys.exit(1)

    print("\nSimulating TOPIX Equal-Weight (All Constituents) portfolio (two-period compounding)...")
    eq_p1, eq_p2, eq_full = two_period_compounding(
        lambda: simulate_equal_weight(codes_p1, prices, entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_equal_weight(codes_p2, prices, mid, exit_2, capital),
    )

    print("Simulating TOPIX Index (Weighted) (two-period compounding, same schedule)...")
    wt_p1, wt_p2, wt_full = two_period_compounding(
        lambda: simulate_topix_index_weighted(entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_topix_index_weighted(mid, exit_2, capital),
    )

    period_series = {
        "Period 1": (eq_p1, wt_p1),
        "Period 2": (eq_p2, wt_p2),
        "Full Period": (eq_full, wt_full),
    }

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_sheet(wb, "EqualWeight vs Weighted", period_series)

    os.makedirs(TOPIXIMP_DIR, exist_ok=True)
    wb.save(OUT_FILE)
    print(f"\nSaved: {OUT_FILE}")
    print(f"Now run: python /mnt/skills/public/xlsx/scripts/recalc.py \"{OUT_FILE}\"")

    # Quick headline comparison printed straight to console
    eq_full_return = ((eq_full.iloc[-1] / eq_full.iloc[0]) - 1) * 100
    wt_full_return = ((wt_full.iloc[-1] / wt_full.iloc[0]) - 1) * 100
    print(f"\n{'='*60}")
    print(f"HEADLINE: Full-period Total Return")
    print(f"  TOPIX Equal-Weight (All Constituents): {eq_full_return:.2f}%")
    print(f"  TOPIX Index (Weighted):                {wt_full_return:.2f}%")
    gap = wt_full_return - eq_full_return
    print(f"  Gap (Weighted - Equal-Weight): {gap:+.2f} percentage points")
    if abs(gap) > 5:
        print(f"  -> Large gap suggests cap-weighting (a few large stocks) is materially "
              f"driving the weighted index's return, not broad market strength.")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
