"""
Japan Value Strategy — filter-by-filter compounding backtest.

Does NOT re-run Filter 1-4 logic (that already lives in your validated
topiximp_filterN.py scripts and their CSV outputs). Instead, this reads
the passing-stock lists your pipeline already generated, and backtests
each filter's stock list as its own equal-weight portfolio, two-period
compounding, against the TOPIX index (actual price series, not a
constituent basket).

Schedule (same for every portfolio, portfolio and TOPIX alike):
    Buy   1 Apr 2024, equal-weight Rs 1,00,000 across that filter's
          2024-entry passing-stock list.
    Sell  1 Apr 2025 (Period 1 ends).
    Rebuy 1 Apr 2025, reinvesting the FULL sale proceeds (compounding,
          not a fresh Rs 1,00,000), equal-weight across that filter's
          2025-entry passing-stock list.
    Sell  1 Apr 2026 (Period 2 ends).

Output: ONE Excel file, ONE sheet per filter (Filter 1 / Filter 2 /
Filter 3 / Filter 4), each sheet containing:
    - Daily Values blocks (Period 1 / Period 2 / Full Period) for both
      the filter portfolio and the TOPIX benchmark, live-formula driven
    - A Summary table: every metric x [Period 1, Period 2, Full Period]
      x [Portfolio, TOPIX]

ASSUMPTIONS THAT NEED YOUR CONFIRMATION
--------------------------------------------------------------------------
1. FILTER_FILES below assumes your topiximp/ folder has files named
   like 01_filter1_passing_stocks_2024.csv / _2025.csv (etc for filters
   2, 3, 4) with at least a "Code" column. Adjust FILTER_FILES if your
   actual filenames differ (per your screenshot, this looks right, but
   double check filter 3/4 filenames match exactly).
2. TOPIX_INDEX_PRICE_FILE must point at your real TOPIX index daily
   price file (actual index series, not constituents) — check this path.
3. This script has NOT been run against your real data in this session —
   run it yourself and check the printed diagnostics before trusting output.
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
# ^ this script lives in japan_pipeline/scripts/, so BASE_DIR resolves to
#   japan_pipeline/ regardless of which folder you run it from.

TOPIX_DIR = os.path.join(BASE_DIR, "topix")
TOPIXIMP_DIR = os.path.join(BASE_DIR, "topiximp")
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_wide.csv")

TOPIX_INDEX_PRICE_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")
TOPIX_INDEX_DATE_COL = "Date"
TOPIX_INDEX_CLOSE_COL = "Adj Close"   # falls back to "Close" if not present

# filter number -> {entry_year: filename in topiximp/}
FILTER_FILES = {
    1: {2024: "01_filter1_passing_stocks_2024.csv", 2025: "01_filter1_passing_stocks_2025.csv"},
    2: {2024: "02_filter2_passing_stocks_2024.csv", 2025: "02_filter2_passing_stocks_2025.csv"},
    3: {2024: "03_filter3_passing_stocks_2024.csv", 2025: "03_filter3_passing_stocks_2025.csv"},
    4: {2024: "04_filter4_passing_stocks_2024.csv", 2025: "04_filter4_passing_stocks_2025.csv"},
}

ENTRY_1 = pd.Timestamp("2024-04-01")
MID = pd.Timestamp("2025-04-01")
EXIT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252

OUT_FILE = os.path.join(TOPIXIMP_DIR, "backtest_filters_1to4_vs_topix.xlsx")


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------
def load_prices():
    print(f"Loading stock prices from {PRICES_FILE} ...")
    prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
    print(f"  Prices shape: {prices.shape}")
    return prices


def load_stock_list(path):
    if not os.path.exists(path):
        print(f"  MISSING: {path}")
        return []
    df = pd.read_csv(path, dtype={"Code": str})
    if "Code" not in df.columns:
        print(f"  WARNING: 'Code' column not found in {path} — columns are {list(df.columns)}")
        return []
    codes = df["Code"].dropna().astype(str).str.strip().tolist()
    print(f"  Loaded {len(codes)} codes from {os.path.basename(path)}")
    return codes


def first_trading_day_on_or_after(dates, target):
    valid = dates[dates >= target]
    return valid.min() if len(valid) else None


# ---------------------------------------------------------------------------
# Simulation
# ---------------------------------------------------------------------------
def simulate_equal_weight(codes, prices, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    missing = [c for c in codes if f"{c}_Close" not in prices.columns]
    if missing:
        print(f"    WARNING: {len(missing)} of {len(codes)} codes have no price column "
              f"(e.g. {missing[:5]}) — excluded from this portfolio.")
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


def simulate_topix_index(entry_date, exit_date, capital):
    df = pd.read_csv(TOPIX_INDEX_PRICE_FILE, parse_dates=[TOPIX_INDEX_DATE_COL])
    close_col = TOPIX_INDEX_CLOSE_COL if TOPIX_INDEX_CLOSE_COL in df.columns else "Close"
    df = df[(df[TOPIX_INDEX_DATE_COL] >= entry_date) & (df[TOPIX_INDEX_DATE_COL] <= exit_date)]
    df = df.sort_values(TOPIX_INDEX_DATE_COL).dropna(subset=[close_col])

    entry_price = df.iloc[0][close_col]
    units = capital / entry_price
    portfolio_value = df[close_col] * units
    portfolio_value.index = df[TOPIX_INDEX_DATE_COL]
    return portfolio_value


def two_period_compounding(period1_fn, period2_fn):
    """period1_fn() -> series from ENTRY_1 to MID.
    period2_fn(capital) -> series from MID to EXIT_2, given proceeds from period 1.
    Returns (series_p1, series_p2, series_full)."""
    s1 = period1_fn()
    proceeds = float(s1.iloc[-1])
    s2 = period2_fn(proceeds)
    full = pd.concat([s1.iloc[:-1], s2])   # avoid duplicate MID-date row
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
# Excel writer — one sheet per filter
# ---------------------------------------------------------------------------
def write_filter_sheet(wb, sheet_name, period_series):
    """period_series: {"Period 1": (portfolio_series, topix_series),
                        "Period 2": (...), "Full Period": (...)}"""
    ws = wb.create_sheet(sheet_name)
    blue = Font(color="0000FF")
    black = Font(color="000000")
    bold = Font(bold=True)

    period_metrics = {}   # period_name -> {"Portfolio": metrics, "TOPIX": metrics}
    block_refs = {}        # period_name -> {"Portfolio": (v_col, r_col, p_col, d_col, last_row),
                            #                 "TOPIX": (...)}

    row = 1
    for period_name, (port_series, topix_series) in period_series.items():
        ws.cell(row=row, column=1, value=period_name).font = bold
        row += 1
        header_row = row
        ws.cell(row=header_row, column=1, value="Date")
        col = 2
        col_map = {}
        for label, series in [("Portfolio", port_series), ("TOPIX", topix_series)]:
            ws.cell(row=header_row, column=col, value=f"{label}: Value")
            ws.cell(row=header_row, column=col + 1, value=f"{label}: Daily Return")
            ws.cell(row=header_row, column=col + 2, value=f"{label}: Running Peak")
            ws.cell(row=header_row, column=col + 3, value=f"{label}: Drawdown %")
            col_map[label] = (col, col + 1, col + 2, col + 3)
            col += 4

        dates = port_series.index.union(topix_series.index).sort_values()
        data_start = header_row + 1
        for i, d in enumerate(dates, start=data_start):
            ws.cell(row=i, column=1, value=d.strftime("%Y-%m-%d"))
            for label, series in [("Portfolio", port_series), ("TOPIX", topix_series)]:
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
        block_refs[period_name] = {
            "Portfolio": (*col_map["Portfolio"], data_start, last_row),
            "TOPIX": (*col_map["TOPIX"], data_start, last_row),
        }
        period_metrics[period_name] = {
            "Portfolio": compute_metrics(port_series),
            "TOPIX": compute_metrics(topix_series),
        }
        row = last_row + 3   # gap before next period's block

    # --- Summary table underneath all the Daily Values blocks ---
    summary_start = row + 1
    ws.cell(row=summary_start, column=1, value="SUMMARY").font = bold
    header_row = summary_start + 1
    ws.cell(row=header_row, column=1, value="Metric")
    col = 2
    period_names = list(period_series.keys())
    for period_name in period_names:
        for label in ("Portfolio", "TOPIX"):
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
            for label in ("Portfolio", "TOPIX"):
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
            for label in ("Portfolio", "TOPIX"):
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
    prices = load_prices()
    entry_1 = first_trading_day_on_or_after(prices["Date"], ENTRY_1)
    mid = first_trading_day_on_or_after(prices["Date"], MID)
    exit_2 = first_trading_day_on_or_after(prices["Date"], EXIT_2)
    if entry_1 is None or mid is None or exit_2 is None:
        print("ERROR: entry/mid/exit dates not found in price data range.")
        sys.exit(1)
    print(f"\nSchedule: buy {entry_1.date()} -> sell {mid.date()} -> rebuy {mid.date()} -> sell {exit_2.date()}")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default blank sheet, we add named ones below

    for filter_num in [1, 2, 3, 4]:
        print(f"\n{'='*60}\nFilter {filter_num}\n{'='*60}")
        codes_2024 = load_stock_list(os.path.join(TOPIXIMP_DIR, FILTER_FILES[filter_num][2024]))
        codes_2025 = load_stock_list(os.path.join(TOPIXIMP_DIR, FILTER_FILES[filter_num][2025]))
        if not codes_2024 or not codes_2025:
            print(f"  SKIPPING Filter {filter_num} — missing stock list(s), check FILTER_FILES paths.")
            continue

        print("  Simulating portfolio (two-period compounding)...")
        port_p1, port_p2, port_full = two_period_compounding(
            lambda: simulate_equal_weight(codes_2024, prices, entry_1, mid, INITIAL_CAPITAL),
            lambda capital: simulate_equal_weight(codes_2025, prices, mid, exit_2, capital),
        )
        print("  Simulating TOPIX index (two-period compounding, same schedule)...")
        topix_p1, topix_p2, topix_full = two_period_compounding(
            lambda: simulate_topix_index(entry_1, mid, INITIAL_CAPITAL),
            lambda capital: simulate_topix_index(mid, exit_2, capital),
        )

        period_series = {
            "Period 1": (port_p1, topix_p1),
            "Period 2": (port_p2, topix_p2),
            "Full Period": (port_full, topix_full),
        }
        write_filter_sheet(wb, f"Filter {filter_num}", period_series)
        print(f"  Filter {filter_num} sheet written.")

    os.makedirs(TOPIXIMP_DIR, exist_ok=True)
    wb.save(OUT_FILE)
    print(f"\nSaved: {OUT_FILE}")
    print(f"Now run: python /mnt/skills/public/xlsx/scripts/recalc.py \"{OUT_FILE}\"")


if __name__ == "__main__":
    main()