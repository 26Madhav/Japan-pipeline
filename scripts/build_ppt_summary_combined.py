"""
Combined PPT-ready summary — ONE Excel workbook, FOUR sheets:
    "Filter 1"  - TOPIX | TOPIX EW | Filter Pass | Filter Rejected
    "Filter 2"  - TOPIX | TOPIX EW | Filter Pass | Filter Rejected
    "Filter 3"  - TOPIX | TOPIX EW | Filter Pass | Filter Rejected
    "Filter 4"  - TOPIX | TOPIX EW | Filter Pass | Filter Rejected

Each sheet: CUMULATIVE (Full Period) results first, then PERIODIC
(Period 1, Period 2) results after. Includes "No. of Stocks" as a
comparing metric on every sheet.

Definitions (chained, matches the project's established filter funnel):
    Filter 1 Pass     = simply closing-price availability: at least 95% of
                         trading days across the 3-year window have a valid
                         closing price, AND the stock is tradeable (has a
                         valid price) on the specific entry/exit date this
                         window feeds into. NOT TOPIX membership, NOT
                         ROE/ROCE/PE/PB/PS completeness — those are no
                         longer part of Filter 1.
    Filter 1 Rejected = everything else in the universe (insufficient
                         price coverage, or missing on the entry/exit date).
                         Every universe stock is Pass or Rejected — no
                         third excluded category.
    Filter 2 Pass     = from the Filter 1 Pass pool: ROE>11% OR ROCE>11%,
                         EVERY required year
    Filter 2 Rejected = passed Filter 1, but rejected specifically by
                         Filter 2 (Filter 1 Pass MINUS Filter 2 Pass)
    Filter 3 Pass     = from the Filter 2 Pass pool: YEARLY (not pooled)
                         regressions, Beta>0.7 AND Alpha>0 vs >=1 of the
                         28 tracked indices, EVERY required year must pass
    Filter 3 Rejected = passed Filter 2, but rejected specifically by
                         Filter 3 (Filter 2 Pass MINUS Filter 3 Pass)
    Filter 4 Pass     = from the Filter 3 Pass pool: cheapest 50% by
                         composite percentile rank of PE + PB + PS, using
                         the most recent year's data
    Filter 4 Rejected = passed Filter 3, but is in the more expensive half
                         on the Filter 4 composite ranking (Filter 3 Pass
                         MINUS Filter 4 Pass)

NOTE ON RECONCILIATION: because Filter 1 no longer checks TOPIX membership,
Filter 1 Pass + Rejected will always sum to the FULL universe count, while
TOPIX EW (still restricted to genuine TOPIX members, on purpose — it's
meant to represent the real index) will generally be a smaller number.
These two are no longer expected to add up to the same total — that's an
intentional consequence of decoupling Filter 1 from membership, not a bug.

TOPIX and TOPIX EW are computed ONCE and reused across all 3 sheets
(they don't depend on the filter stage).

Same two-period compounding schedule as the rest of this project, applied
identically to every group on every sheet:
    Buy   1 Apr 2024, equal-weight Rs 1,00,000.
    Sell  1 Apr 2025 (Period 1 ends).
    Rebuy 1 Apr 2025, reinvesting the FULL sale proceeds (compounding).
    Sell  1 Apr 2026 (Period 2 ends).

Output: one Excel file, summary-only (no Daily Values formula blocks —
built specifically for pulling numbers into a deck).

ASSUMPTIONS TO CONFIRM
--------------------------------------------------------------------------
1. File paths below match your topix/ and data_csv/ folder layout.
2. Needs the 28 index/ETF price CSVs in data_csv/*_prices.csv for the
   Filter 3 Alpha/Beta regressions.
3. Filter 2 threshold is fixed at 11% (the confirmed correct threshold).
4. This script has NOT been run against your real data in this session —
   run it locally and check the printed diagnostics before trusting output.
"""

import os
import sys
import numpy as np
import pandas as pd
from scipy import stats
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
PRICES_FILE = os.path.join(TOPIX_DIR, "02_daily_prices_adjusted.csv")

TOPIX_INDEX_PRICE_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")
TOPIX_INDEX_DATE_COL = "Date"
TOPIX_INDEX_CLOSE_COL = "Adj Close"
INDEX_PRICE_DIR = os.path.join(BASE_DIR, "data_csv")

MIN_OVERLAPPING_DAYS = 30
BETA_THRESHOLD = 0.7
ALPHA_THRESHOLD = 0.0
FILTER2_THRESHOLD = 0.11

YEARS_BY_ENTRY = {2024: [2021, 2022, 2023], 2025: [2022, 2023, 2024]}

ENTRY_1 = pd.Timestamp("2024-04-01")
MID = pd.Timestamp("2025-04-01")
EXIT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252
OUTLIER_DAILY_RETURN_THRESHOLD = 0.15

OUT_FILE = os.path.join(TOPIXIMP_DIR, "ppt_summary_combined.xlsx")
GROUP_ORDER = ["TOPIX", "TOPIX EW", "Filter Pass", "Filter Rejected"]


# ---------------------------------------------------------------------------
# Filter derivation chain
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


FILTER1_COVERAGE_THRESHOLD = 0.95   # fraction of trading days in the 3-year window that must have a valid close


def derive_filter1_pass_reject(universe_codes, prices, years, entry_date, exit_date,
                                 coverage_threshold=FILTER1_COVERAGE_THRESHOLD):
    """Filter 1 = simply the availability of closing prices for the past 3
    years, nothing about TOPIX membership or ROE/ROCE/PE/PB/PS completeness.

    A stock PASSES if:
      1. It has a valid (non-null) closing price on at least
         `coverage_threshold` (default 95%) of the trading days across the
         full 3-year window (years[0]-01-01 to years[-1]-12-31) — this is
         the actual "existed with real price history" check.
      2. It also has a valid closing price on the specific entry_date AND
         exit_date this window feeds into — otherwise it isn't actually
         tradeable in the backtest even if its historical coverage looks
         fine (e.g. delisted right before the entry date).

    Returns (passing, rejected) — every universe stock is one or the
    other, no third "not applicable" category (unlike the old
    membership-based definition)."""
    window_start = pd.Timestamp(f"{years[0]}-01-01")
    window_end = pd.Timestamp(f"{years[-1]}-12-31")
    window = prices[(prices["Date"] >= window_start) & (prices["Date"] <= window_end)]
    total_days = len(window)

    entry_row = prices[prices["Date"] == entry_date]
    exit_row = prices[prices["Date"] == exit_date]

    passing, rejected = [], []
    for code in universe_codes:
        col = f"{code}_Close"
        if col not in prices.columns:
            rejected.append(code)
            continue

        coverage = (window[col].notna().sum() / total_days) if total_days else 0.0
        has_entry = (not entry_row.empty) and entry_row[col].notna().any()
        has_exit = (not exit_row.empty) and exit_row[col].notna().any()

        if coverage >= coverage_threshold and has_entry and has_exit:
            passing.append(code)
        else:
            rejected.append(code)
    return passing, rejected


def _detect_scale_and_normalize(df, cols, label):
    vals = df[cols].values.flatten()
    vals = vals[~pd.isna(vals)]
    if len(vals) == 0:
        return df
    median_abs = np.median(np.abs(vals))
    if median_abs > 1.5:
        print(f"    [scale] {label} looks like raw percent (median |value|={median_abs:.2f}) "
              f"— dividing by 100.")
        df = df.copy()
        df[cols] = df[cols] / 100.0
    return df


def derive_filter2_pass_reject(f1_pass_codes, roe, roce, years, threshold=FILTER2_THRESHOLD):
    roe_cols = [f"ROE_{y}" for y in years]
    roce_cols = [f"ROCE_{y}" for y in years]
    roe_idx = roe.set_index("Code")
    roce_idx = roce.set_index("Code")

    passing, rejected = [], []
    for code in f1_pass_codes:
        if code not in roe_idx.index or code not in roce_idx.index:
            rejected.append(code)
            continue
        roe_ok = (roe_idx.loc[code, roe_cols] > threshold).all()
        roce_ok = (roce_idx.loc[code, roce_cols] > threshold).all()
        if roe_ok or roce_ok:
            passing.append(code)
        else:
            rejected.append(code)
    return passing, rejected


def load_index_prices():
    if not os.path.isdir(INDEX_PRICE_DIR):
        print(f"  WARNING: {INDEX_PRICE_DIR} not found — Filter 3 will pass nothing.")
        return {}
    index_prices = {}
    for fname in os.listdir(INDEX_PRICE_DIR):
        if fname.endswith("_prices.csv"):
            path = os.path.join(INDEX_PRICE_DIR, fname)
            try:
                df = pd.read_csv(path, parse_dates=["Date"])
            except Exception as e:
                print(f"    WARNING: could not read {fname}: {e}")
                continue
            index_prices[fname.replace("_prices.csv", "")] = df
    print(f"  Loaded {len(index_prices)} index price series for Filter 3.")
    return index_prices


def derive_filter3_pass_reject(f2_pass_codes, prices, index_prices, years):
    if not index_prices:
        print("    SKIPPED — no index price data loaded; nothing can pass Filter 3.")
        return [], list(f2_pass_codes)

    def log_returns_by_year(price_series, close_col):
        s = price_series[["Date", close_col]].dropna().sort_values("Date")
        closes, dates = s[close_col].values, s["Date"].dt.date.values
        by_year, prev_close = {}, None
        for d, c in zip(dates, closes):
            if prev_close is not None and prev_close > 0 and c > 0:
                by_year.setdefault(d.year, {})[d] = np.log(c / prev_close)
            prev_close = c
        return by_year

    index_yearly = {}
    for ticker, df in index_prices.items():
        close_col = "Adj Close" if "Adj Close" in df.columns else "Close"
        index_yearly[ticker] = log_returns_by_year(df.sort_values("Date"), close_col)

    passing, rejected = [], []
    for code in f2_pass_codes:
        close_col = f"{code}_Close"
        if close_col not in prices.columns:
            rejected.append(code)
            continue
        stock_yearly = log_returns_by_year(prices, close_col)

        all_years_passed = True
        for year in years:
            stock_ret = stock_yearly.get(year, {})
            if not stock_ret:
                all_years_passed = False
                break
            year_passed = False
            for ticker, idx_yearly_returns in index_yearly.items():
                idx_ret = idx_yearly_returns.get(year, {})
                if not idx_ret:
                    continue
                common_dates = sorted(set(stock_ret) & set(idx_ret))
                if len(common_dates) < MIN_OVERLAPPING_DAYS:
                    continue
                x = np.array([idx_ret[d] for d in common_dates])
                y = np.array([stock_ret[d] for d in common_dates])
                if np.var(x) == 0:
                    continue
                slope, intercept, r_value, p_value, std_err = stats.linregress(x, y)
                if slope > BETA_THRESHOLD and intercept > ALPHA_THRESHOLD:
                    year_passed = True
                    break
            if not year_passed:
                all_years_passed = False
                break
        (passing if all_years_passed else rejected).append(code)
    return passing, rejected


def derive_filter4_pass_reject(f3_pass_codes, pepbps, valuation_year):
    """Filter 4 pass/reject FROM the Filter 3 passing pool: cheapest 50% by
    composite percentile rank of PE + PB + PS, using the most recent year's
    data (valuation_year). Reject here means: passed Filter 3, but is in
    the more expensive half on this composite ranking."""
    pe_col, pb_col, ps_col = f"PE_{valuation_year}", f"PB_{valuation_year}", f"PS_{valuation_year}"
    sub = pepbps[pepbps["Code"].isin(f3_pass_codes)].copy()
    for col in [pe_col, pb_col, ps_col]:
        if col not in sub.columns:
            print(f"    WARNING: column {col} not found — check PEPBPS_FILE schema/year. "
                  f"Filter 4 will pass nothing.")
            return [], list(f3_pass_codes)
    sub = sub.dropna(subset=[pe_col, pb_col, ps_col])

    sub["pe_rank"] = sub[pe_col].rank(pct=True)
    sub["pb_rank"] = sub[pb_col].rank(pct=True)
    sub["ps_rank"] = sub[ps_col].rank(pct=True)
    sub["composite"] = sub[["pe_rank", "pb_rank", "ps_rank"]].mean(axis=1)

    threshold = sub["composite"].median()
    passing = sub[sub["composite"] <= threshold]["Code"].tolist()
    scored_codes = set(sub["Code"])
    rejected = [c for c in f3_pass_codes if c not in passing]   # includes both "too expensive" and "no data"
    return passing, rejected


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


def real_member_codes(universe_codes, membership, years):
    """Same Stage A check Filter 1 uses: real TOPIX member EVERY year of
    the window. Used to restrict TOPIX EW to genuine constituents only,
    so its stock count reconciles exactly with Filter Pass + Filter
    Rejected (both of which are already restricted to real members)."""
    mem_cols = [f"TOPIX_{y}" for y in years]
    missing_mem_cols = [c for c in mem_cols if c not in membership.columns]
    if missing_mem_cols:
        print(f"    WARNING: membership file missing columns {missing_mem_cols} — "
              f"cannot restrict to real members, returning full universe unfiltered.")
        return list(universe_codes)
    mem_idx = membership.set_index("Code") if "Code" in membership.columns else None
    if mem_idx is None:
        return list(universe_codes)

    members = []
    for code in universe_codes:
        if code not in mem_idx.index:
            continue
        if all(_is_member_value(mem_idx.loc[code, col]) for col in mem_cols):
            members.append(code)
    return members


# ---------------------------------------------------------------------------
# Simulation
# ---------------------------------------------------------------------------
def simulate_equal_weight(codes, prices, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols]
    if window.empty:
        raise ValueError(f"No trading days found between {entry_date.date()} and {exit_date.date()}.")

    entry_row = window.iloc[0]
    # A stock can have SOME data in the window but still be missing specifically
    # on the entry date — dropna(how="all") on the whole window doesn't catch
    # that. If left in, it still counts toward the capital-split divisor
    # (capital / N) but can never actually receive its share (entry price is
    # NaN -> shares is NaN -> contributes nothing to the daily sum), so that
    # slice of capital silently never gets invested. Must exclude it from N
    # BEFORE splitting capital, not after — otherwise the reported "Initial
    # Capital" comes in under the real input amount (a bug found and fixed:
    # it was showing e.g. Rs 90,517 instead of Rs 1,00,000 for portfolios
    # containing stocks with only partial price history).
    valid_entry_cols = [c for c in close_cols if pd.notna(entry_row[c])]
    excluded = len(close_cols) - len(valid_entry_cols)
    if excluded > 0:
        print(f"    NOTE: {excluded} of {len(codes)} codes have no valid price on the exact "
              f"entry date {entry_date.date()} — excluded from this portfolio's capital split "
              f"so the full {capital:,.0f} still gets fully deployed among the rest.")
    close_cols = valid_entry_cols
    if not close_cols:
        raise ValueError(f"No usable entry-date price data for any of {len(codes)} codes on "
                          f"{entry_date.date()}.")

    entry_prices = entry_row[close_cols]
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


METRIC_ORDER = ["No. of Stocks", "Initial Capital", "Final Capital", "Total Return %", "Annualized Return %",
                "Days Simulated", "Annualized Volatility %", "Downside Volatility %",
                "Max Drawdown %", "Max Drawdown Start", "Max Drawdown Trough",
                "Max Drawdown Recovery", "Accuracy %", "Gain/Loss Ratio",
                "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio"]


# ---------------------------------------------------------------------------
# Sheet writer — reused for all 3 filter sheets
# ---------------------------------------------------------------------------
def write_summary_sheet(wb, sheet_name, series, n_stocks, universe_count=None):
    """series: {group: (s1, s2, full)}. n_stocks: {group: (n1, n2)}."""
    active_groups = [g for g in GROUP_ORDER if g in series]
    ws = wb.create_sheet(sheet_name)
    bold = Font(bold=True)
    section_font = Font(bold=True, size=13)
    center = Alignment(horizontal="center")

    r = 1
    if universe_count is not None:
        ws.cell(row=r, column=1, value=f"Total Universe Stocks: {universe_count}").font = bold
        r += 2

    ws.cell(row=r, column=1, value="CUMULATIVE (FULL PERIOD)").font = section_font
    r += 1
    ws.cell(row=r, column=1, value="Metric")
    for j, group in enumerate(active_groups, start=2):
        ws.cell(row=r, column=j, value=group).font = bold
        ws.cell(row=r, column=j).alignment = center
    r += 1

    full_metrics = {g: compute_metrics(series[g][2]) for g in active_groups}
    for metric in METRIC_ORDER:
        ws.cell(row=r, column=1, value=metric)
        for j, group in enumerate(active_groups, start=2):
            if metric == "No. of Stocks":
                n1, n2 = n_stocks[group]
                val = f"{n1} (P1) / {n2} (P2)" if n1 != n2 else n1
            else:
                val = full_metrics[group].get(metric)
            ws.cell(row=r, column=j, value=val)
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
                if metric == "No. of Stocks":
                    val = n_stocks[group][period_idx]
                else:
                    val = period_metrics[group].get(metric)
                ws.cell(row=r, column=j, value=val)
            r += 1
        r += 1

    ws.column_dimensions["A"].width = 24
    for col_letter in ["B", "C", "D", "E"]:
        ws.column_dimensions[col_letter].width = 18


def build_groups(topix_series, topix_n, ew_series, ew_n, pass_series, pass_n, reject_series, reject_n):
    series, n_stocks = {}, {}
    series["TOPIX"] = topix_series
    n_stocks["TOPIX"] = topix_n
    series["TOPIX EW"] = ew_series
    n_stocks["TOPIX EW"] = ew_n
    if pass_series is not None:
        series["Filter Pass"] = pass_series
        n_stocks["Filter Pass"] = pass_n
    if reject_series is not None:
        series["Filter Rejected"] = reject_series
        n_stocks["Filter Rejected"] = reject_n
    return series, n_stocks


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

    # Still needed for TOPIX EW's own definition (a real, membership-based
    # index benchmark) and for the price-usable check reused there — but
    # NOT for Filter 1 anymore, since Filter 1 no longer checks membership.
    print("\nDetermining price-usable stock lists per period (used by TOPIX EW)...")
    price_usable_p1 = set(usable_codes_for_window(universe_codes, prices, entry_1, mid))
    price_usable_p2 = set(usable_codes_for_window(universe_codes, prices, mid, exit_2))
    print(f"  Period 1: {len(price_usable_p1)} / {len(universe_codes)} universe stocks have usable price data")
    print(f"  Period 2: {len(price_usable_p2)} / {len(universe_codes)} universe stocks have usable price data")

    # --- Filter 1: simply closing-price availability for the past 3 years ---
    # (NOT TOPIX membership, NOT ROE/ROCE/PE/PB/PS completeness — those used
    # to be part of Filter 1's definition; they no longer are.)
    print(f"\nDeriving Filter 1 Pass / Rejected (closing-price availability, "
          f">= {FILTER1_COVERAGE_THRESHOLD*100:.0f}% coverage over the 3-year window)...")
    f1_pass_2024, f1_reject_2024 = derive_filter1_pass_reject(
        universe_codes, prices, YEARS_BY_ENTRY[2024], entry_1, mid)
    f1_pass_2025, f1_reject_2025 = derive_filter1_pass_reject(
        universe_codes, prices, YEARS_BY_ENTRY[2025], mid, exit_2)
    print(f"  2024-entry: {len(f1_pass_2024)} pass, {len(f1_reject_2024)} rejected")
    print(f"  2025-entry: {len(f1_pass_2025)} pass, {len(f1_reject_2025)} rejected")
    print(f"  NOTE: Filter 1 Pass + Rejected = {len(f1_pass_2024)+len(f1_reject_2024)} "
          f"(the full universe, {len(universe_codes)} stocks) — since Filter 1 no longer "
          f"checks TOPIX membership, this total will generally differ from TOPIX EW's "
          f"count below (which IS still restricted to real TOPIX members).")

    # --- Filter 2 ---
    print("\nNormalizing ROE/ROCE scale...")
    all_years = sorted(set(YEARS_BY_ENTRY[2024]) | set(YEARS_BY_ENTRY[2025]))
    roe = _detect_scale_and_normalize(roe, [f"ROE_{y}" for y in all_years if f"ROE_{y}" in roe.columns], "ROE")
    roce = _detect_scale_and_normalize(roce, [f"ROCE_{y}" for y in all_years if f"ROCE_{y}" in roce.columns], "ROCE")

    print(f"\nDeriving Filter 2 Pass / Rejected (threshold={FILTER2_THRESHOLD*100:.0f}%)...")
    f2_pass_2024, f2_reject_2024 = derive_filter2_pass_reject(f1_pass_2024, roe, roce, YEARS_BY_ENTRY[2024])
    f2_pass_2025, f2_reject_2025 = derive_filter2_pass_reject(f1_pass_2025, roe, roce, YEARS_BY_ENTRY[2025])
    print(f"  2024-entry: {len(f2_pass_2024)} pass, {len(f2_reject_2024)} rejected (by Filter 2)")
    print(f"  2025-entry: {len(f2_pass_2025)} pass, {len(f2_reject_2025)} rejected (by Filter 2)")

    # --- Filter 3 ---
    print("\nLoading index prices for Filter 3 Alpha/Beta regressions...")
    index_prices = load_index_prices()

    print("\nDeriving Filter 3 Pass / Rejected (yearly regressions, every year must pass)...")
    f3_pass_2024, f3_reject_2024 = derive_filter3_pass_reject(f2_pass_2024, prices, index_prices, YEARS_BY_ENTRY[2024])
    f3_pass_2025, f3_reject_2025 = derive_filter3_pass_reject(f2_pass_2025, prices, index_prices, YEARS_BY_ENTRY[2025])
    print(f"  2024-entry: {len(f3_pass_2024)} pass, {len(f3_reject_2024)} rejected (by Filter 3)")
    print(f"  2025-entry: {len(f3_pass_2025)} pass, {len(f3_reject_2025)} rejected (by Filter 3)")

    # --- Filter 4 ---
    print("\nDeriving Filter 4 Pass / Rejected (cheapest 50% PE+PB+PS composite)...")
    f4_pass_2024, f4_reject_2024 = derive_filter4_pass_reject(f3_pass_2024, pepbps, YEARS_BY_ENTRY[2024][-1])
    f4_pass_2025, f4_reject_2025 = derive_filter4_pass_reject(f3_pass_2025, pepbps, YEARS_BY_ENTRY[2025][-1])
    print(f"  2024-entry: {len(f4_pass_2024)} pass, {len(f4_reject_2024)} rejected (by Filter 4)")
    print(f"  2025-entry: {len(f4_pass_2025)} pass, {len(f4_reject_2025)} rejected (by Filter 4)")

    # --- TOPIX + TOPIX EW: computed ONCE, reused across all 4 sheets ---
    print("\nDetermining TOPIX EW eligible stock lists per period (real TOPIX members only)...")
    member_codes_p1 = real_member_codes(universe_codes, membership, YEARS_BY_ENTRY[2024])
    member_codes_p2 = real_member_codes(universe_codes, membership, YEARS_BY_ENTRY[2025])
    ew_codes_p1 = sorted(set(member_codes_p1) & price_usable_p1)
    ew_codes_p2 = sorted(set(member_codes_p2) & price_usable_p2)
    print(f"  Period 1: {len(member_codes_p1)} real members, {len(price_usable_p1)} price-usable, "
          f"{len(ew_codes_p1)} both (TOPIX EW pool)")
    print(f"  Period 2: {len(member_codes_p2)} real members, {len(price_usable_p2)} price-usable, "
          f"{len(ew_codes_p2)} both (TOPIX EW pool)")

    print("\nSimulating TOPIX (weighted) once...")
    topix_series = two_period_compounding(
        lambda: simulate_topix_index_weighted(entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_topix_index_weighted(mid, exit_2, capital),
    )
    topix_n = ("N/A (Index)", "N/A (Index)")

    print("Simulating TOPIX EW (all constituents) once...")
    ew_series = two_period_compounding(
        lambda: simulate_equal_weight(ew_codes_p1, prices, entry_1, mid, INITIAL_CAPITAL),
        lambda capital: simulate_equal_weight(ew_codes_p2, prices, mid, exit_2, capital),
    )
    ew_n = (len(ew_codes_p1), len(ew_codes_p2))

    # --- Simulate each filter's Pass/Reject, write its sheet ---
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    filter_specs = [
        ("Filter 1", f1_pass_2024, f1_pass_2025, f1_reject_2024, f1_reject_2025),
        ("Filter 2", f2_pass_2024, f2_pass_2025, f2_reject_2024, f2_reject_2025),
        ("Filter 3", f3_pass_2024, f3_pass_2025, f3_reject_2024, f3_reject_2025),
        ("Filter 4", f4_pass_2024, f4_pass_2025, f4_reject_2024, f4_reject_2025),
    ]

    for sheet_name, pass_2024, pass_2025, reject_2024, reject_2025 in filter_specs:
        print(f"\nSimulating {sheet_name}...")
        pass_series = pass_n = None
        if pass_2024 and pass_2025:
            pass_series = two_period_compounding(
                lambda p24=pass_2024: simulate_equal_weight(p24, prices, entry_1, mid, INITIAL_CAPITAL),
                lambda capital, p25=pass_2025: simulate_equal_weight(p25, prices, mid, exit_2, capital),
            )
            pass_n = (len(pass_2024), len(pass_2025))
        else:
            print(f"  SKIPPING {sheet_name} Pass — 0 stocks in one or both entry years.")

        reject_series = reject_n = None
        if reject_2024 and reject_2025:
            reject_series = two_period_compounding(
                lambda r24=reject_2024: simulate_equal_weight(r24, prices, entry_1, mid, INITIAL_CAPITAL),
                lambda capital, r25=reject_2025: simulate_equal_weight(r25, prices, mid, exit_2, capital),
            )
            reject_n = (len(reject_2024), len(reject_2025))
        else:
            print(f"  SKIPPING {sheet_name} Rejected — 0 stocks in one or both entry years.")

        series, n_stocks = build_groups(topix_series, topix_n, ew_series, ew_n,
                                          pass_series, pass_n, reject_series, reject_n)
        if len(series) <= 2:   # only TOPIX + TOPIX EW, nothing filter-specific to show
            print(f"  SKIPPING {sheet_name} sheet entirely — no Pass or Rejected data available.")
            continue
        write_summary_sheet(wb, sheet_name, series, n_stocks, universe_count=len(universe_codes))
        print(f"  {sheet_name} sheet written.")

    if len(wb.sheetnames) == 0:
        print("\nERROR: no sheets were written — check the pass/reject counts above.")
        sys.exit(1)

    os.makedirs(TOPIXIMP_DIR, exist_ok=True)
    wb.save(OUT_FILE)
    print(f"\nSaved: {OUT_FILE}")
    print(f"Sheets: {wb.sheetnames}")


if __name__ == "__main__":
    main()