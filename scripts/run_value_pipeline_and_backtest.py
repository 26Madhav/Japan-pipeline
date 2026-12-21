"""
Japan Value Strategy — end-to-end pipeline check.

Runs Filter 1 -> Filter 4 (Value strategy, per the project handoff spec)
TWICE to produce both funnel diagrams:
    - 2021-23 window (valuation year 2023) -- this one also feeds the backtest
    - 2022-24 window (valuation year 2024) -- diagram/reference only

Then, for the 2021-23 funnel, backtests EACH FILTER STAGE'S stock list
(Filter 1, Filter 2, Filter 3, Filter 4) as its own equal-weight ₹1,00,000
portfolio over the FULL PERIOD as ONE continuous buy-and-hold (no split
checkpoints), against a TOPIX benchmark built from the ACTUAL TOPIX index
daily price series (not an equal-weight basket of constituent stocks).

Writes ONE output file: backtest_report.xlsx with three sheets:
    Funnel        - both year-window diagrams (stage/kept/rejected counts)
    Daily Values  - one Value/Return/Peak/Drawdown block per portfolio
    Summary       - full metrics table, one column per portfolio

ASSUMPTIONS THAT NEED YOUR CONFIRMATION BEFORE TRUSTING THE OUTPUT
--------------------------------------------------------------------------
1. File paths below (BASE_DIR and the topix/imp file names) match your
   actual japan_pipeline/ folder layout as described in the handoff doc.
   Adjust BASE_DIR and the *_FILE constants if your layout differs.
2. Filter 3 (Alpha/Beta) needs the 28 Yahoo Finance index price CSVs
   (data_csv/*_prices.csv). If that folder/naming differs from
   fetch_yahoo_indices.py's output, INDEX_PRICE_DIR / INDEX_LIST_FILE
   need updating.
3. Entry date = first trading day on/after 2024-04-01. Exit = first
   trading day on/after 2026-04-01. Single continuous buy-and-hold over
   the full period, no split-checkpoint rebuy.
4. TOPIX_INDEX_PRICE_FILE must point at your actual TOPIX index daily
   price file (not a constituent list) — see the CONFIG section.
5. This script has NOT been run against your real data in this session
   (no data files were available here) — run it yourself and check the
   printed diagnostics at each stage before trusting the final numbers.
"""

import os
import sys
import ast
import numpy as np
import pandas as pd
from scipy.optimize import minimize
from scipy import stats
import openpyxl
from openpyxl.styles import Font
from openpyxl.comments import Comment

# ---------------------------------------------------------------------------
# CONFIG — adjust these to match your actual folder layout
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# ^ this script lives in japan_pipeline/scripts/, so BASE_DIR resolves to
#   japan_pipeline/ regardless of which folder you run it from.
#   If you move this script elsewhere, set BASE_DIR to an absolute path instead, e.g.:
#   BASE_DIR = r"C:\Users\Ved Bajaj\Downloads\japan_pipeline"

TOPIX_DIR = os.path.join(BASE_DIR, "topix")
UNIVERSE_FILE      = os.path.join(TOPIX_DIR, "01_topix_universe.csv")
PRICES_FILE        = os.path.join(TOPIX_DIR, "02_daily_prices_wide.csv")
ROE_FILE           = os.path.join(TOPIX_DIR, "03_roe_all_years.csv")
ROCE_FILE          = os.path.join(TOPIX_DIR, "04_roce_all_years.csv")
PEPBPS_FILE        = os.path.join(TOPIX_DIR, "05_pe_pb_ps_all_years.csv")
MEMBERSHIP_FILE    = os.path.join(TOPIX_DIR, "00_topix_membership_yearwise.csv")

IMP_DIR = os.path.join(BASE_DIR, "imp")
INDEX_LIST_FILE = os.path.join(IMP_DIR, "06_index_list.csv")
INDEX_PRICE_DIR = os.path.join(BASE_DIR, "data_csv")   # <ticker>_prices.csv files

# TOPIX INDEX benchmark (not an equal-weight basket of constituents) — adjust
# this path/column to whichever file holds your actual TOPIX daily price data.
# Per the handoff doc, direct ^TOPX failed on Yahoo; 1306.T (TOPIX ETF) is the
# usual proxy — change this if you have a different/official TOPIX price file.
TOPIX_INDEX_PRICE_FILE = os.path.join(BASE_DIR, "data_csv", "topix_etf_1306_prices.csv")
TOPIX_INDEX_DATE_COL = "Date"
TOPIX_INDEX_CLOSE_COL = "Adj Close"   # falls back to "Close" if not present

OUT_DIR = os.path.join(BASE_DIR, "topiximp")
OUT_FILE = os.path.join(OUT_DIR, "backtest_report.xlsx")

FILTER_YEARS = [2021, 2022, 2023]     # only 3 clean years available (see handoff Sec 7.1)
PROFITABILITY_THRESHOLD = 0.11        # Filter 2: ROE or ROCE > 11%
BETA_THRESHOLD = 0.7
ALPHA_THRESHOLD = 0.0

ENTRY_DATE = pd.Timestamp("2024-04-01")
CHECKPOINT_1 = pd.Timestamp("2025-04-01")
CHECKPOINT_2 = pd.Timestamp("2026-04-01")

INITIAL_CAPITAL = 100000.0
N_SELECT = 10
CORR_CAP = 0.7
W_MAX = 0.30
LOOKBACK_DAYS = 252   # trading days before entry date, for the selection step

TRADING_DAYS_PER_YEAR = 252


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------
def load_data():
    print("Loading TOPIX universe and factor files...")
    universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
    prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"])
    roe = pd.read_csv(ROE_FILE, dtype={"Code": str})
    roce = pd.read_csv(ROCE_FILE, dtype={"Code": str})
    pepbps = pd.read_csv(PEPBPS_FILE, dtype={"Code": str})
    membership = pd.read_csv(MEMBERSHIP_FILE, dtype={"Code": str})
    print(f"  Universe: {len(universe)} stocks | Prices: {prices.shape} | "
          f"ROE rows: {len(roe)} | ROCE rows: {len(roce)} | PE/PB/PS rows: {len(pepbps)}")
    return universe, prices, roe, roce, pepbps, membership


def load_index_prices():
    """Load whichever of the 28 Yahoo index price CSVs are present, keyed by ticker."""
    if not os.path.isdir(INDEX_PRICE_DIR):
        print(f"  WARNING: {INDEX_PRICE_DIR} not found — Filter 3 will be skipped/empty.")
        return {}
    index_prices = {}
    for fname in os.listdir(INDEX_PRICE_DIR):
        if fname.endswith("_prices.csv"):
            path = os.path.join(INDEX_PRICE_DIR, fname)
            df = pd.read_csv(path, parse_dates=["Date"])
            ticker = fname.replace("_prices.csv", "")
            index_prices[ticker] = df
    print(f"  Loaded {len(index_prices)} index price series for Filter 3.")
    return index_prices


# ---------------------------------------------------------------------------
# Filter 1 — Data Quality: real TOPIX member 2021-2023 AND complete factor data
# ---------------------------------------------------------------------------
def _is_member_value(v):
    """Handle whatever truthy encoding the membership file uses (bool, 1/0, Y/N, TRUE/FALSE)."""
    if pd.isna(v):
        return False
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, (int, float, np.integer, np.floating)):
        return v == 1
    s = str(v).strip().upper()
    return s in ("Y", "YES", "TRUE", "1")


def filter1(universe, membership, roe, roce, pepbps, years=None):
    years = years or FILTER_YEARS
    print(f"\n--- Filter 1: Data Quality ({years}) ---")

    mem_cols = [f"TOPIX_{y}" for y in years]
    missing_mem_cols = [c for c in mem_cols if c not in membership.columns]
    if missing_mem_cols:
        print(f"  WARNING: membership file missing columns {missing_mem_cols} — check MEMBERSHIP_FILE.")
        stage_a_codes = set(universe["Code"])
    else:
        is_member_all_years = membership[mem_cols].apply(lambda col: col.map(_is_member_value)).all(axis=1)
        stage_a_codes = set(membership.loc[is_member_all_years, "Code"])
    print(f"  Stage A (real TOPIX member all of {years}): {len(stage_a_codes)} stocks")

    roe_cols = [f"ROE_{y}" for y in years]
    roce_cols = [f"ROCE_{y}" for y in years]
    pe_cols = [f"PE_{y}" for y in years]
    pb_cols = [f"PB_{y}" for y in years]
    ps_cols = [f"PS_{y}" for y in years]

    roe_idx = roe.set_index("Code")
    roce_idx = roce.set_index("Code")
    pepbps_idx = pepbps.set_index("Code")

    stage_b_codes = []
    for code in stage_a_codes:
        if code not in roe_idx.index or code not in roce_idx.index or code not in pepbps_idx.index:
            continue
        roe_complete = roe_idx.loc[code, roe_cols].notna().all()
        roce_complete = roce_idx.loc[code, roce_cols].notna().all()
        pepbps_complete = pepbps_idx.loc[code, pe_cols + pb_cols + ps_cols].notna().all()
        if roe_complete and roce_complete and pepbps_complete:
            stage_b_codes.append(code)

    print(f"  Stage B (complete ROE/ROCE/PE/PB/PS for {years}): {len(stage_b_codes)} stocks")
    return stage_b_codes


# ---------------------------------------------------------------------------
# Filter 2 — Profitability: ROE>15% OR ROCE>15%, EVERY year independently
# ---------------------------------------------------------------------------
def _detect_scale_and_normalize(df, cols):
    """ROE/ROCE may be stored as fractions (0.15) or raw percent (15.0).
    Detect via median absolute value and normalize to fraction form."""
    vals = df[cols].values.flatten()
    vals = vals[~pd.isna(vals)]
    if len(vals) == 0:
        return df
    median_abs = np.median(np.abs(vals))
    if median_abs > 1.5:   # almost certainly stored as raw percent (e.g. 15.0, not 0.15)
        print(f"    [scale] {cols[0].split('_')[0]} looks like raw percent (median |value|={median_abs:.2f}) — dividing by 100.")
        df = df.copy()
        df[cols] = df[cols] / 100.0
    return df


def filter2(codes, roe, roce, years=None):
    years = years or FILTER_YEARS
    print(f"\n--- Filter 2: Profitability (every-year, OR) ({years}) ---")
    passed = []
    roe_cols = [f"ROE_{y}" for y in years]
    roce_cols = [f"ROCE_{y}" for y in years]
    roe = _detect_scale_and_normalize(roe, roe_cols)
    roce = _detect_scale_and_normalize(roce, roce_cols)
    roe_idx = roe.set_index("Code")
    roce_idx = roce.set_index("Code")
    for code in codes:
        if code not in roe_idx.index or code not in roce_idx.index:
            continue
        roe_vals = roe_idx.loc[code, roe_cols]
        roce_vals = roce_idx.loc[code, roce_cols]
        roe_ok = (roe_vals > PROFITABILITY_THRESHOLD).all()
        roce_ok = (roce_vals > PROFITABILITY_THRESHOLD).all()
        if roe_ok or roce_ok:   # OR between two "every-year" checks, per handoff Sec 1.2
            passed.append(code)
    print(f"  Passed: {len(passed)} / {len(codes)} stocks")
    return passed


# ---------------------------------------------------------------------------
# Filter 3 — Alpha/Beta: ONE pooled regression per stock-index pair, all years
# ---------------------------------------------------------------------------
MIN_OVERLAPPING_DAYS = 30   # per topiximp_filter3.py


def filter3(codes, prices, index_prices, years=None):
    """Matches topiximp_filter3.py exactly: YEARLY (not pooled) log-return
    regressions, one per stock x year x index. A stock passes a given year
    if Beta>0.7 AND Alpha>0 against AT LEAST ONE index that year. The stock
    passes Filter 3 overall only if it passes EVERY required year
    independently (not one combined/pooled regression across years)."""
    years = years or FILTER_YEARS
    print(f"\n--- Filter 3: Alpha/Beta screen (YEARLY regressions, every year) ({years}) ---")
    if not index_prices:
        print("  SKIPPED — no index price data loaded. Returning input unchanged.")
        return codes

    def log_returns_by_year(price_series, close_col):
        """price_series: DataFrame with Date + close_col, sorted by Date.
        Returns {year: {date: log_return}}."""
        s = price_series[["Date", close_col]].dropna().sort_values("Date")
        closes = s[close_col].values
        dates = s["Date"].dt.date.values
        by_year = {}
        prev_close = None
        prev_year = None
        for d, c in zip(dates, closes):
            y = d.year
            if prev_close is not None and prev_close > 0 and c > 0:
                lr = np.log(c / prev_close)
                by_year.setdefault(y, {})[d] = lr
            prev_close = c
        return by_year

    # Precompute index log-returns-by-year once (reused across all stocks)
    index_yearly = {}
    for ticker, df in index_prices.items():
        close_col = "Adj Close" if "Adj Close" in df.columns else "Close"
        index_yearly[ticker] = log_returns_by_year(df.sort_values("Date"), close_col)

    passed = []
    for code in codes:
        close_col = f"{code}_Close"
        if close_col not in prices.columns:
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
                beta, alpha = slope, intercept
                if beta > BETA_THRESHOLD and alpha > ALPHA_THRESHOLD:
                    year_passed = True
                    break   # one qualifying index is enough for this year

            if not year_passed:
                all_years_passed = False
                break   # this stock fails Filter 3 — one bad year is enough to reject

        if all_years_passed:
            passed.append(code)

    print(f"  Passed: {len(passed)} / {len(codes)} stocks")
    return passed


# ---------------------------------------------------------------------------
# Filter 4 — Cheapness: top 50% by composite PE+PB+PS percentile rank
# ---------------------------------------------------------------------------
def filter4(codes, pepbps, year=2023):
    print("\n--- Filter 4: Cheapness (top 50% composite PE+PB+PS) ---")
    year_col_pe = f"PE_{year}"
    year_col_pb = f"PB_{year}"
    year_col_ps = f"PS_{year}"

    sub = pepbps[pepbps["Code"].isin(codes)].copy()
    for col in [year_col_pe, year_col_pb, year_col_ps]:
        if col not in sub.columns:
            print(f"  WARNING: column {col} not found — check PEPBPS_FILE schema/year.")
            return codes
    sub = sub.dropna(subset=[year_col_pe, year_col_pb, year_col_ps])

    sub["pe_rank"] = sub[year_col_pe].rank(pct=True)
    sub["pb_rank"] = sub[year_col_pb].rank(pct=True)
    sub["ps_rank"] = sub[year_col_ps].rank(pct=True)
    sub["composite"] = sub[["pe_rank", "pb_rank", "ps_rank"]].mean(axis=1)

    threshold = sub["composite"].median()
    passed = sub[sub["composite"] <= threshold]["Code"].tolist()
    print(f"  Passed (cheapest half): {len(passed)} / {len(sub)} stocks with complete data")
    return passed


# ---------------------------------------------------------------------------
# Funnel runner — runs Filter 1->4 for one year window, returns counts + codes
# at every stage (used for both the flow-chart diagrams and per-stage backtests)
# ---------------------------------------------------------------------------
def run_funnel(universe, membership, roe, roce, pepbps, prices, index_prices, years, valuation_year, label):
    print(f"\n{'='*70}\nFUNNEL: {label}  (years={years}, valuation_year={valuation_year})\n{'='*70}")
    start_codes = list(universe["Code"])
    f1 = filter1(universe, membership, roe, roce, pepbps, years=years)
    f2 = filter2(f1, roe, roce, years=years)
    f3 = filter3(f2, prices, index_prices, years=years)
    f4 = filter4(f3, pepbps, year=valuation_year)

    funnel = {
        "label": label,
        "years": years,
        "valuation_year": valuation_year,
        "stages": [
            ("TOPIX Index Universe", start_codes),
            ("Filter 1 (3yr data avail)", f1),
            ("Filter 2 (Profitability)", f2),
            ("Filter 3 (Alpha/Beta)", f3),
            ("Filter 4 (Valuation)", f4),
        ],
    }
    print(f"\nFunnel summary — {label}:")
    prev_n = None
    for stage_name, codes in funnel["stages"]:
        n = len(codes)
        reject_str = f"  (reject {prev_n - n})" if prev_n is not None else ""
        print(f"  {stage_name:30s} {n:6d} stocks{reject_str}")
        prev_n = n
    return funnel


def save_funnel_summary(funnel, out_path):
    with open(out_path, "w") as f:
        f.write(f"Funnel: {funnel['label']}  (years={funnel['years']}, "
                 f"valuation_year={funnel['valuation_year']})\n\n")
        prev_n = None
        for stage_name, codes in funnel["stages"]:
            n = len(codes)
            reject_str = f"  (reject {prev_n - n})" if prev_n is not None else ""
            f.write(f"{stage_name:30s} {n:6d} stocks{reject_str}\n")
            prev_n = n
    print(f"  Saved funnel summary: {out_path}")



def select_top_n(codes, prices, entry_date, n=N_SELECT, corr_cap=CORR_CAP, w_max=W_MAX):
    print(f"\n--- Selecting best {n} of {len(codes)} Filter-4 stocks (Sharpe + correlation cap) ---")
    window_start = entry_date - pd.Timedelta(days=int(LOOKBACK_DAYS * 1.5))
    window = prices[(prices["Date"] >= window_start) & (prices["Date"] < entry_date)].sort_values("Date")

    close_cols = {code: f"{code}_Close" for code in codes if f"{code}_Close" in window.columns}
    missing = set(codes) - set(close_cols.keys())
    if missing:
        print(f"  WARNING: {len(missing)} stocks missing price columns, excluded from selection.")

    ret_df = window[list(close_cols.values())].pct_change().dropna()
    ret_df.columns = list(close_cols.keys())
    ret_df = ret_df.tail(LOOKBACK_DAYS)

    if ret_df.shape[1] < n:
        print(f"  WARNING: only {ret_df.shape[1]} stocks have enough price history — "
              f"returning all of them, selection step skipped.")
        return list(ret_df.columns)

    mu = ret_df.mean() * TRADING_DAYS_PER_YEAR
    cov = ret_df.cov() * TRADING_DAYS_PER_YEAR
    tickers = list(ret_df.columns)
    n_assets = len(tickers)

    def neg_sharpe(w):
        port_ret = w @ mu.values
        port_vol = np.sqrt(w @ cov.values @ w)
        return -port_ret / port_vol if port_vol > 0 else 1e6

    w_cap = w_max if w_max * n_assets >= 1 else 1.0 / n_assets
    if w_cap != w_max:
        print(f"  NOTE: w_max={w_max} too tight for {n_assets} assets, auto-relaxed to {w_cap:.4f}")

    constraints = [{"type": "eq", "fun": lambda w: np.sum(w) - 1}]
    bounds = [(0, w_cap)] * n_assets
    w0 = np.ones(n_assets) / n_assets

    result = minimize(neg_sharpe, w0, method="SLSQP", bounds=bounds, constraints=constraints)
    weights = pd.Series(result.x, index=tickers).sort_values(ascending=False)

    corr = ret_df.corr()
    selected = []
    for ticker in weights.index:
        if len(selected) >= n:
            break
        if all(abs(corr.loc[ticker, s]) <= corr_cap for s in selected):
            selected.append(ticker)

    if len(selected) < n:
        print(f"  WARNING: only {len(selected)} stocks passed the {corr_cap} correlation cap; "
              f"filling remainder by weight rank regardless of correlation.")
        for ticker in weights.index:
            if len(selected) >= n:
                break
            if ticker not in selected:
                selected.append(ticker)

    codes_selected = [t.replace("_Close", "") for t in selected]
    print(f"  Selected: {codes_selected}")
    return codes_selected


# ---------------------------------------------------------------------------
# Backtest — equal-weight both portfolios, same price source, same schedule
# ---------------------------------------------------------------------------
def first_trading_day_on_or_after(dates, target):
    valid = dates[dates >= target]
    return valid.min() if len(valid) else None


def simulate_equal_weight(codes, prices, entry_date, exit_date, capital):
    close_cols = [f"{c}_Close" for c in codes if f"{c}_Close" in prices.columns]
    window = prices[(prices["Date"] >= entry_date) & (prices["Date"] <= exit_date)].sort_values("Date")
    window = window[["Date"] + close_cols].dropna(axis=1, how="all")
    close_cols = [c for c in close_cols if c in window.columns]

    entry_prices = window.iloc[0][close_cols]
    shares = (capital / len(close_cols)) / entry_prices
    portfolio_value = (window[close_cols].ffill() * shares).sum(axis=1)
    portfolio_value.index = window["Date"]
    return portfolio_value


def simulate_topix_index(entry_date, exit_date, capital):
    """Benchmark = capital invested directly in the TOPIX index price series
    (e.g. 1306.T), NOT an equal-weight basket of constituent stocks."""
    df = pd.read_csv(TOPIX_INDEX_PRICE_FILE, parse_dates=[TOPIX_INDEX_DATE_COL])
    close_col = TOPIX_INDEX_CLOSE_COL if TOPIX_INDEX_CLOSE_COL in df.columns else "Close"
    df = df[(df[TOPIX_INDEX_DATE_COL] >= entry_date) & (df[TOPIX_INDEX_DATE_COL] <= exit_date)]
    df = df.sort_values(TOPIX_INDEX_DATE_COL).dropna(subset=[close_col])

    entry_price = df.iloc[0][close_col]
    units = capital / entry_price
    portfolio_value = df[close_col] * units
    portfolio_value.index = df[TOPIX_INDEX_DATE_COL]
    return portfolio_value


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
# Excel output — single file: Funnel sheet (both windows) + Daily Values
# (blue data / black formulas) + Summary, generic for any number of portfolios
# ---------------------------------------------------------------------------
def write_excel_report(portfolio_results, funnels, out_path):
    """portfolio_results: dict {label: results_dict from compute_metrics()}
    funnels: list of funnel dicts from run_funnel(), for the Funnel sheet."""
    print(f"\n--- Writing {out_path} ---")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb = openpyxl.Workbook()
    blue = Font(color="0000FF")
    black = Font(color="000000")

    # --- Funnel sheet: both year-window diagrams, as tables ---
    fs = wb.active
    fs.title = "Funnel"
    r = 1
    for funnel in funnels:
        fs.cell(row=r, column=1,
                value=f"{funnel['label']}  (years={funnel['years']}, valuation_year={funnel['valuation_year']})").font = Font(bold=True)
        r += 1
        fs.cell(row=r, column=1, value="Stage")
        fs.cell(row=r, column=2, value="Stocks Kept")
        fs.cell(row=r, column=3, value="Rejected (vs prior stage)")
        r += 1
        prev_n = None
        for stage_name, codes in funnel["stages"]:
            n = len(codes)
            fs.cell(row=r, column=1, value=stage_name)
            fs.cell(row=r, column=2, value=n)
            fs.cell(row=r, column=3, value=(prev_n - n) if prev_n is not None else None)
            prev_n = n
            r += 1
        r += 2  # blank rows between funnels

    # --- Daily Values sheet: one Value/Return/Peak/Drawdown block per portfolio ---
    dv = wb.create_sheet("Daily Values")
    labels = list(portfolio_results.keys())
    all_dates = None
    for label in labels:
        idx = portfolio_results[label]["series"].index
        all_dates = idx if all_dates is None else all_dates.union(idx)
    all_dates = all_dates.sort_values()

    dv.cell(row=1, column=1, value="Date")
    col_map = {}   # label -> (value_col, return_col, peak_col, dd_col)
    col = 2
    for label in labels:
        dv.cell(row=1, column=col, value=f"{label}: Value")
        dv.cell(row=1, column=col + 1, value=f"{label}: Daily Return")
        dv.cell(row=1, column=col + 2, value=f"{label}: Running Peak")
        dv.cell(row=1, column=col + 3, value=f"{label}: Drawdown %")
        col_map[label] = (col, col + 1, col + 2, col + 3)
        col += 4

    for i, d in enumerate(all_dates, start=2):
        dv.cell(row=i, column=1, value=d.strftime("%Y-%m-%d"))
        for label in labels:
            vcol, rcol, pcol, dcol = col_map[label]
            v = portfolio_results[label]["series"].get(d, None)
            c = dv.cell(row=i, column=vcol, value=float(v) if v is not None else None)
            c.font = blue
            v_letter = openpyxl.utils.get_column_letter(vcol)
            r_letter = openpyxl.utils.get_column_letter(rcol)
            p_letter = openpyxl.utils.get_column_letter(pcol)
            d_letter = openpyxl.utils.get_column_letter(dcol)
            if i > 2:
                dv.cell(row=i, column=rcol,
                        value=f"=IFERROR({v_letter}{i}/{v_letter}{i-1}-1,\"\")").font = black
                dv.cell(row=i, column=pcol,
                        value=f"=MAX({p_letter}{i-1},{v_letter}{i})").font = black
                dv.cell(row=i, column=dcol,
                        value=f"=IFERROR(({v_letter}{i}-{p_letter}{i})/{p_letter}{i},\"\")").font = black
            else:
                dv.cell(row=i, column=pcol, value=f"={v_letter}{i}").font = black

    last_row = len(all_dates) + 1

    # --- Summary sheet: one column per portfolio ---
    ws = wb.create_sheet("Summary")
    ws.cell(row=1, column=1, value="Metric")
    for j, label in enumerate(labels):
        ws.cell(row=1, column=2 + j, value=label)

    note = ("Computed in Python — a robust single Excel formula for this needs a fragile "
             "multi-condition lookup; see project handoff Sec 6.3.")

    r = 2
    row_labels = ["Initial Capital", "Final Capital", "Total Return %", "Days Simulated",
                  "Annualized Volatility %", "Accuracy %", "Max Drawdown %"]
    for label_row in row_labels:
        ws.cell(row=r, column=1, value=label_row)
        for j, label in enumerate(labels):
            vcol, rcol, pcol, dcol = col_map[label]
            v_letter = openpyxl.utils.get_column_letter(vcol)
            r_letter = openpyxl.utils.get_column_letter(rcol)
            d_letter = openpyxl.utils.get_column_letter(dcol)
            if label_row == "Initial Capital":
                f = f"='Daily Values'!{v_letter}2"
            elif label_row == "Final Capital":
                f = f"='Daily Values'!{v_letter}{last_row}"
            elif label_row == "Total Return %":
                f = f"=('Daily Values'!{v_letter}{last_row}/'Daily Values'!{v_letter}2-1)*100"
            elif label_row == "Days Simulated":
                f = f"={last_row}-2"
            elif label_row == "Annualized Volatility %":
                f = f"=STDEVP('Daily Values'!{r_letter}3:{r_letter}{last_row})*SQRT(252)*100"
            elif label_row == "Accuracy %":
                f = (f"=COUNTIF('Daily Values'!{r_letter}3:{r_letter}{last_row},\">0\")"
                     f"/COUNT('Daily Values'!{r_letter}3:{r_letter}{last_row})*100")
            elif label_row == "Max Drawdown %":
                f = f"=MIN('Daily Values'!{d_letter}3:{d_letter}{last_row})*100"
            c = ws.cell(row=r, column=2 + j, value=f)
            c.font = black
        r += 1

    # Python-computed values (dates + ratios needing Python-side drawdown dates)
    python_rows = [
        ("Max Drawdown Start", "peak_date"),
        ("Max Drawdown Trough", "trough_date"),
        ("Max Drawdown Recovery", "recovery_date"),
        ("Gain/Loss Ratio", "gain_loss"),
        ("Calmar Ratio", "calmar"),
        ("Sharpe Ratio", "sharpe"),
        ("Sortino Ratio", "sortino"),
        ("Annualized Return %", "ann_return"),
    ]
    for label_row, key in python_rows:
        ws.cell(row=r, column=1, value=label_row)
        for j, label in enumerate(labels):
            val = portfolio_results[label][key]
            if hasattr(val, "strftime"):
                cell_val = val.strftime("%Y-%m-%d")
            elif val is None:
                cell_val = "NOT YET RECOVERED"
            else:
                cell_val = round(val, 2)
            c = ws.cell(row=r, column=2 + j, value=cell_val)
            if key in ("peak_date", "trough_date", "recovery_date"):
                c.comment = Comment(note, "pipeline script")
        r += 1

    wb.save(out_path)
    print(f"  Saved. Now run: python /mnt/skills/public/xlsx/scripts/recalc.py {out_path}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    universe, prices, roe, roce, pepbps, membership = load_data()
    index_prices = load_index_prices()

    # --- Funnel 1: 2021-23 (feeds the actual backtest below) ---
    funnel_2123 = run_funnel(universe, membership, roe, roce, pepbps, prices, index_prices,
                              years=[2021, 2022, 2023], valuation_year=2023, label="2021-23 window")
    save_funnel_summary(funnel_2123, os.path.join(OUT_DIR, "funnel_summary_2021_2023.txt"))

    # --- Funnel 2: 2022-24 (diagram only, per Prabhav's request to show both windows) ---
    funnel_2224 = run_funnel(universe, membership, roe, roce, pepbps, prices, index_prices,
                              years=[2022, 2023, 2024], valuation_year=2024, label="2022-24 window")
    save_funnel_summary(funnel_2224, os.path.join(OUT_DIR, "funnel_summary_2022_2024.txt"))

    stage_names = ["Filter 1 (3yr data avail)", "Filter 2 (Profitability)",
                   "Filter 3 (Alpha/Beta)", "Filter 4 (Valuation)"]
    stage_codes = {name: codes for name, codes in funnel_2123["stages"][1:]}  # skip raw universe

    if len(stage_codes["Filter 4 (Valuation)"]) == 0:
        print("\nERROR: Filter 4 produced zero stocks — cannot proceed. Check data/paths above.")
        sys.exit(1)

    entry_dates_available = prices["Date"]
    entry_date = first_trading_day_on_or_after(entry_dates_available, ENTRY_DATE)
    checkpoint2 = first_trading_day_on_or_after(entry_dates_available, CHECKPOINT_2)
    if entry_date is None or checkpoint2 is None:
        print("\nERROR: entry/checkpoint dates not found in price data range.")
        sys.exit(1)

    # --- Full-period (single continuous, no split checkpoints) backtest, one portfolio
    #     per filter stage, equal-weight ₹1,00,000, buy entry_date -> sell checkpoint2 ---
    print(f"\n--- Full-period backtest: {entry_date.date()} -> {checkpoint2.date()} ---")
    portfolio_results = {}
    for stage_name in stage_names:
        codes = stage_codes[stage_name]
        print(f"  Simulating {stage_name} ({len(codes)} stocks, equal-weight)...")
        series = simulate_equal_weight(codes, prices, entry_date, checkpoint2, INITIAL_CAPITAL)
        portfolio_results[stage_name] = compute_metrics(series)

    # --- TOPIX benchmark: actual index price series only, NOT constituent basket ---
    print("  Simulating TOPIX Index (actual index price series)...")
    topix_series = simulate_topix_index(entry_date, checkpoint2, INITIAL_CAPITAL)
    portfolio_results["TOPIX Index"] = compute_metrics(topix_series)

    write_excel_report(portfolio_results, [funnel_2123, funnel_2224], OUT_FILE)
    print("\nDone. Single output file:", OUT_FILE)


if __name__ == "__main__":
    main()