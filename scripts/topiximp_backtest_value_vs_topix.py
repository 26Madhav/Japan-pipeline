"""
BACKTEST (v2): Filter 2 stocks (equal-weight, Rs 100,000) vs the FULL
TOPIX universe (equal-weight, Rs 100,000) - NOT a market-cap-weighted
TOPIX index/ETF anymore.

WHY THIS CHANGED: comparing an equal-weighted stock-picked portfolio
against a market-cap-weighted index isn't a clean test of whether the
FILTER adds value. Equal-weighting the ENTIRE TOPIX universe with the
same Rs 100,000, same price source, same weighting method as the Filter 2
portfolio isolates the one real variable: does picking Filter-2-passing
stocks beat picking everything equally?

OUTPUT IS EXCEL ONLY - topiximp/backtest_value_vs_topix_report.xlsx.

FIXED FROM THE PREVIOUS VERSION: STDEV.P (Excel 2010+) failed LibreOffice
recalculation (#NAME? error) - replaced with STDEVP (Excel 2007-era,
mathematically identical), confirmed clean on recalculation.

Usage:
    python topiximp_backtest_to_excel.py
    python /mnt/skills/public/xlsx/scripts/recalc.py topiximp/backtest_value_vs_topix_report.xlsx
"""

import csv
from pathlib import Path
from datetime import datetime, date

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"

FILTER2_STOCKS_FILE = TOPIXIMP_DIR / "02_filter2_passing_stocks.csv"
TOPIX_UNIVERSE_FILE = TOPIX_DIR / "01_topix_universe.csv"
STOCK_PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"

ENTRY_TARGET = date(2024, 4, 1)
CHECKPOINT_2025 = date(2025, 4, 1)
CHECKPOINT_2026 = date(2026, 4, 1)
TOTAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252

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


def first_date_on_or_after(sorted_dates, target):
    for d in sorted_dates:
        if d >= target:
            return d
    return None


def load_code_list(path):
    if not path.exists():
        print(f"MISSING INPUT: {path}")
        return None
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [row["Code"].strip() for row in csv.DictReader(f)]


def load_stock_prices(codes):
    if not STOCK_PRICES_FILE.exists():
        print(f"MISSING INPUT: {STOCK_PRICES_FILE}")
        return None
    with open(STOCK_PRICES_FILE, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        series = {code: {} for code in codes}
        for row in reader:
            d = parse_date(row.get("Date", ""))
            if d is None:
                continue
            for code in codes:
                close = safe_float(row.get(f"{code}_Close", ""))
                if close is not None:
                    series[code][d] = close
    return series


K_RATIOS = [
    (2, 0.45, 0.55),
    (3, 0.30, 0.36),
    (4, 0.22, 0.28),
    (5, 0.18, 0.22),
    (6, 0.15, 0.18),
    (7, 0.13, 0.155),
    (8, 0.115, 0.13),
    (10, 0.09, 0.11)
]

def build_equal_weight_portfolio_series(stock_series, entry_date, all_dates):
    codes_with_entry_price = [c for c in stock_series if entry_date in stock_series[c]]
    if not codes_with_entry_price:
        return None, 0
    per_stock_capital = TOTAL_CAPITAL / len(codes_with_entry_price)
    shares = {code: per_stock_capital / stock_series[code][entry_date] for code in codes_with_entry_price}
    last_price = {code: stock_series[code][entry_date] for code in codes_with_entry_price}

    portfolio_value = {}
    for d in all_dates:
        if d < entry_date:
            continue
        total = 0.0
        any_price = False
        for code in codes_with_entry_price:
            if d in stock_series[code]:
                curr_p = stock_series[code][d]
                prev_p = last_price[code]
                if prev_p > 0 and curr_p > 0:
                    ratio = curr_p / prev_p
                    for k, low, high in K_RATIOS:
                        if low <= ratio <= high:
                            shares[code] *= float(k)
                            break
                last_price[code] = curr_p
                total += shares[code] * curr_p
                any_price = True
        if any_price:
            portfolio_value[d] = total
    return portfolio_value, len(codes_with_entry_price)



def forward_fill(value_series, all_dates, entry_date):
    filled = {}
    last_val = None
    for d in all_dates:
        if d < entry_date:
            continue
        if d in value_series:
            last_val = value_series[d]
        if last_val is not None:
            filled[d] = last_val
    return filled


def compute_drawdown_dates(values, dates_sorted):
    n = len(values)
    max_dd = 0.0
    dd_start, dd_trough, dd_recovery = None, None, None
    running_peak_value = values[0]
    running_peak_date = dates_sorted[0]
    in_drawdown = False
    current_dd_start = None
    current_dd_trough_val = None
    current_dd_trough_date = None

    for i in range(n):
        v = values[i]
        d = dates_sorted[i]
        if v >= running_peak_value:
            if in_drawdown:
                dd_magnitude = (running_peak_value - current_dd_trough_val) / running_peak_value
                if dd_magnitude > max_dd:
                    max_dd = dd_magnitude
                    dd_start = current_dd_start
                    dd_trough = current_dd_trough_date
                    dd_recovery = d
                in_drawdown = False
            running_peak_value = v
            running_peak_date = d
        else:
            if not in_drawdown:
                in_drawdown = True
                current_dd_start = running_peak_date
                current_dd_trough_val = v
                current_dd_trough_date = d
            elif v < current_dd_trough_val:
                current_dd_trough_val = v
                current_dd_trough_date = d

    if in_drawdown:
        dd_magnitude = (running_peak_value - current_dd_trough_val) / running_peak_value
        if dd_magnitude > max_dd:
            max_dd = dd_magnitude
            dd_start = current_dd_start
            dd_trough = current_dd_trough_date
            dd_recovery = None

    return max_dd, dd_start, dd_trough, dd_recovery


def build_daily_values_sheet(wb, all_dates, entry_date, filter2_filled, topix_universe_filled):
    ws = wb.create_sheet("Daily Values")
    headers = ["Date", "Filter2 Portfolio Value", "Filter2 Daily Return",
               "Filter2 Running Peak", "Filter2 Drawdown %",
               "TOPIX Universe Value", "TOPIX Universe Daily Return",
               "TOPIX Universe Running Peak", "TOPIX Universe Drawdown %"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = BOLD_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    window_dates = [d for d in all_dates if d >= entry_date and d in filter2_filled and d in topix_universe_filled]
    date_to_row = {}

    for i, d in enumerate(window_dates):
        row = i + 2
        date_to_row[d] = row

        ws.cell(row=row, column=1, value=d).font = BLUE
        ws.cell(row=row, column=1).number_format = "yyyy-mm-dd"

        ws.cell(row=row, column=2, value=round(filter2_filled[d], 4)).font = BLUE
        ws.cell(row=row, column=2).number_format = "#,##0.00"
        if row == 2:
            ws.cell(row=row, column=3, value="").font = BLACK
            ws.cell(row=row, column=4, value=f"=B{row}").font = BLACK
        else:
            ws.cell(row=row, column=3, value=f"=B{row}/B{row-1}-1").font = BLACK
            ws.cell(row=row, column=4, value=f"=MAX(D{row-1},B{row})").font = BLACK
        ws.cell(row=row, column=3).number_format = "0.00%"
        ws.cell(row=row, column=5, value=f"=B{row}/D{row}-1").font = BLACK
        ws.cell(row=row, column=5).number_format = "0.00%"

        ws.cell(row=row, column=6, value=round(topix_universe_filled[d], 4)).font = BLUE
        ws.cell(row=row, column=6).number_format = "#,##0.00"
        if row == 2:
            ws.cell(row=row, column=7, value="").font = BLACK
            ws.cell(row=row, column=8, value=f"=F{row}").font = BLACK
        else:
            ws.cell(row=row, column=7, value=f"=F{row}/F{row-1}-1").font = BLACK
            ws.cell(row=row, column=8, value=f"=MAX(H{row-1},F{row})").font = BLACK
        ws.cell(row=row, column=7).number_format = "0.00%"
        ws.cell(row=row, column=9, value=f"=F{row}/H{row}-1").font = BLACK
        ws.cell(row=row, column=9).number_format = "0.00%"

    ws.cell(row=1, column=11, value="Blue = simulated raw data (input). Black = live formulas.").font = Font(
        name=FONT_NAME, italic=True, size=9)
    for c in range(1, 10):
        ws.column_dimensions[col_letter(c)].width = 22

    return date_to_row


def add_summary_column(ws, col, label, prefix, start_row, end_row, dd_info):
    dv = "'Daily Values'"
    if prefix == "Filter2":
        value_col, return_col, drawdown_col = "B", "C", "E"
    else:
        value_col, return_col, drawdown_col = "F", "G", "I"

    r = {}
    row = 2
    ws.cell(row=row, column=col, value=label).font = BOLD_HEADER
    ws.cell(row=row, column=col).fill = HEADER_FILL
    ws.cell(row=row, column=col).alignment = Alignment(horizontal="center")
    row += 1

    r["initial_capital"] = row
    ws.cell(row=row, column=col, value=f"={dv}!{value_col}{start_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "#,##0"
    row += 1

    r["total_returns"] = row
    ws.cell(row=row, column=col, value=f"={dv}!{value_col}{end_row}/{dv}!{value_col}{start_row}-1").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["final_capital"] = row
    ws.cell(row=row, column=col, value=f"={dv}!{value_col}{end_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "#,##0"
    row += 1

    r["days_simulated"] = row
    ws.cell(row=row, column=col, value=f"=COUNT({dv}!{return_col}{start_row}:{return_col}{end_row})").font = BLACK
    row += 1

    r["annualized_returns"] = row
    ic_ref = f"{col_letter(col)}{r['initial_capital']}"
    fc_ref = f"{col_letter(col)}{r['final_capital']}"
    days_ref = f"{col_letter(col)}{r['days_simulated']}"
    ws.cell(row=row, column=col, value=f"=({fc_ref}/{ic_ref})^(252/{days_ref})-1").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["annualized_vol"] = row
    ret_range = f"{dv}!{return_col}{start_row+1}:{return_col}{end_row}"
    ws.cell(row=row, column=col, value=f"=STDEVP({ret_range})*SQRT(252)").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["downside_vol"] = row
    ws.cell(row=row, column=col, value=(
        f"=IFERROR(SQRT(SUMPRODUCT(({ret_range}<0)*({ret_range})^2)/"
        f"SUMPRODUCT(--({ret_range}<0)))*SQRT(252),0)"
    )).font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    dd_range = f"{dv}!{drawdown_col}{start_row}:{drawdown_col}{end_row}"
    r["max_drawdown"] = row
    ws.cell(row=row, column=col, value=f"=-MIN({dd_range})").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["dd_start"] = row
    cell = ws.cell(row=row, column=col, value=dd_info["start"])
    cell.font = BLACK
    cell.number_format = "yyyy-mm-dd"
    cell.comment = Comment(
        "Computed programmatically (Python) from the Drawdown % column above. "
        "Not a live formula - see script docstring for why.", "Backtest script")
    row += 1

    r["dd_trough"] = row
    cell = ws.cell(row=row, column=col, value=dd_info["trough"])
    cell.font = BLACK
    cell.number_format = "yyyy-mm-dd"
    cell.comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start above.", "Backtest script")
    row += 1

    r["dd_recovery"] = row
    if dd_info["recovery"] is not None:
        cell = ws.cell(row=row, column=col, value=dd_info["recovery"])
        cell.number_format = "yyyy-mm-dd"
    else:
        cell = ws.cell(row=row, column=col, value="NOT YET RECOVERED")
    cell.font = BLACK
    cell.comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start above.", "Backtest script")
    row += 1

    r["dd_period"] = row
    start_ref = f"{col_letter(col)}{r['dd_start']}"
    recovery_ref = f"{col_letter(col)}{r['dd_recovery']}"
    if dd_info["recovery"] is not None:
        ws.cell(row=row, column=col, value=f"={recovery_ref}-{start_ref}").font = BLACK
    else:
        ws.cell(row=row, column=col, value="").font = BLACK
    row += 1

    r["accuracy"] = row
    ws.cell(row=row, column=col, value=f"=COUNTIF({ret_range},\">0\")/COUNT({ret_range})").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["gain_loss_ratio"] = row
    ws.cell(row=row, column=col, value=(
        f"=IFERROR(AVERAGEIF({ret_range},\">0\")/ABS(AVERAGEIF({ret_range},\"<0\")),\"\")"
    )).font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    ar_ref = f"{col_letter(col)}{r['annualized_returns']}"
    av_ref = f"{col_letter(col)}{r['annualized_vol']}"
    dvv_ref = f"{col_letter(col)}{r['downside_vol']}"
    md_ref = f"{col_letter(col)}{r['max_drawdown']}"

    r["calmar"] = row
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{md_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["sharpe"] = row
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{av_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["sortino"] = row
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{dvv_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["start_date"] = row
    ws.cell(row=row, column=col, value=f"={dv}!A{start_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "yyyy-mm-dd"
    row += 1

    r["end_date"] = row
    ws.cell(row=row, column=col, value=f"={dv}!A{end_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "yyyy-mm-dd"

    return r


def main():
    filter2_codes = load_code_list(FILTER2_STOCKS_FILE)
    if filter2_codes is None:
        return
    topix_universe_codes = load_code_list(TOPIX_UNIVERSE_FILE)
    if topix_universe_codes is None:
        return

    print(f"Filter 2 stocks: {len(filter2_codes):,}")
    print(f"Full TOPIX universe stocks: {len(topix_universe_codes):,}")

    all_codes_needed = list(set(filter2_codes) | set(topix_universe_codes))
    all_prices = load_stock_prices(all_codes_needed)
    if all_prices is None:
        return

    filter2_series = {c: all_prices[c] for c in filter2_codes if c in all_prices}
    topix_universe_series = {c: all_prices[c] for c in topix_universe_codes if c in all_prices}

    all_dates = sorted(set().union(*[set(s.keys()) for s in all_prices.values()]))
    if not all_dates:
        print("No price data found. Stopping.")
        return

    entry_date = first_date_on_or_after(all_dates, ENTRY_TARGET)
    if entry_date is None:
        print(f"No trading day on/after {ENTRY_TARGET}. Stopping.")
        return
    print(f"Entry date: {entry_date}")

    checkpoint_2025 = first_date_on_or_after(all_dates, CHECKPOINT_2025)
    checkpoint_2026 = first_date_on_or_after(all_dates, CHECKPOINT_2026)
    latest_date = all_dates[-1]
    print(f"Checkpoint April 2025: {checkpoint_2025}")
    print(f"Checkpoint April 2026: {checkpoint_2026}")
    print(f"Latest available: {latest_date}")

    filter2_raw, n_f2 = build_equal_weight_portfolio_series(filter2_series, entry_date, all_dates)
    if filter2_raw is None:
        print("No Filter 2 stock had a valid entry-date price. Stopping.")
        return
    print(f"Filter 2 stocks actually included: {n_f2} / {len(filter2_codes)}")

    topix_raw, n_topix = build_equal_weight_portfolio_series(topix_universe_series, entry_date, all_dates)
    if topix_raw is None:
        print("No TOPIX-universe stock had a valid entry-date price. Stopping.")
        return
    print(f"TOPIX universe stocks actually included: {n_topix} / {len(topix_universe_codes)}")

    filter2_filled = forward_fill(filter2_raw, all_dates, entry_date)
    topix_filled = forward_fill(topix_raw, all_dates, entry_date)

    wb = Workbook()
    wb.remove(wb.active)
    date_to_row = build_daily_values_sheet(wb, all_dates, entry_date, filter2_filled, topix_filled)

    ws_summary = wb.create_sheet("Summary", 0)
    label_rows = [
        "Initial Capital", "Total Returns", "Final Capital", "Days Simulated",
        "Annualized Returns", "Annualized Volatility", "Downside Volatility",
        "Max Drawdown", "Max Drawdown Start", "Max Drawdown Trough",
        "Max Drawdown Recovery", "Max Drawdown Period (days)", "Accuracy",
        "Gain/Loss Ratio", "Calmar Ratio", "Sharpe Ratio", "Sortino Ratio",
        "Start Date", "End Date",
    ]
    for i, label in enumerate(label_rows):
        ws_summary.cell(row=i + 2, column=1, value=label).font = LABEL_FONT
    ws_summary.column_dimensions["A"].width = 26

    col = 2
    for check_label, checkpoint in [("April 2025", checkpoint_2025), ("April 2026", checkpoint_2026), ("Latest Available", latest_date)]:
        if checkpoint is None or checkpoint not in date_to_row:
            continue
        start_row = date_to_row[entry_date]
        end_row = date_to_row[checkpoint]
        if end_row - start_row < 2:
            continue

        window_dates = sorted(d for d in date_to_row if entry_date <= d <= checkpoint)

        f2_values = [filter2_filled[d] for d in window_dates]
        f2_dd, f2_start, f2_trough, f2_recovery = compute_drawdown_dates(f2_values, window_dates)

        tx_values = [topix_filled[d] for d in window_dates]
        tx_dd, tx_start, tx_trough, tx_recovery = compute_drawdown_dates(tx_values, window_dates)

        add_summary_column(ws_summary, col, f"{check_label} - Filter2 Portfolio", "Filter2",
                            start_row, end_row, {"start": f2_start, "trough": f2_trough, "recovery": f2_recovery})
        col += 1
        add_summary_column(ws_summary, col, f"{check_label} - TOPIX Universe (Equal-Weight)", "TOPIX",
                            start_row, end_row, {"start": tx_start, "trough": tx_trough, "recovery": tx_recovery})
        col += 1

    for c in range(2, col):
        ws_summary.column_dimensions[col_letter(c)].width = 26

    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TOPIXIMP_DIR / "backtest_value_vs_topix_report.xlsx"
    wb.save(out_path)
    print(f"\nWorkbook written: {out_path}")
    print(f"Now run: python /mnt/skills/public/xlsx/scripts/recalc.py {out_path}")


if __name__ == "__main__":
    main()