"""
TOPIXIMP - Two-Period Compounding Backtest: Value Filter Portfolio vs TOPIX Universe Benchmark

Simulates:
    Period 1: 1 April 2024 -> 1 April 2025 (Initial capital Rs 1,00,000)
    Rebalance: 1 April 2025 (Reinvest 100% of liquidation proceeds into fresh selection)
    Period 2: 1 April 2025 -> 1 April 2026 (Final liquidation)

Generates:
    topiximp/backtest_value_vs_topix_compounded_report.xlsx
"""

import csv
import math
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

MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"
STOCK_PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"
F4_2024_FILE = TOPIXIMP_DIR / "04_filter4_passing_stocks_2024.csv"
F4_2025_FILE = TOPIXIMP_DIR / "04_filter4_passing_stocks_2025.csv"

ENTRY_2024 = date(2024, 4, 1)
ENTRY_2025 = date(2025, 4, 1)
EXIT_2026 = date(2026, 4, 1)

INITIAL_CAPITAL = 100000.0
TRADING_DAYS_PER_YEAR = 252

FONT_NAME = "Arial"
BLUE = Font(name=FONT_NAME, color="0000FF")
BLACK = Font(name=FONT_NAME, color="000000")
BOLD_HEADER = Font(name=FONT_NAME, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
LABEL_FONT = Font(name=FONT_NAME, bold=True)
SECTION_FONT = Font(name=FONT_NAME, bold=True, size=11)
SECTION_FILL = PatternFill("solid", fgColor="1F4E78")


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


def load_code_list_from_csv(path):
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return [row["Code"].strip() for row in csv.DictReader(f)]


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


def load_stock_prices(codes):
    if not STOCK_PRICES_FILE.exists():
        return {}
    codes_set = set(codes)
    series = {code: {} for code in codes_set}
    with open(STOCK_PRICES_FILE, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            d = parse_date(row.get("Date", ""))
            if d is None:
                continue
            for code in codes_set:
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

def build_period_simulation(stock_codes, stock_series, entry_date, exit_date, start_capital):
    # Filter to stocks that have price on entry_date
    valid_codes = [c for c in stock_codes if c in stock_series and entry_date in stock_series[c]]
    if not valid_codes:
        return {}, 0
    per_stock_cap = start_capital / len(valid_codes)
    shares = {c: per_stock_cap / stock_series[c][entry_date] for c in valid_codes}
    prev_prices = {c: stock_series[c][entry_date] for c in valid_codes}

    all_dates = sorted({d for c in valid_codes for d in stock_series[c] if entry_date <= d <= exit_date})
    last_prices = {}
    val_series = {}

    for d in all_dates:
        total_val = 0.0
        for c in valid_codes:
            if d in stock_series[c]:
                curr_p = stock_series[c][d]
                prev_p = prev_prices[c]
                if prev_p > 0 and curr_p > 0:
                    ratio = curr_p / prev_p
                    for k, low, high in K_RATIOS:
                        if low <= ratio <= high:
                            shares[c] *= float(k)
                            break
                prev_prices[c] = curr_p
                last_prices[c] = curr_p
            if c in last_prices:
                total_val += shares[c] * last_prices[c]
        val_series[d] = total_val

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

    # Find recovery date (first date after trough where value >= peak before trough)
    peak_val_at_start = val_series[best_peak_date]
    recovery_date = None
    for d in dates_window[best_trough_idx + 1:]:
        if val_series[d] >= peak_val_at_start:
            recovery_date = d
            break

    return {"start": best_peak_date, "trough": best_trough_date, "recovery": recovery_date}


def main():
    print("Loading stock lists ...")
    val_codes_2024 = load_code_list_from_csv(F4_2024_FILE)
    if not val_codes_2024:
        val_codes_2024 = load_code_list_from_csv(TOPIXIMP_DIR / "04_filter4_passing_stocks.csv")
    val_codes_2025 = load_code_list_from_csv(F4_2025_FILE)

    topix_codes_2024 = load_topix_membership(2024)
    topix_codes_2025 = load_topix_membership(2025)

    all_codes = sorted(set(val_codes_2024) | set(val_codes_2025) | set(topix_codes_2024) | set(topix_codes_2025))
    print(f"Total unique stocks across both periods: {len(all_codes):,}")

    print("Loading daily price series ...")
    stock_series = load_stock_prices(all_codes)

    # 1. Period 1 Simulation (2024-04-01 to 2025-04-01)
    val_p1_series, n_val_p1 = build_period_simulation(val_codes_2024, stock_series, ENTRY_2024, ENTRY_2025, INITIAL_CAPITAL)
    topix_p1_series, n_topix_p1 = build_period_simulation(topix_codes_2024, stock_series, ENTRY_2024, ENTRY_2025, INITIAL_CAPITAL)

    p1_dates = sorted(val_p1_series.keys())
    print(f"Period 1 ({p1_dates[0]} to {p1_dates[-1]}): {len(p1_dates)} dates.")
    print(f"  Value Portfolio 1 (N={n_val_p1}): Initial={INITIAL_CAPITAL:,.2f}, Final={val_p1_series[p1_dates[-1]]:,.2f}")
    print(f"  TOPIX Benchmark 1 (N={n_topix_p1}): Initial={INITIAL_CAPITAL:,.2f}, Final={topix_p1_series[p1_dates[-1]]:,.2f}")

    # Rebalance proceeds on 2025-04-01
    val_cap_p2 = val_p1_series[p1_dates[-1]]
    topix_cap_p2 = topix_p1_series[p1_dates[-1]]

    # 2. Period 2 Simulation (2025-04-01 to 2026-04-01)
    val_p2_series, n_val_p2 = build_period_simulation(val_codes_2025, stock_series, ENTRY_2025, EXIT_2026, val_cap_p2)
    topix_p2_series, n_topix_p2 = build_period_simulation(topix_codes_2025, stock_series, ENTRY_2025, EXIT_2026, topix_cap_p2)

    p2_dates = sorted(val_p2_series.keys())
    print(f"\nPeriod 2 ({p2_dates[0]} to {p2_dates[-1]}): {len(p2_dates)} dates.")
    print(f"  Value Portfolio 2 (N={n_val_p2}): Initial={val_cap_p2:,.2f}, Final={val_p2_series[p2_dates[-1]]:,.2f}")
    print(f"  TOPIX Benchmark 2 (N={n_topix_p2}): Initial={topix_cap_p2:,.2f}, Final={topix_p2_series[p2_dates[-1]]:,.2f}")

    # Combine into continuous daily series across full period
    # Note: p1_dates end at ENTRY_2025 (2025-04-01). p2_dates start at ENTRY_2025 (2025-04-01).
    full_dates = p1_dates + [d for d in p2_dates if d > ENTRY_2025]

    val_full = {}
    topix_full = {}
    for d in full_dates:
        if d <= ENTRY_2025:
            val_full[d] = val_p1_series[d]
            topix_full[d] = topix_p1_series[d]
        else:
            val_full[d] = val_p2_series[d]
            topix_full[d] = topix_p2_series[d]

    print(f"\nFull Compounded Period ({full_dates[0]} to {full_dates[-1]}): {len(full_dates)} dates.")
    print(f"  Value Portfolio: {INITIAL_CAPITAL:,.2f} -> {val_full[full_dates[-1]]:,.2f} ({(val_full[full_dates[-1]]/INITIAL_CAPITAL - 1)*100:.2f}%)")
    print(f"  TOPIX Benchmark: {INITIAL_CAPITAL:,.2f} -> {topix_full[full_dates[-1]]:,.2f} ({(topix_full[full_dates[-1]]/INITIAL_CAPITAL - 1)*100:.2f}%)")

    # 3. Create Excel Workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    # ----------------------------------------------------
    # SHEET 1: Daily Values
    # ----------------------------------------------------
    ws_dv = wb.create_sheet("Daily Values")
    headers = [
        "Date", "Value Portfolio Value", "Phase",
        "Value Daily Return", "Value Running Peak", "Value Drawdown %",
        "TOPIX Portfolio Value", "TOPIX Daily Return", "TOPIX Running Peak", "TOPIX Drawdown %"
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

        ws_dv.cell(row=row, column=1, value=d).font = BLUE
        ws_dv.cell(row=row, column=1).number_format = "yyyy-mm-dd"

        ws_dv.cell(row=row, column=2, value=round(val_full[d], 4)).font = BLUE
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

        ws_dv.cell(row=row, column=7, value=round(topix_full[d], 4)).font = BLUE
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

    for c in range(1, 11):
        ws_dv.column_dimensions[col_letter(c)].width = 22

    # ----------------------------------------------------
    # SHEET 2: Summary (Horizontal 6-Column Layout)
    # ----------------------------------------------------
    ws_summary = wb.create_sheet("Summary")

    # Column mappings:
    # A: Metric Label
    # B: Period 1 - Value Portfolio
    # C: Period 1 - TOPIX Benchmark
    # D: Period 2 - Value Portfolio
    # E: Period 2 - TOPIX Benchmark
    # F: Full Period - Value Portfolio
    # G: Full Period - TOPIX Benchmark

    cols_config = [
        {"col": 2, "name": "Period 1: Value Portfolio", "portfolio": "Value", "p1": True, "full": False, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": p1_dates},
        {"col": 3, "name": "Period 1: TOPIX Benchmark", "portfolio": "TOPIX", "p1": True, "full": False, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": p1_dates},
        {"col": 4, "name": "Period 2: Value Portfolio", "portfolio": "Value", "p1": False, "full": False, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": p2_dates},
        {"col": 5, "name": "Period 2: TOPIX Benchmark", "portfolio": "TOPIX", "p1": False, "full": False, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": p2_dates},
        {"col": 6, "name": "Full Period: Value Portfolio", "portfolio": "Value", "p1": False, "full": True, "val_col": "B", "ret_col": "D", "dd_col": "F", "dates": full_dates},
        {"col": 7, "name": "Full Period: TOPIX Benchmark", "portfolio": "TOPIX", "p1": False, "full": True, "val_col": "G", "ret_col": "H", "dd_col": "J", "dates": full_dates},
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

    # Write Header Row
    ws_summary.cell(row=1, column=1, value="Metric / Strategy").font = BOLD_HEADER
    ws_summary.cell(row=1, column=1).fill = HEADER_FILL
    for cfg in cols_config:
        cell = ws_summary.cell(row=1, column=cfg["col"], value=cfg["name"])
        cell.font = BOLD_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    # Write Labels in Column A
    label_to_row = {}
    for idx, lbl in enumerate(metrics_labels, start=2):
        cell = ws_summary.cell(row=idx, column=1, value=lbl)
        cell.font = LABEL_FONT
        label_to_row[lbl] = idx

    # Pre-compute drawdown dates for Python comment writing
    dd_infos = {}
    for cfg in cols_config:
        series_dict = val_full if cfg["portfolio"] == "Value" else topix_full
        dd_infos[cfg["col"]] = compute_drawdown_dates(series_dict, cfg["dates"])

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
            # Period 2: Link directly to Period 1 Final Capital cell in the same portfolio column!
            # Period 1 Final Capital cell is row label_to_row['Final Capital'] in col-2 (for Value) or col-1 (for TOPIX)
            prev_col_let = col_letter(col - 2)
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
        ws_summary.column_dimensions[col_letter(cfg["col"])].width = 28

    out_xlsx = TOPIXIMP_DIR / "backtest_value_vs_topix_compounded_report.xlsx"
    wb.save(out_xlsx)
    print(f"\nSaved report to: {out_xlsx}")


if __name__ == "__main__":
    main()
