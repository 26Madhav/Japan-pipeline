"""
EXCEL version of the chained ROE/RoCE-filter vs TOPIX Index Constituent backtest,
in VERTICAL layout (labels down column A for Filter, column D for TOPIX; one value column per portfolio).

Reuses the exact same simulation logic (build_chained_portfolio) from chained_roe_backtest.py for BOTH sides so any difference in results is strictly attributable to universe/weighting selection, not code paths.

Sheet "Daily Values":
    Date, Filter Portfolio Value, Phase, Filter Daily Return, Filter Running Peak, Filter Drawdown %,
    TOPIX Portfolio Value, TOPIX Daily Return, TOPIX Running Peak, TOPIX Drawdown %
    (Raw simulated values in blue font, formulas in black font).

Sheet "Summary" (VERTICAL):
    One column per portfolio (Filter in B, TOPIX in E), values stacked top-to-bottom
    in three blocks per portfolio:
        1) Year 1  (entry date -> 2025 rebalance date)
        2) Year 2  (2025 rebalance date -> 2026 / latest checkpoint)
        3) Full 2-Year Combined
    Year 2's "Initial Capital" is a LIVE FORMULA pointing at Year 1's
    "Final Capital" cell in the same column (B for Filter, E for TOPIX) — so it's
    visually obvious in the sheet itself that the year-2 capital IS the year-1
    liquidation value, not a fresh injection. Every ratio (Sharpe, Sortino, Calmar,
    Annualized Return/Vol, Accuracy, Gain/Loss) is a LIVE FORMULA against
    the Daily Values sheet.

    ONE DOCUMENTED EXCEPTION: Max Drawdown Start/Trough/Recovery DATES are
    written as values (not formulas), each with a cell comment explaining
    why — Max Drawdown Period (days) IS a live formula (Recovery - Start).

Output: topiximp/chained_backtest_report.xlsx (Excel ONLY).
"""

import sys
from pathlib import Path
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from topiximp_backtest_value_vs_topix import (
    ROOT, TOPIXIMP_DIR, TOPIX_DIR,
    STOCKS_FILE, STOCK_PRICES_FILE,
    ENTRY_TARGET, CHECKPOINT_2025, CHECKPOINT_2026, TOTAL_CAPITAL,
    load_stock_universe, load_stock_prices,
    first_date_on_or_after, compute_metrics,
)
from chained_roe_backtest import (
    find_filter_year2_file, find_topix_constituent_files, load_universe_from,
    build_chained_portfolio,
)

FONT_NAME = "Arial"
BLUE = Font(name=FONT_NAME, color="0000FF")
BLACK = Font(name=FONT_NAME, color="000000")
BOLD_HEADER = Font(name=FONT_NAME, bold=True, color="FFFFFF")
SECTION_FONT = Font(name=FONT_NAME, bold=True, size=11)
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SECTION_FILL = PatternFill("solid", fgColor="D9E1F2")
LABEL_FONT = Font(name=FONT_NAME)
NOTE_FONT = Font(name=FONT_NAME, italic=True, size=9)


def col_letter(idx):
    return get_column_letter(idx)


def dd_info_for_window(value_series, dates_window):
    """Computes Max Drawdown peak, trough, and recovery dates for a given window."""
    m = compute_metrics(value_series, dates_window)
    if not m:
        return {"start": None, "trough": None, "recovery": None}

    def parse_iso(s):
        if not s or s == "NOT YET RECOVERED":
            return None
        return date.fromisoformat(s)

    return {
        "start": parse_iso(m.get("Max Drawdown Start")),
        "trough": parse_iso(m.get("Max Drawdown Trough")),
        "recovery": parse_iso(m.get("Max Drawdown Recovery")),
    }


def build_daily_values_sheet(wb, entry_date, rebalance_date, final_date,
                              filter_combined, topix_combined):
    ws = wb.create_sheet("Daily Values")
    headers = ["Date", "Filter Portfolio Value", "Phase",
               "Filter Daily Return", "Filter Running Peak", "Filter Drawdown %",
               "TOPIX Portfolio Value", "TOPIX Daily Return", "TOPIX Running Peak", "TOPIX Drawdown %"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = BOLD_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    window_dates = sorted(d for d in filter_combined if d in topix_combined)
    date_to_row = {}

    for i, d in enumerate(window_dates):
        row = i + 2
        date_to_row[d] = row

        ws.cell(row=row, column=1, value=d).font = BLUE
        ws.cell(row=row, column=1).number_format = "yyyy-mm-dd"

        ws.cell(row=row, column=2, value=round(filter_combined[d], 4)).font = BLUE
        ws.cell(row=row, column=2).number_format = "#,##0.00"

        phase = "Year 1" if d <= rebalance_date else "Year 2"
        ws.cell(row=row, column=3, value=phase).font = BLUE

        if row == 2:
            ws.cell(row=row, column=4, value="").font = BLACK
            ws.cell(row=row, column=5, value=f"=B{row}").font = BLACK
        else:
            ws.cell(row=row, column=4, value=f"=B{row}/B{row-1}-1").font = BLACK
            ws.cell(row=row, column=5, value=f"=MAX(E{row-1},B{row})").font = BLACK
        ws.cell(row=row, column=4).number_format = "0.00%"
        ws.cell(row=row, column=6, value=f"=B{row}/E{row}-1").font = BLACK
        ws.cell(row=row, column=6).number_format = "0.00%"

        ws.cell(row=row, column=7, value=round(topix_combined[d], 4)).font = BLUE
        ws.cell(row=row, column=7).number_format = "#,##0.00"

        if row == 2:
            ws.cell(row=row, column=8, value="").font = BLACK
            ws.cell(row=row, column=9, value=f"=G{row}").font = BLACK
        else:
            ws.cell(row=row, column=8, value=f"=G{row}/G{row-1}-1").font = BLACK
            ws.cell(row=row, column=9, value=f"=MAX(I{row-1},G{row})").font = BLACK
        ws.cell(row=row, column=8).number_format = "0.00%"
        ws.cell(row=row, column=10, value=f"=G{row}/I{row}-1").font = BLACK
        ws.cell(row=row, column=10).number_format = "0.00%"

    ws.cell(row=1, column=12, value="Blue = simulated raw data (input). Black = live formulas.").font = NOTE_FONT
    for c in range(1, 11):
        ws.column_dimensions[col_letter(c)].width = 22

    return date_to_row


def add_vertical_block(ws, col, row, section_title, dv_sheet, value_col, return_col, drawdown_col,
                        start_row, end_row, dd_info, prior_final_capital_ref=None):
    """
    Writes one vertical block of metrics into column `col`, starting at `row`.
    Returns the row number just after the block (with one blank spacer row).

    If prior_final_capital_ref is given (a cell reference string like 'B12' or 'E12'),
    "Initial Capital" is a live formula pointing at that cell instead of the
    raw Daily Values start-of-window value — this proves Year 2's capital
    came from Year 1's liquidation value, not a fresh injection.
    """
    dv = f"'{dv_sheet}'"
    r = {}

    cell = ws.cell(row=row, column=col, value=section_title)
    cell.font = SECTION_FONT
    cell.fill = SECTION_FILL
    ws.cell(row=row, column=col - 1).fill = SECTION_FILL
    row += 1

    r["start_date"] = row
    ws.cell(row=row, column=col - 1, value="Start Date").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"={dv}!A{start_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "yyyy-mm-dd"
    row += 1

    r["end_date"] = row
    ws.cell(row=row, column=col - 1, value="End Date").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"={dv}!A{end_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "yyyy-mm-dd"
    row += 1

    r["initial_capital"] = row
    ws.cell(row=row, column=col - 1, value="Initial Capital").font = LABEL_FONT
    if prior_final_capital_ref:
        ws.cell(row=row, column=col, value=f"={prior_final_capital_ref}").font = BLACK
        ws.cell(row=row, column=col).comment = Comment(
            "This is Year 1's Final Capital cell, referenced directly — the year-2 "
            "position is seeded with the actual year-1 liquidation value, not a "
            "fresh injection of capital.", "Backtest script")
    else:
        ws.cell(row=row, column=col, value=f"={dv}!{value_col}{start_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "#,##0.00"
    ic_ref = f"{col_letter(col)}{r['initial_capital']}"
    row += 1

    r["final_capital"] = row
    ws.cell(row=row, column=col - 1, value="Final Capital").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"={dv}!{value_col}{end_row}").font = BLACK
    ws.cell(row=row, column=col).number_format = "#,##0.00"
    fc_ref = f"{col_letter(col)}{r['final_capital']}"
    row += 1

    r["total_returns"] = row
    ws.cell(row=row, column=col - 1, value="Total Returns").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"={fc_ref}/{ic_ref}-1").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["days_simulated"] = row
    ws.cell(row=row, column=col - 1, value="Days Simulated").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=COUNT({dv}!{return_col}{start_row+1}:{return_col}{end_row})").font = BLACK
    days_ref = f"{col_letter(col)}{r['days_simulated']}"
    row += 1

    r["annualized_returns"] = row
    ws.cell(row=row, column=col - 1, value="Annualized Returns").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=({fc_ref}/{ic_ref})^(252/{days_ref})-1").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    ar_ref = f"{col_letter(col)}{r['annualized_returns']}"
    row += 1

    ret_range = f"{dv}!{return_col}{start_row+1}:{return_col}{end_row}"
    r["annualized_vol"] = row
    ws.cell(row=row, column=col - 1, value="Annualized Volatility").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=_xlfn.STDEV.P({ret_range})*SQRT(252)").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    av_ref = f"{col_letter(col)}{r['annualized_vol']}"
    row += 1

    r["downside_vol"] = row
    ws.cell(row=row, column=col - 1, value="Downside Volatility").font = LABEL_FONT
    ws.cell(row=row, column=col, value=(
        f"=IFERROR(SQRT(SUMPRODUCT(({ret_range}<0)*({ret_range})^2)/"
        f"SUMPRODUCT(--({ret_range}<0)))*SQRT(252),0)"
    )).font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    dv_ref = f"{col_letter(col)}{r['downside_vol']}"
    row += 1

    dd_range = f"{dv}!{drawdown_col}{start_row}:{drawdown_col}{end_row}"
    r["max_drawdown"] = row
    ws.cell(row=row, column=col - 1, value="Max Drawdown").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=-MIN({dd_range})").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    md_ref = f"{col_letter(col)}{r['max_drawdown']}"
    row += 1

    r["dd_start"] = row
    ws.cell(row=row, column=col - 1, value="Max Drawdown Start").font = LABEL_FONT
    cell = ws.cell(row=row, column=col, value=dd_info.get("start"))
    cell.font = BLACK
    cell.number_format = "yyyy-mm-dd"
    cell.comment = Comment(
        "Computed programmatically (Python) from the Drawdown % column — the peak "
        "date immediately preceding the largest drawdown.", "Backtest script")
    row += 1

    r["dd_trough"] = row
    ws.cell(row=row, column=col - 1, value="Max Drawdown Trough").font = LABEL_FONT
    cell = ws.cell(row=row, column=col, value=dd_info.get("trough"))
    cell.font = BLACK
    cell.number_format = "yyyy-mm-dd"
    cell.comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start.", "Backtest script")
    row += 1

    r["dd_recovery"] = row
    ws.cell(row=row, column=col - 1, value="Max Drawdown Recovery").font = LABEL_FONT
    if dd_info.get("recovery") is not None:
        cell = ws.cell(row=row, column=col, value=dd_info["recovery"])
        cell.number_format = "yyyy-mm-dd"
    else:
        cell = ws.cell(row=row, column=col, value="NOT YET RECOVERED")
    cell.font = BLACK
    cell.comment = Comment("Computed programmatically (Python), same basis as Max Drawdown Start.", "Backtest script")
    row += 1

    r["dd_period"] = row
    ws.cell(row=row, column=col - 1, value="Max Drawdown Period (days)").font = LABEL_FONT
    start_ref = f"{col_letter(col)}{r['dd_start']}"
    recovery_ref = f"{col_letter(col)}{r['dd_recovery']}"
    if dd_info.get("recovery") is not None:
        ws.cell(row=row, column=col, value=f"={recovery_ref}-{start_ref}").font = BLACK
    else:
        ws.cell(row=row, column=col, value="").font = BLACK
    row += 1

    r["accuracy"] = row
    ws.cell(row=row, column=col - 1, value="Accuracy").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=COUNTIF({ret_range},\">0\")/COUNT({ret_range})").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00%"
    row += 1

    r["gain_loss_ratio"] = row
    ws.cell(row=row, column=col - 1, value="Gain/Loss Ratio").font = LABEL_FONT
    ws.cell(row=row, column=col, value=(
        f"=IFERROR(AVERAGEIF({ret_range},\">0\")/ABS(AVERAGEIF({ret_range},\"<0\")),\"\")"
    )).font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["calmar"] = row
    ws.cell(row=row, column=col - 1, value="Calmar Ratio").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{md_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["sharpe"] = row
    ws.cell(row=row, column=col - 1, value="Sharpe Ratio").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{av_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    r["sortino"] = row
    ws.cell(row=row, column=col - 1, value="Sortino Ratio").font = LABEL_FONT
    ws.cell(row=row, column=col, value=f"=IFERROR({ar_ref}/{dv_ref},\"\")").font = BLACK
    ws.cell(row=row, column=col).number_format = "0.00"
    row += 1

    row += 1  # spacer
    return row, r


def main():
    print("=== CHAINED ROE/RoCE FILTER vs TOPIX CONSTITUENT BACKTEST (EXCEL ONLY) ===")

    # 1. Load Filter universe
    filter_y1_file = STOCKS_FILE  # confirmed 2024 filter list
    filter_y2_file = find_filter_year2_file()
    if filter_y1_file is None or filter_y2_file is None:
        print("Stopping due to missing filter files.")
        return

    filter_y1_codes = load_universe_from(filter_y1_file)
    filter_y2_codes = load_universe_from(filter_y2_file)
    if not filter_y1_codes or not filter_y2_codes:
        print("Stopping due to empty filter lists.")
        return

    print(f"Filter Year 1 codes: {len(filter_y1_codes):,}")
    print(f"Filter Year 2 codes: {len(filter_y2_codes):,}")

    # 2. Load TOPIX constituent universe
    topix_y1_file, topix_y2_file = find_topix_constituent_files()
    if topix_y1_file is None or topix_y2_file is None:
        print("Stopping due to missing TOPIX constituent files.")
        return

    topix_y1_codes = load_universe_from(topix_y1_file)
    topix_y2_codes = load_universe_from(topix_y2_file)
    if not topix_y1_codes or not topix_y2_codes:
        print("Stopping due to empty TOPIX constituent lists.")
        return

    print(f"TOPIX Year 1 constituent codes: {len(topix_y1_codes):,}")
    print(f"TOPIX Year 2 constituent codes: {len(topix_y2_codes):,}")

    # 3. Load daily prices for ALL required stock codes
    all_codes = sorted(set(filter_y1_codes) | set(filter_y2_codes) | set(topix_y1_codes) | set(topix_y2_codes))
    print(f"\nLoading stock prices from {STOCK_PRICES_FILE.name} for {len(all_codes):,} total unique stocks ...")
    stock_series = load_stock_prices(all_codes)
    if stock_series is None:
        print("Stopping due to missing stock prices.")
        return

    all_dates = sorted(set().union(*[set(s.keys()) for s in stock_series.values()]))
    if not all_dates:
        print("No price data found. Stopping.")
        return

    entry_date = first_date_on_or_after(all_dates, ENTRY_TARGET)
    rebalance_date = first_date_on_or_after(all_dates, CHECKPOINT_2025)
    final_date = first_date_on_or_after(all_dates, CHECKPOINT_2026) or all_dates[-1]

    if entry_date is None or rebalance_date is None or final_date <= rebalance_date:
        print("Not enough price data for full 2-year window. Stopping.")
        return

    print(f"\nSimulation Dates:")
    print(f"  Entry date:     {entry_date}")
    print(f"  Rebalance date: {rebalance_date} (End Year 1 / Start Year 2)")
    print(f"  Final date:     {final_date}")

    # 4. Build chained portfolios using IDENTICAL code paths
    print("\nSimulating ROE/RoCE Filter Portfolio (chained) ...")
    filter_combined, filter_diag = build_chained_portfolio(
        stock_series, filter_y1_codes, filter_y2_codes, entry_date, rebalance_date, final_date, all_dates)
    if filter_combined is None:
        print("Filter portfolio build failed. Stopping.")
        return
    print(f"  Year 1: {filter_diag['phase1_stocks_used']}/{filter_diag['phase1_universe_size']} stocks, "
          f"Rs {filter_diag['phase1_start_capital']:,.2f} -> Rs {filter_diag['phase1_end_value']:,.2f}")
    print(f"  Year 2: {filter_diag['phase2_stocks_used']}/{filter_diag['phase2_universe_size']} stocks, "
          f"Rs {filter_diag['phase2_start_capital']:,.2f} -> Rs {filter_diag['phase2_end_value']:,.2f}")

    print("\nSimulating TOPIX Constituent Portfolio (chained equal-weight) ...")
    topix_combined, topix_diag = build_chained_portfolio(
        stock_series, topix_y1_codes, topix_y2_codes, entry_date, rebalance_date, final_date, all_dates)
    if topix_combined is None:
        print("TOPIX constituent portfolio build failed. Stopping.")
        return
    print(f"  Year 1: {topix_diag['phase1_stocks_used']}/{topix_diag['phase1_universe_size']} stocks, "
          f"Rs {topix_diag['phase1_start_capital']:,.2f} -> Rs {topix_diag['phase1_end_value']:,.2f}")
    print(f"  Year 2: {topix_diag['phase2_stocks_used']}/{topix_diag['phase2_universe_size']} stocks, "
          f"Rs {topix_diag['phase2_start_capital']:,.2f} -> Rs {topix_diag['phase2_end_value']:,.2f}")

    # 5. Build Excel Workbook
    wb = Workbook()
    wb.remove(wb.active)

    date_to_row = build_daily_values_sheet(wb, entry_date, rebalance_date, final_date, filter_combined, topix_combined)

    entry_row = date_to_row[entry_date]
    rebalance_row = date_to_row[rebalance_date]
    final_row = date_to_row[final_date]

    ws_summary = wb.create_sheet("Summary", 0)
    ws_summary.cell(row=1, column=1, value="ROE/RoCE Filter Portfolio  vs  TOPIX Index Constituents (chained equal-weight)").font = Font(
        name=FONT_NAME, bold=True, size=13)
    ws_summary.cell(row=2, column=1, value=(
        "Year 2's Initial Capital is a live formula pointing at Year 1's Final Capital in the same "
        "column — actual liquidation value carries forward, no fresh capital is injected."
    )).font = NOTE_FONT
    ws_summary.column_dimensions["A"].width = 28
    ws_summary.column_dimensions["B"].width = 20
    ws_summary.column_dimensions["C"].width = 4
    ws_summary.column_dimensions["D"].width = 30
    ws_summary.column_dimensions["E"].width = 20

    # ---- Filter portfolio: column B, labels in A ----
    row = 4
    filt_y1_dates = [d for d in date_to_row if entry_date <= d <= rebalance_date]
    filt_y1_dates.sort()
    filt_y1_dd = dd_info_for_window(filter_combined, filt_y1_dates)
    row, r_y1 = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Year 1 (2024 list)",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=entry_row, end_row=rebalance_row, dd_info=filt_y1_dd)

    filt_y2_dates = [d for d in date_to_row if rebalance_date <= d <= final_date]
    filt_y2_dates.sort()
    filt_y2_dd = dd_info_for_window(filter_combined, filt_y2_dates)
    prior_fc_ref = f"B{r_y1['final_capital']}"
    row, r_y2 = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Year 2 (2025 list, reinvested)",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=rebalance_row, end_row=final_row, dd_info=filt_y2_dd,
        prior_final_capital_ref=prior_fc_ref)

    filt_full_dates = [d for d in date_to_row if entry_date <= d <= final_date]
    filt_full_dates.sort()
    filt_full_dd = dd_info_for_window(filter_combined, filt_full_dates)
    row, r_full = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Full 2-Year Combined",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=entry_row, end_row=final_row, dd_info=filt_full_dd)

    # ---- TOPIX constituent portfolio: column E, labels in D ----
    row2 = 4
    topix_y1_dd = dd_info_for_window(topix_combined, filt_y1_dates)
    row2, tr_y1 = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Year 1 (2024 list)",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=entry_row, end_row=rebalance_row, dd_info=topix_y1_dd)

    topix_y2_dd = dd_info_for_window(topix_combined, filt_y2_dates)
    topix_prior_fc_ref = f"E{tr_y1['final_capital']}"
    row2, tr_y2 = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Year 2 (2025 list, reinvested)",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=rebalance_row, end_row=final_row, dd_info=topix_y2_dd,
        prior_final_capital_ref=topix_prior_fc_ref)

    topix_full_dd = dd_info_for_window(topix_combined, filt_full_dates)
    row2, tr_full = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Full 2-Year Combined",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=entry_row, end_row=final_row, dd_info=topix_full_dd)

    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TOPIXIMP_DIR / "chained_backtest_report.xlsx"
    wb.save(out_path)
    print(f"\nExcel workbook saved cleanly to: {out_path}")


if __name__ == "__main__":
    main()
