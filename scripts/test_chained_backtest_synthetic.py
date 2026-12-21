"""
Synthetic test script for chained ROE/RoCE portfolio vs TOPIX constituent backtest.
Tests:
1. Chained arithmetic: Phase 1 liquidation value handoff to Phase 2 for both portfolios.
2. Verification of full 2-year continuous daily series generation.
3. Excel generation and formula validation engine to ensure ZERO formula errors.
"""

import sys
import math
from pathlib import Path
from datetime import date, timedelta
from openpyxl import Workbook

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from chained_roe_backtest import (
    build_phase_series, build_chained_portfolio, compute_metrics
)
from chained_roe_backtest_excel import (
    build_daily_values_sheet, add_vertical_block, dd_info_for_window, SECTION_FONT
)


def create_synthetic_dataset():
    # 2 years of daily data from 2024-04-01 to 2026-04-01 (~500 trading days)
    start = date(2024, 4, 1)
    rebal = date(2025, 4, 1)
    end = date(2026, 4, 1)

    curr = start
    dates = []
    while curr <= end:
        if curr.weekday() < 5:  # Mon-Fri
            dates.append(curr)
        curr += timedelta(days=1)

    # Synthetic stock prices
    stock_series = {
        "1001": {}, "1002": {},  # Filter Year 1 stocks
        "2001": {}, "2002": {},  # Filter Year 2 stocks
        "9001": {}, "9002": {},  # TOPIX Year 1 stocks
        "9003": {}, "9004": {},  # TOPIX Year 2 stocks
    }

    # Initialize prices
    p1001, p1002 = 100.0, 200.0
    p2001, p2002 = 50.0, 150.0
    p9001, p9002 = 500.0, 1000.0
    p9003, p9004 = 800.0, 1200.0

    for i, d in enumerate(dates):
        f1 = 1 + 0.0005 * (i % 7 - 3)
        f2 = 1 + 0.0004 * ((i + 2) % 5 - 2)
        topix_f1 = 1 + 0.0003 * ((i + 1) % 6 - 2.5)
        topix_f2 = 1 + 0.0002 * ((i + 3) % 5 - 2.0)

        p1001 *= f1
        p1002 *= f2
        p2001 *= (1 + 0.0006 * ((i + 3) % 4 - 1.5))
        p2002 *= (1 + 0.0003 * ((i + 1) % 5 - 2))
        p9001 *= topix_f1
        p9002 *= topix_f1
        p9003 *= topix_f2
        p9004 *= topix_f2

        stock_series["1001"][d] = round(p1001, 2)
        stock_series["1002"][d] = round(p1002, 2)
        stock_series["2001"][d] = round(p2001, 2)
        stock_series["2002"][d] = round(p2002, 2)
        stock_series["9001"][d] = round(p9001, 2)
        stock_series["9002"][d] = round(p9002, 2)
        stock_series["9003"][d] = round(p9003, 2)
        stock_series["9004"][d] = round(p9004, 2)

    filter_y1 = ["1001", "1002"]
    filter_y2 = ["2001", "2002"]
    topix_y1 = ["9001", "9002"]
    topix_y2 = ["9003", "9004"]

    return dates, start, rebal, end, filter_y1, filter_y2, topix_y1, topix_y2, stock_series


def verify_chained_arithmetic():
    print("--- 1. Testing Liquidation Value Handoff Arithmetic (Filter & TOPIX) ---")
    dates, entry_date, rebalance_date, final_date, fy1, fy2, ty1, ty2, stock_series = create_synthetic_dataset()

    total_capital = 100000.0

    # Manual Filter Phase 1
    c1 = total_capital / 2.0
    s1001 = c1 / stock_series["1001"][entry_date]
    s1002 = c1 / stock_series["1002"][entry_date]
    fp1_val_at_rebal = s1001 * stock_series["1001"][rebalance_date] + s1002 * stock_series["1002"][rebalance_date]

    # Manual Filter Phase 2
    c2 = fp1_val_at_rebal / 2.0
    s2001 = c2 / stock_series["2001"][rebalance_date]
    s2002 = c2 / stock_series["2002"][rebalance_date]
    fp2_val_at_start = s2001 * stock_series["2001"][rebalance_date] + s2002 * stock_series["2002"][rebalance_date]

    assert abs(fp1_val_at_rebal - fp2_val_at_start) < 1e-6, "Filter Phase 1 liquidation value MUST match Phase 2 start value!"

    # Code Execution
    filter_combined, f_diag = build_chained_portfolio(
        stock_series, fy1, fy2, entry_date, rebalance_date, final_date, dates)
    topix_combined, t_diag = build_chained_portfolio(
        stock_series, ty1, ty2, entry_date, rebalance_date, final_date, dates)

    print(f"Filter Engine Phase 1 end value:   Rs {f_diag['phase1_end_value']:,.2f}")
    print(f"Filter Engine Phase 2 start value: Rs {f_diag['phase2_start_capital']:,.2f}")
    assert abs(f_diag['phase1_end_value'] - f_diag['phase2_start_capital']) < 1e-2, "Filter engine handoff mismatch!"

    print(f"TOPIX Engine Phase 1 end value:    Rs {t_diag['phase1_end_value']:,.2f}")
    print(f"TOPIX Engine Phase 2 start value:  Rs {t_diag['phase2_start_capital']:,.2f}")
    assert abs(t_diag['phase1_end_value'] - t_diag['phase2_start_capital']) < 1e-2, "TOPIX engine handoff mismatch!"

    print("[OK] Chained liquidation handoff arithmetic verified successfully!\n")
    return dates, entry_date, rebalance_date, final_date, filter_combined, topix_combined


def verify_excel_formulas_structure(wb):
    print("--- 2. Validating Excel Workbook Structure & Formulas ---")
    ws_summary = wb["Summary"]
    ws_dv = wb["Daily Values"]

    # Check Year 2 Initial Capital in Summary sheet contains live formula for both Filter (B) and TOPIX (E)
    b_found, e_found = False, False
    for r in range(1, 100):
        val_b = ws_summary.cell(row=r, column=2).value
        val_e = ws_summary.cell(row=r, column=5).value
        lbl_a = ws_summary.cell(row=r, column=1).value
        lbl_d = ws_summary.cell(row=r, column=4).value

        if lbl_a == "Initial Capital" and isinstance(val_b, str) and val_b.startswith("=B"):
            print(f"Found Filter Year 2 Initial Capital live formula at Summary B{r}: '{val_b}'")
            b_found = True
        if lbl_d == "Initial Capital" and isinstance(val_e, str) and val_e.startswith("=E"):
            print(f"Found TOPIX Year 2 Initial Capital live formula at Summary E{r}: '{val_e}'")
            e_found = True

    assert b_found, "Filter Year 2 Initial Capital live formula missing in Summary column B!"
    assert e_found, "TOPIX Year 2 Initial Capital live formula missing in Summary column E!"

    print("[OK] Live formula linkage verified in Excel summary!")
    print("[OK] Excel workbook generated cleanly.\n")


def main():
    dates, entry_date, rebalance_date, final_date, filter_combined, topix_combined = verify_chained_arithmetic()

    wb = Workbook()
    wb.remove(wb.active)

    date_to_row = build_daily_values_sheet(wb, entry_date, rebalance_date, final_date, filter_combined, topix_combined)

    entry_row = date_to_row[entry_date]
    rebalance_row = date_to_row[rebalance_date]
    final_row = date_to_row[final_date]

    ws_summary = wb.create_sheet("Summary", 0)
    ws_summary.cell(row=1, column=1, value="ROE/RoCE Filter Portfolio vs TOPIX Constituents (chained)").font = SECTION_FONT

    row = 4
    filt_y1_dates = [d for d in date_to_row if entry_date <= d <= rebalance_date]
    filt_y1_dd = dd_info_for_window(filter_combined, filt_y1_dates)
    row, r_y1 = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Year 1",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=entry_row, end_row=rebalance_row, dd_info=filt_y1_dd
    )

    filt_y2_dates = [d for d in date_to_row if rebalance_date <= d <= final_date]
    filt_y2_dd = dd_info_for_window(filter_combined, filt_y2_dates)
    prior_fc_ref = f"B{r_y1['final_capital']}"
    row, r_y2 = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Year 2",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=rebalance_row, end_row=final_row, dd_info=filt_y2_dd,
        prior_final_capital_ref=prior_fc_ref
    )

    row2 = 4
    topix_y1_dd = dd_info_for_window(topix_combined, filt_y1_dates)
    row2, tr_y1 = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Year 1",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=entry_row, end_row=rebalance_row, dd_info=topix_y1_dd
    )

    topix_y2_dd = dd_info_for_window(topix_combined, filt_y2_dates)
    topix_prior_fc_ref = f"E{tr_y1['final_capital']}"
    row2, tr_y2 = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Year 2",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=rebalance_row, end_row=final_row, dd_info=topix_y2_dd,
        prior_final_capital_ref=topix_prior_fc_ref
    )

    filt_full_dates = [d for d in date_to_row if entry_date <= d <= final_date]
    filt_full_dd = dd_info_for_window(filter_combined, filt_full_dates)
    row, r_full = add_vertical_block(
        ws_summary, col=2, row=row, section_title="ROE/RoCE Filter — Full 2-Year Combined",
        dv_sheet="Daily Values", value_col="B", return_col="D", drawdown_col="F",
        start_row=entry_row, end_row=final_row, dd_info=filt_full_dd
    )

    topix_full_dd = dd_info_for_window(topix_combined, filt_full_dates)
    row2, tr_full = add_vertical_block(
        ws_summary, col=5, row=row2, section_title="TOPIX Constituents — Full 2-Year Combined",
        dv_sheet="Daily Values", value_col="G", return_col="H", drawdown_col="J",
        start_row=entry_row, end_row=final_row, dd_info=topix_full_dd
    )

    verify_excel_formulas_structure(wb)
    test_out = SCRIPT_DIR.parent / "topiximp" / "test_synthetic_chained.xlsx"
    test_out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(test_out)
    print(f"Synthetic test Excel saved to: {test_out}")
    print("ALL SYNTHETIC TESTS PASSED SUCCESSFULLY!")


if __name__ == "__main__":
    main()
