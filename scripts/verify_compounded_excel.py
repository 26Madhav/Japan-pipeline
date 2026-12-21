"""
Formula and Data Verification Script for topiximp/backtest_value_vs_topix_compounded_report.xlsx
"""

import sys
from pathlib import Path
from openpyxl import load_workbook

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIXIMP_DIR = ROOT / "topiximp"
XLSX_PATH = TOPIXIMP_DIR / "backtest_value_vs_topix_compounded_report.xlsx"


def verify_workbook():
    assert XLSX_PATH.exists(), f"File missing: {XLSX_PATH}"
    print(f"Verifying Excel workbook: {XLSX_PATH.name}")

    wb = load_workbook(XLSX_PATH, data_only=False)
    assert "Daily Values" in wb.sheetnames, "Missing 'Daily Values' sheet!"
    assert "Summary" in wb.sheetnames, "Missing 'Summary' sheet!"

    ws_dv = wb["Daily Values"]
    ws_summary = wb["Summary"]

    print("\n1. Verifying 'Daily Values' Sheet:")
    dv_max_row = ws_dv.max_row
    total_dates = dv_max_row - 1
    print(f"   Total daily rows: {total_dates}")
    assert total_dates == 489, f"Expected 489 daily rows, found {total_dates}"

    dv_formula_count = 0
    for r in range(2, dv_max_row + 1):
        # Columns 4, 5, 6, 8, 9, 10 must be formulas
        for c in [4, 5, 6, 8, 9, 10]:
            val = ws_dv.cell(row=r, column=c).value
            if r == 2 and c in [4, 8]:
                continue  # row 2 daily return is blank
            assert isinstance(val, str) and val.startswith("="), f"Row {r} Col {c} expected formula, got {val}"
            dv_formula_count += 1

    print(f"   [OK] Validated {dv_formula_count} live formulas in 'Daily Values' sheet.")

    print("\n2. Verifying 'Summary' Sheet:")
    assert ws_summary.max_row >= 20, f"Expected at least 20 rows in Summary, got {ws_summary.max_row}"

    summary_formula_count = 0
    stdev_p_bad_count = 0
    stdevp_good_count = 0
    sumproduct_count = 0

    p2_val_init_linked = False
    p2_topix_init_linked = False

    for col in range(2, 8):
        col_let = ws_summary.cell(row=1, column=col).column_letter
        for row in range(2, ws_summary.max_row + 1):
            lbl = ws_summary.cell(row=row, column=1).value
            val = ws_summary.cell(row=row, column=col).value

            if isinstance(val, str) and val.startswith("="):
                summary_formula_count += 1
                if "_xlfn.STDEV.P" in val:
                    stdev_p_bad_count += 1
                if "STDEVP(" in val:
                    stdevp_good_count += 1
                if "SUMPRODUCT" in val:
                    sumproduct_count += 1

            # Check Period 2 Initial Capital linkage
            if lbl == "Initial Capital":
                if col == 4:  # Period 2 Value Portfolio
                    assert val == "=B5", f"Period 2 Value Initial Capital should be '=B5', got {val}"
                    p2_val_init_linked = True
                elif col == 5:  # Period 2 TOPIX Benchmark
                    assert val == "=C5", f"Period 2 TOPIX Initial Capital should be '=C5', got {val}"
                    p2_topix_init_linked = True

    print(f"   [OK] Validated {summary_formula_count} live formulas in Summary sheet across 6 columns.")
    print(f"   [OK] STDEV.P (forbidden Excel 2010+ formula) count: {stdev_p_bad_count}")
    print(f"   [OK] STDEVP (valid Excel 2007 formula) count: {stdevp_good_count}")
    print(f"   [OK] SUMPRODUCT downside volatility formula count: {sumproduct_count}")
    print(f"   [OK] Period 2 Value Portfolio Initial Capital formula linked to Period 1 Final Capital (=B5): {p2_val_init_linked}")
    print(f"   [OK] Period 2 TOPIX Benchmark Initial Capital formula linked to Period 1 Final Capital (=C5): {p2_topix_init_linked}")

    assert stdev_p_bad_count == 0, "Found forbidden _xlfn.STDEV.P formulas!"
    assert stdevp_good_count == 6, f"Expected 6 STDEVP formulas, got {stdevp_good_count}"
    assert sumproduct_count == 6, f"Expected 6 SUMPRODUCT downside vol formulas, got {sumproduct_count}"

    print("\n3. Verifying Cell Comments on Max Drawdown Dates:")
    comment_count = 0
    for col in range(2, 8):
        for lbl in ["Max Drawdown Start", "Max Drawdown Trough", "Max Drawdown Recovery"]:
            r = None
            for row_idx in range(2, ws_summary.max_row + 1):
                if ws_summary.cell(row=row_idx, column=1).value == lbl:
                    r = row_idx
                    break
            assert r is not None, f"Missing label {lbl}"
            cell = ws_summary.cell(row=r, column=col)
            assert cell.comment is not None, f"Missing comment on {lbl} cell at Col {col} Row {r}"
            comment_count += 1

    print(f"   [OK] Validated {comment_count} cell comments on Max Drawdown date cells.")

    print("\n========================================================")
    print("ALL WORKBOOK FORMULAS AND STRUCTURE VALIDATED WITH ZERO ERRORS!")
    print("========================================================\n")


if __name__ == "__main__":
    verify_workbook()
