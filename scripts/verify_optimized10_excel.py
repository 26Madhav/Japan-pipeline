"""
Formula and Excel COM Verification Script for:
topiximp/backtest_optimized10_vs_all33_vs_topix_compounded_report.xlsx
"""

import sys
from pathlib import Path
from openpyxl import load_workbook
import win32com.client

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIXIMP_DIR = ROOT / "topiximp"
XLSX_PATH = TOPIXIMP_DIR / "backtest_optimized10_vs_all33_vs_topix_compounded_report.xlsx"


def verify_structure_and_formulas():
    assert XLSX_PATH.exists(), f"File missing: {XLSX_PATH}"
    print(f"Verifying Excel structure & formulas: {XLSX_PATH.name}")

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

    # Daily Values formula columns: 4, 5, 6 (Opt10), 8, 9, 10 (Filter4), 12, 13, 14 (TOPIX)
    formula_cols = [4, 5, 6, 8, 9, 10, 12, 13, 14]
    dv_formula_count = 0
    for r in range(2, dv_max_row + 1):
        for c in formula_cols:
            val = ws_dv.cell(row=r, column=c).value
            if r == 2 and c in [4, 8, 12]:
                continue  # Row 2 daily return is blank
            assert isinstance(val, str) and val.startswith("="), f"Row {r} Col {c} expected formula, got {val}"
            dv_formula_count += 1

    print(f"   [OK] Validated {dv_formula_count} live formulas in 'Daily Values' sheet.")

    print("\n2. Verifying 'Summary' Sheet (9 Columns):")
    assert ws_summary.max_row >= 20, f"Expected at least 20 rows in Summary, got {ws_summary.max_row}"

    summary_formula_count = 0
    stdev_p_bad_count = 0
    stdevp_good_count = 0
    sumproduct_count = 0

    p2_opt10_linked = False
    p2_f4_linked = False
    p2_topix_linked = False

    for col in range(2, 11):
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
                if col == 5:  # Period 2 Opt10
                    assert val == "=B5", f"Period 2 Opt10 Initial Capital should be '=B5', got {val}"
                    p2_opt10_linked = True
                elif col == 6:  # Period 2 Filter4
                    assert val == "=C5", f"Period 2 Filter4 Initial Capital should be '=C5', got {val}"
                    p2_f4_linked = True
                elif col == 7:  # Period 2 TOPIX
                    assert val == "=D5", f"Period 2 TOPIX Initial Capital should be '=D5', got {val}"
                    p2_topix_linked = True

    print(f"   [OK] Validated {summary_formula_count} live formulas across 9 summary columns.")
    print(f"   [OK] STDEV.P (forbidden Excel 2010+ formula) count: {stdev_p_bad_count}")
    print(f"   [OK] STDEVP (valid Excel 2007 formula) count: {stdevp_good_count}")
    print(f"   [OK] SUMPRODUCT downside volatility formula count: {sumproduct_count}")
    print(f"   [OK] Period 2 Opt10 Initial Capital formula linked to Period 1 Final Capital (=B5): {p2_opt10_linked}")
    print(f"   [OK] Period 2 Filter4 Initial Capital formula linked to Period 1 Final Capital (=C5): {p2_f4_linked}")
    print(f"   [OK] Period 2 TOPIX Initial Capital formula linked to Period 1 Final Capital (=D5): {p2_topix_linked}")

    assert stdev_p_bad_count == 0, "Found forbidden _xlfn.STDEV.P formulas!"
    assert stdevp_good_count == 9, f"Expected 9 STDEVP formulas, got {stdevp_good_count}"
    assert sumproduct_count == 9, f"Expected 9 SUMPRODUCT downside vol formulas, got {sumproduct_count}"

    print("\n3. Verifying Cell Comments on Max Drawdown Dates:")
    comment_count = 0
    for col in range(2, 11):
        for lbl in ["Max Drawdown Start", "Max Drawdown Trough", "Max Drawdown Recovery"]:
            r = None
            for row_idx in range(2, ws_summary.max_row + 1):
                if ws_summary.cell(row=row_idx, column=1).value == lbl:
                    r = row_idx
                    break
            assert r is not None, f"Missing label {lbl}"
            cell = ws_summary.cell(row=r, column=col)
            assert cell.comment is not None, f"Missing comment on row {r} col {col} ({lbl})"
            comment_count += 1
    print(f"   [OK] Validated {comment_count} cell comments across drawdown date cells.")


def verify_excel_com_recalculation():
    print("\n4. Running Live Excel COM Recalculation & Formula Error Scan ...")
    abs_path = str(XLSX_PATH.resolve())

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(abs_path)
        excel.Calculate()

        error_tokens = ["#VALUE!", "#REF!", "#N/A", "#NAME?", "#DIV/0!", "#NULL!", "#NUM!"]
        errors_found = []

        for sheet_name in ["Daily Values", "Summary"]:
            ws = wb.Worksheets(sheet_name)
            used_range = ws.UsedRange
            vals = used_range.Value
            rows = len(vals)
            cols = len(vals[0]) if rows > 0 else 0

            for r in range(1, rows + 1):
                for c in range(1, cols + 1):
                    v = str(vals[r - 1][c - 1]) if vals[r - 1][c - 1] is not None else ""
                    for err in error_tokens:
                        if err in v:
                            errors_found.append(f"Sheet '{sheet_name}' Cell ({r}, {c}): {v}")

        wb.Close(False)
        excel.Quit()

        if errors_found:
            print("   [FAIL] Formula evaluation errors detected in Excel:")
            for err_msg in errors_found:
                print(f"     - {err_msg}")
            sys.exit(1)
        else:
            print("   [OK] Excel COM recalculation completed cleanly with ZERO formula errors!")

    except Exception as e:
        excel.Quit()
        raise e


if __name__ == "__main__":
    verify_structure_and_formulas()
    verify_excel_com_recalculation()
    print("\n=======================================================")
    print(" ALL VERIFICATIONS PASSED SUCCESSFULLY WITH ZERO ERRORS!")
    print("=======================================================")
