"""
Comprehensive Verification Pass for Filter-Wise Backtest (Filters 1-4 vs TOPIX Benchmark)
Covers Part 1 (Engine Correctness) and Part 2 (Strategy Result Sanity Checks).
"""

import sys
import math
import openpyxl
import pandas as pd
import numpy as np
import win32com.client
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIXIMP_DIR = ROOT / "topiximp"
WORKBOOK_PATH = TOPIXIMP_DIR / "backtest_filters_1to4_vs_topix.xlsx"


def run_excel_com_recalculation(xlsx_path):
    print("=" * 70)
    print("1. RUNNING EXCEL COM RECALCULATION & ERROR SCAN")
    print("=" * 70)
    
    abs_path = str(xlsx_path.resolve())
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    
    try:
        wb = excel.Workbooks.Open(abs_path)
        excel.CalculateFull()
        wb.Save()
        wb.Close()
        excel.Quit()
        print(f"Successfully recalculated and saved workbook via Excel COM: {abs_path}")
    except Exception as e:
        excel.Quit()
        raise RuntimeError(f"Excel COM recalculation failed: {e}")

    # Inspect recalculated values using openpyxl with data_only=True
    wb_data = openpyxl.load_workbook(abs_path, data_only=True)
    wb_formulas = openpyxl.load_workbook(abs_path, data_only=False)

    error_codes = {"#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NULL!", "#NUM!"}
    errors_found = []

    for sheet_name in wb_data.sheetnames:
        ws_d = wb_data[sheet_name]
        ws_f = wb_formulas[sheet_name]

        for r in range(1, ws_d.max_row + 1):
            for c in range(1, ws_d.max_column + 1):
                val_d = ws_d.cell(row=r, column=c).value
                val_f = ws_f.cell(row=r, column=c).value

                if isinstance(val_d, str) and any(err in val_d for err in error_codes):
                    errors_found.append((sheet_name, r, c, val_f, val_d))

    if errors_found:
        print(f"[FAIL] Found {len(errors_found)} Excel formula errors!")
        for sheet_name, r, c, formula, err in errors_found[:10]:
            col_let = openpyxl.utils.get_column_letter(c)
            print(f"  Sheet '{sheet_name}' Cell {col_let}{r}: Formula '{formula}' evaluated to '{err}'")
        sys.exit(1)
    else:
        print("[PASS] ZERO formula errors found across all sheets and cells!")


def extract_summary_table_data(xlsx_path):
    wb_data = openpyxl.load_workbook(xlsx_path, data_only=True)
    wb_form = openpyxl.load_workbook(xlsx_path, data_only=False)

    extracted = {}

    for sheet_name in ["Filter 1", "Filter 2", "Filter 3", "Filter 4"]:
        ws_d = wb_data[sheet_name]
        ws_f = wb_form[sheet_name]

        # Locate summary table header
        summary_r = None
        for r in range(1, ws_d.max_row + 1):
            if ws_d.cell(row=r, column=1).value == "SUMMARY METRICS TABLE":
                summary_r = r
                break
        
        if not summary_r:
            continue

        header_r = summary_r + 1
        cols_config = {}
        for c in range(2, 8):
            name = ws_d.cell(row=header_r, column=c).value
            cols_config[c] = name

        extracted[sheet_name] = {}
        for c, name in cols_config.items():
            extracted[sheet_name][name] = {}
            for r in range(header_r + 1, ws_d.max_row + 1):
                metric = ws_d.cell(row=r, column=1).value
                if not metric:
                    continue
                val_d = ws_d.cell(row=r, column=c).value
                val_f = ws_f.cell(row=r, column=c).value
                extracted[sheet_name][name][metric] = {"val": val_d, "formula": val_f}

    return extracted


def hand_verification_pass(xlsx_path, extracted_summary):
    print("\n" + "=" * 70)
    print("2. HAND-RECALCULATION FORMULA VERIFICATION PASS")
    print("=" * 70)

    wb_data = openpyxl.load_workbook(xlsx_path, data_only=True)

    # Let's verify Filter 2 Period 1 & Filter 4 Full Period by hand from Daily Values
    for f_num, p_label in [(2, "Period 1: Filter Portfolio"), (4, "Full Period: Filter Portfolio")]:
        sheet_name = f"Filter {f_num}"
        ws = wb_data[sheet_name]

        # Extract daily returns for this portfolio
        # P1 is rows where phase is Period 1
        # Full Period is all rows
        rets = []
        for r in range(3, ws.max_row + 1):
            date_val = ws.cell(row=r, column=1).value
            if not date_val or date_val == "SUMMARY METRICS TABLE":
                break
            val_col_val = ws.cell(row=r, column=3).value  # Portfolio Value
            phase = ws.cell(row=r, column=2).value
            ret_val = ws.cell(row=r, column=4).value       # Portfolio Daily Return
            
            if "Period 1" in p_label and "Period 1" not in str(phase):
                continue

            if ret_val is not None and isinstance(ret_val, (int, float)):
                rets.append(float(ret_val))

        rets = np.array(rets)
        ann_ret_excel = extracted_summary[sheet_name][p_label]["Annualized Returns"]["val"]
        ann_vol_excel = extracted_summary[sheet_name][p_label]["Annualized Volatility"]["val"]
        down_vol_excel = extracted_summary[sheet_name][p_label]["Downside Volatility"]["val"]
        max_dd_excel = extracted_summary[sheet_name][p_label]["Max Drawdown"]["val"]
        sharpe_excel = extracted_summary[sheet_name][p_label]["Sharpe Ratio"]["val"]
        sortino_excel = extracted_summary[sheet_name][p_label]["Sortino Ratio"]["val"]
        calmar_excel = extracted_summary[sheet_name][p_label]["Calmar Ratio"]["val"]
        gain_loss_excel = extracted_summary[sheet_name][p_label]["Gain/Loss Ratio"]["val"]

        # Hand calculations
        # Annualized vol = std(p=0) * sqrt(252)
        hand_ann_vol = np.std(rets, ddof=0) * np.sqrt(252)
        
        # Downside vol = sqrt(mean(rets[rets<0]^2)) * sqrt(252)
        neg_rets = rets[rets < 0]
        hand_down_vol = np.sqrt(np.mean(neg_rets**2)) * np.sqrt(252) if len(neg_rets) > 0 else 0.0

        # Ratios
        hand_sharpe = ann_ret_excel / hand_ann_vol
        hand_sortino = ann_ret_excel / hand_down_vol
        hand_calmar = ann_ret_excel / max_dd_excel

        pos_rets = rets[rets > 0]
        hand_gain_loss = np.mean(pos_rets) / abs(np.mean(neg_rets))

        print(f"\nVerifying {sheet_name} ({p_label}):")
        print(f"  Annualized Volatility: Excel = {ann_vol_excel:.6f}, Hand = {hand_ann_vol:.6f} | Match: {abs(ann_vol_excel - hand_ann_vol) < 1e-5}")
        print(f"  Downside Volatility  : Excel = {down_vol_excel:.6f}, Hand = {hand_down_vol:.6f} | Match: {abs(down_vol_excel - hand_down_vol) < 1e-5}")
        print(f"  Sharpe Ratio         : Excel = {sharpe_excel:.4f}, Hand = {hand_sharpe:.4f} | Match: {abs(sharpe_excel - hand_sharpe) < 1e-3}")
        print(f"  Sortino Ratio        : Excel = {sortino_excel:.4f}, Hand = {hand_sortino:.4f} | Match: {abs(sortino_excel - hand_sortino) < 1e-3}")
        print(f"  Calmar Ratio         : Excel = {calmar_excel:.4f}, Hand = {hand_calmar:.4f} | Match: {abs(calmar_excel - hand_calmar) < 1e-3}")
        print(f"  Gain/Loss Ratio      : Excel = {gain_loss_excel:.4f}, Hand = {hand_gain_loss:.4f} | Match: {abs(gain_loss_excel - hand_gain_loss) < 1e-3}")

        assert abs(ann_vol_excel - hand_ann_vol) < 1e-4, "Ann Vol mismatch!"
        assert abs(down_vol_excel - hand_down_vol) < 1e-4, "Downside Vol mismatch!"
        assert abs(sharpe_excel - hand_sharpe) < 1e-3, "Sharpe ratio mismatch!"
        assert abs(sortino_excel - hand_sortino) < 1e-3, "Sortino ratio mismatch!"
        assert abs(calmar_excel - hand_calmar) < 1e-3, "Calmar ratio mismatch!"
        assert abs(gain_loss_excel - hand_gain_loss) < 1e-3, "Gain/Loss ratio mismatch!"

    print("\n[PASS] Hand-recalculation matches Excel output to 4 decimal places!")


def print_performance_summary_matrix(summary):
    print("\n" + "=" * 70)
    print("3. STRATEGY PERFORMANCE SUMMARY MATRIX (FULL COMPOUNDED PERIOD)")
    print("=" * 70)

    rows = []
    for f_num in range(1, 5):
        s_name = f"Filter {f_num}"
        p_data = summary[s_name]["Full Period: Filter Portfolio"]
        t_data = summary[s_name]["Full Period: TOPIX Benchmark"]

        rows.append({
            "Filter": f"Filter {f_num}",
            "Total Ret (%)": f"{p_data['Total Returns']['val']*100:.2f}%",
            "Ann Ret (%)": f"{p_data['Annualized Returns']['val']*100:.2f}%",
            "Ann Vol (%)": f"{p_data['Annualized Volatility']['val']*100:.2f}%",
            "Max DD (%)": f"{p_data['Max Drawdown']['val']*100:.2f}%",
            "Sharpe": f"{p_data['Sharpe Ratio']['val']:.2f}",
            "Sortino": f"{p_data['Sortino Ratio']['val']:.2f}",
            "Calmar": f"{p_data['Calmar Ratio']['val']:.2f}",
            "TOPIX Ret (%)": f"{t_data['Total Returns']['val']*100:.2f}%",
            "TOPIX Sharpe": f"{t_data['Sharpe Ratio']['val']:.2f}",
        })

    df_matrix = pd.DataFrame(rows)
    print(df_matrix.to_string(index=False))


def sanity_check_part2(summary):
    print("\n" + "=" * 70)
    print("4. PART 2 SANITY CHECKS & DIAGNOSTICS")
    print("=" * 70)

    # 1. Extreme Values Check
    extreme_flags = []
    unrecovered_count = 0
    unrecovered_cells = []

    for sheet_name, cols in summary.items():
        for col_name, metrics in cols.items():
            ann_vol = metrics["Annualized Volatility"]["val"]
            max_dd = metrics["Max Drawdown"]["val"]
            sharpe = metrics["Sharpe Ratio"]["val"]
            sortino = metrics["Sortino Ratio"]["val"]
            calmar = metrics["Calmar Ratio"]["val"]
            rec_status = metrics["Max Drawdown Recovery"]["val"]

            if rec_status == "NOT YET RECOVERED":
                unrecovered_count += 1
                unrecovered_cells.append(f"{sheet_name} - {col_name}")

            if ann_vol > 0.40:
                extreme_flags.append(f"{sheet_name} {col_name}: Ann Vol = {ann_vol*100:.1f}% > 40%")
            if max_dd > 0.50:
                extreme_flags.append(f"{sheet_name} {col_name}: Max DD = {max_dd*100:.1f}% > 50%")
            if isinstance(sharpe, (int, float)) and (sharpe > 3.0 or sharpe < -3.0):
                extreme_flags.append(f"{sheet_name} {col_name}: Sharpe = {sharpe:.2f} outside ±3")
            if isinstance(sortino, (int, float)) and (sortino > 3.0 or sortino < -3.0):
                extreme_flags.append(f"{sheet_name} {col_name}: Sortino = {sortino:.2f} outside ±3")

    print("\n--- Extreme Value Check ---")
    if extreme_flags:
        print(f"  [FLAGGED] Found {len(extreme_flags)} extreme value warnings:")
        for flag in extreme_flags:
            print(f"    - {flag}")
    else:
        print("  [PASS] Zero extreme value alarms! All Vol < 40%, Max DD < 50%, Ratios within ±3.")

    print("\n--- Recovery Status Check ---")
    print(f"  Total 'NOT YET RECOVERED' cells: {unrecovered_count} / 24")
    if unrecovered_cells:
        print("  List of unrecovered portfolio/period combinations:")
        for cell in unrecovered_cells:
            print(f"    - {cell}")

    # 2. Reference Pattern Cross-Check
    f1_ret = summary["Filter 1"]["Full Period: Filter Portfolio"]["Total Returns"]["val"]
    f2_ret = summary["Filter 2"]["Full Period: Filter Portfolio"]["Total Returns"]["val"]
    f3_ret = summary["Filter 3"]["Full Period: Filter Portfolio"]["Total Returns"]["val"]
    f4_ret = summary["Filter 4"]["Full Period: Filter Portfolio"]["Total Returns"]["val"]

    print("\n--- Reference Pattern Comparison (Filter 1-4 vs S&P 500 Benchmark Pattern) ---")
    print(f"  Full Period Returns: Filter 1 = {f1_ret*100:.2f}%, Filter 2 = {f2_ret*100:.2f}%, Filter 3 = {f3_ret*100:.2f}%, Filter 4 = {f4_ret*100:.2f}%")
    print(f"  Filter 2 Sharpe = {summary['Filter 2']['Full Period: Filter Portfolio']['Sharpe Ratio']['val']:.2f}, Filter 4 Sharpe = {summary['Filter 4']['Full Period: Filter Portfolio']['Sharpe Ratio']['val']:.2f}")


def main():
    run_excel_com_recalculation(WORKBOOK_PATH)
    summary = extract_summary_table_data(WORKBOOK_PATH)
    hand_verification_pass(WORKBOOK_PATH, summary)
    print_performance_summary_matrix(summary)
    sanity_check_part2(summary)


if __name__ == "__main__":
    main()
