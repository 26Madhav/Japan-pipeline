"""
Filter 1 rejection diagnostic report — for every stock in the TOPIX universe,
determines EXACTLY why it failed Filter 1 (3-Year Data Availability), field
by field, so the ~1,033 rejected stocks can be manually checked for data
availability instead of just seeing a pass/fail count.

Filter 1 has two stages (matches the rest of this pipeline):
    Stage A: real TOPIX index member in EVERY year of the window (e.g.
             2021, 2022, 2023 for the 2024 entry).
    Stage B: complete ROE, ROCE, PE, PB, PS data for EVERY year of the
             same window.

For each rejected stock, this reports the SPECIFIC reason:
    - Which membership year(s) it failed, if Stage A is the problem
    - Which exact field(s) (e.g. "ROE_2022", "PS_2023") are missing, if
      Stage B is the problem — not just "incomplete data"

Does NOT re-run the full pipeline — only re-derives the Filter 1 pass/fail
logic for diagnostic purposes, using the same raw files Filter 1 itself
uses (universe, membership, ROE/ROCE/PE/PB/PS).

Output: one Excel file, two sheets:
    "All Stocks"      - every stock in the universe, pass/fail + reason
    "Rejected Detail"  - only the rejected stocks, for manual review

ASSUMPTIONS TO CONFIRM
--------------------------------------------------------------------------
1. File paths below match your topix/ folder layout.
2. YEARS below is set to [2021, 2022, 2023] (the window feeding the 2024
   entry) since that's the window your 1,280-stock Filter 1 result came
   from — change to [2022, 2023, 2024] if you want the 2025-entry window
   diagnosed instead.
3. This script has NOT been run against your real data in this session —
   run it locally and check the printed diagnostics before trusting output.
"""

import os
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font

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

YEARS = [2021, 2022, 2023]   # the window feeding the 2024 entry — change if diagnosing 2025 entry

OUT_FILE = os.path.join(TOPIXIMP_DIR, "filter1_rejection_diagnostic.xlsx")


# ---------------------------------------------------------------------------
# Helpers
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


def main():
    print(f"Diagnosing Filter 1 rejections for years {YEARS} ...")

    universe = pd.read_csv(UNIVERSE_FILE, dtype={"Code": str})
    membership = pd.read_csv(MEMBERSHIP_FILE, dtype={"Code": str})
    roe = pd.read_csv(ROE_FILE, dtype={"Code": str})
    roce = pd.read_csv(ROCE_FILE, dtype={"Code": str})
    pepbps = pd.read_csv(PEPBPS_FILE, dtype={"Code": str})
    print(f"  Universe: {len(universe)} stocks")

    mem_cols = [f"TOPIX_{y}" for y in YEARS]
    roe_cols = [f"ROE_{y}" for y in YEARS]
    roce_cols = [f"ROCE_{y}" for y in YEARS]
    pe_cols = [f"PE_{y}" for y in YEARS]
    pb_cols = [f"PB_{y}" for y in YEARS]
    ps_cols = [f"PS_{y}" for y in YEARS]

    missing_mem_cols = [c for c in mem_cols if c not in membership.columns]
    if missing_mem_cols:
        print(f"  WARNING: membership file missing columns {missing_mem_cols} — check schema.")

    mem_idx = membership.set_index("Code") if "Code" in membership.columns else None
    roe_idx = roe.set_index("Code")
    roce_idx = roce.set_index("Code")
    pepbps_idx = pepbps.set_index("Code")

    rows = []
    for _, urow in universe.iterrows():
        code = urow["Code"]
        company = urow.get("CompanyName", "")

        # --- Stage A: TOPIX membership every year ---
        failed_membership_years = []
        stage_a_pass = True
        if mem_idx is not None and code in mem_idx.index and not missing_mem_cols:
            for y, col in zip(YEARS, mem_cols):
                val = mem_idx.loc[code, col]
                if not _is_member_value(val):
                    failed_membership_years.append(y)
            stage_a_pass = len(failed_membership_years) == 0
        elif mem_idx is None or code not in mem_idx.index:
            stage_a_pass = False
            failed_membership_years = list(YEARS)   # can't confirm any year -> treat all as failed

        # --- Stage B: complete ROE/ROCE/PE/PB/PS every year ---
        missing_fields = []
        if code in roe_idx.index:
            for y, col in zip(YEARS, roe_cols):
                if col not in roe_idx.columns or pd.isna(roe_idx.loc[code, col]):
                    missing_fields.append(col)
        else:
            missing_fields.extend(roe_cols)   # stock not even present in the ROE file at all

        if code in roce_idx.index:
            for y, col in zip(YEARS, roce_cols):
                if col not in roce_idx.columns or pd.isna(roce_idx.loc[code, col]):
                    missing_fields.append(col)
        else:
            missing_fields.extend(roce_cols)

        if code in pepbps_idx.index:
            for col in pe_cols + pb_cols + ps_cols:
                if col not in pepbps_idx.columns or pd.isna(pepbps_idx.loc[code, col]):
                    missing_fields.append(col)
        else:
            missing_fields.extend(pe_cols + pb_cols + ps_cols)

        stage_b_pass = len(missing_fields) == 0
        overall_pass = stage_a_pass and stage_b_pass

        if overall_pass:
            reason = ""
        else:
            parts = []
            if not stage_a_pass:
                parts.append(f"Not a real TOPIX member in: {', '.join(str(y) for y in failed_membership_years)}")
            if not stage_b_pass:
                parts.append(f"Missing fields: {', '.join(missing_fields)}")
            reason = " | ".join(parts)

        rows.append({
            "Code": code, "CompanyName": company,
            "Stage A Passed": stage_a_pass, "Stage B Passed": stage_b_pass,
            "Overall Passed Filter 1": overall_pass,
            "Failed Membership Years": ", ".join(str(y) for y in failed_membership_years),
            "Missing Fields": ", ".join(missing_fields),
            "Reason": reason,
        })

    result_df = pd.DataFrame(rows)
    n_pass = result_df["Overall Passed Filter 1"].sum()
    n_total = len(result_df)
    print(f"\n  Overall: {n_pass} / {n_total} passed Filter 1, {n_total - n_pass} rejected")
    print(f"  Rejected due to Stage A (membership) only: "
          f"{((~result_df['Stage A Passed']) & result_df['Stage B Passed']).sum()}")
    print(f"  Rejected due to Stage B (missing fundamentals) only: "
          f"{(result_df['Stage A Passed'] & (~result_df['Stage B Passed'])).sum()}")
    print(f"  Rejected due to BOTH: "
          f"{((~result_df['Stage A Passed']) & (~result_df['Stage B Passed'])).sum()}")

    rejected_df = result_df[~result_df["Overall Passed Filter 1"]].copy()

    # --- Write Excel report ---
    os.makedirs(TOPIXIMP_DIR, exist_ok=True)
    wb = openpyxl.Workbook()
    bold = Font(bold=True)

    ws1 = wb.active
    ws1.title = "All Stocks"
    cols = ["Code", "CompanyName", "Overall Passed Filter 1", "Stage A Passed", "Stage B Passed",
            "Failed Membership Years", "Missing Fields", "Reason"]
    for j, c in enumerate(cols, start=1):
        ws1.cell(row=1, column=j, value=c).font = bold
    for i, (_, row) in enumerate(result_df.iterrows(), start=2):
        for j, c in enumerate(cols, start=1):
            ws1.cell(row=i, column=j, value=row[c])

    ws2 = wb.create_sheet("Rejected Detail")
    for j, c in enumerate(cols, start=1):
        ws2.cell(row=1, column=j, value=c).font = bold
    for i, (_, row) in enumerate(rejected_df.iterrows(), start=2):
        for j, c in enumerate(cols, start=1):
            ws2.cell(row=i, column=j, value=row[c])

    wb.save(OUT_FILE)
    print(f"\nSaved: {OUT_FILE}")
    print(f"  'All Stocks' sheet: {n_total} rows")
    print(f"  'Rejected Detail' sheet: {len(rejected_df)} rows — this is your manual-review list")


if __name__ == "__main__":
    main()
