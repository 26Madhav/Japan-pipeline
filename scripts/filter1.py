"""
TOPIXIMP - FILTER 1, combined and staged:

STAGE A - TOPIX MEMBERSHIP: keep only stocks that were ACTUALLY in the
TOPIX (Prime Market proxy) universe in 2021 AND 2022 AND 2023 - i.e.
TOPIX_2021='Y', TOPIX_2022='Y', TOPIX_2023='Y' in
topix/00_topix_membership_yearwise.csv. A stock that joined Prime in 2022
or left before 2023 is excluded at this stage, before we even look at its
financial data.

STAGE B - DATA AVAILABILITY: of the stocks that pass Stage A, keep only
those with COMPLETE ROE, ROCE, PE, PB, PS for 2021, 2022, AND 2023 (same
15-value check as the original topiximp_filter1.py).

This matters because it changes what a rejection MEANS: a stock can now
fail for two entirely different reasons - "wasn't in TOPIX all 3 years"
(a membership/eligibility issue) vs "was in TOPIX but data is incomplete"
(a data-quality issue) - and the reports below keep those separate so you
can tell which is which.

Inputs:
    topix/00_topix_membership_yearwise.csv  (from topix_yearwise_membership.py)
    topix/03_roe_all_years.csv              (from topix_build_all.py)
    topix/04_roce_all_years.csv
    topix/05_pe_pb_ps_all_years.csv

Outputs (in topiximp/):
    01_filter1_passing_stocks.csv        - final stocks passing BOTH stages,
                                            with their actual 2021-2023 values
    01_filter1_rejected_stageA.csv       - rejected for NOT being in TOPIX
                                            all 3 years (with which year(s) missing)
    01_filter1_rejected_stageB.csv       - rejected for incomplete data,
                                            despite being real TOPIX members
                                            all 3 years (with which field(s) missing)
    01_filter1_SUMMARY.txt               - funnel counts at every stage

Usage:
    python topiximp_filter1_combined.py
"""

import csv
from pathlib import Path
from collections import Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"

REQUIRED_YEARS = [2021, 2022, 2023]
FACTORS = ["ROE", "ROCE", "PE", "PB", "PS"]

MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"
SOURCE_FILES = {
    "ROE": TOPIX_DIR / "03_roe_all_years.csv",
    "ROCE": TOPIX_DIR / "04_roce_all_years.csv",
    "PE": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
    "PB": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
    "PS": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
}


def load_membership():
    if not MEMBERSHIP_FILE.exists():
        print(f"MISSING INPUT: {MEMBERSHIP_FILE} - run topix_yearwise_membership.py first.")
        return None, None

    membership = {}
    names = {}
    with open(MEMBERSHIP_FILE, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            code = row["Code"].strip()
            names[code] = row.get("CompanyName", "")
            membership[code] = {}
            for year in REQUIRED_YEARS:
                col = f"TOPIX_{year}"
                membership[code][year] = row.get(col, "").strip() == "Y"
    return membership, names


def load_factor_values():
    names = {}
    values = {}
    loaded_files = {}

    for factor, path in SOURCE_FILES.items():
        if path in loaded_files:
            continue
        if not path.exists():
            print(f"MISSING INPUT: {path} - run topix_build_all.py first.")
            return None, None
        with open(path, newline="", encoding="utf-8-sig") as f:
            loaded_files[path] = list(csv.DictReader(f))

    for factor, path in SOURCE_FILES.items():
        for row in loaded_files[path]:
            code = row["Code"].strip()
            names[code] = row.get("CompanyName", "")
            values.setdefault(code, {}).setdefault(factor, {})
            for year in REQUIRED_YEARS:
                col = f"{factor}_{year}"
                if col in row:
                    values[code][factor][year] = row[col].strip()

    return names, values


def main():
    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)

    membership, member_names = load_membership()
    if membership is None:
        return
    factor_names, factor_values = load_factor_values()
    if factor_values is None:
        return

    all_codes = sorted(set(membership.keys()) | set(factor_values.keys()))
    total = len(all_codes)
    print(f"Total stocks across membership + factor files: {total:,}")

    stage_a_pass = []
    stage_a_reject = []
    for code in all_codes:
        years_in = membership.get(code, {})
        missing_years = [y for y in REQUIRED_YEARS if not years_in.get(y, False)]
        if not missing_years:
            stage_a_pass.append(code)
        else:
            stage_a_reject.append((code, missing_years))

    print(f"\nSTAGE A (TOPIX member in 2021 AND 2022 AND 2023):")
    print(f"  Passed: {len(stage_a_pass):,}")
    print(f"  Rejected: {len(stage_a_reject):,}")

    stageA_path = TOPIXIMP_DIR / "01_filter1_rejected_stageA.csv"
    with open(stageA_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "MissingYears"])
        for code, missing_years in stage_a_reject:
            name = member_names.get(code, factor_names.get(code, ""))
            writer.writerow([code, name, ";".join(str(y) for y in missing_years)])
    print(f"  Output: {stageA_path}")

    stage_b_pass = []
    stage_b_reject = []
    for code in stage_a_pass:
        missing_fields = []
        row_data = {}
        for factor in FACTORS:
            for year in REQUIRED_YEARS:
                val = factor_values.get(code, {}).get(factor, {}).get(year, "")
                row_data[f"{factor}_{year}"] = val
                if val == "":
                    missing_fields.append(f"{factor}_{year}")
        if not missing_fields:
            stage_b_pass.append((code, row_data))
        else:
            stage_b_reject.append((code, missing_fields))

    print(f"\nSTAGE B (complete ROE/ROCE/PE/PB/PS for 2021-2023, applied to Stage A survivors only):")
    print(f"  Passed: {len(stage_b_pass):,}")
    print(f"  Rejected: {len(stage_b_reject):,}")

    stageB_path = TOPIXIMP_DIR / "01_filter1_rejected_stageB.csv"
    with open(stageB_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "NumMissingFields", "MissingFields"])
        for code, missing_fields in stage_b_reject:
            name = factor_names.get(code, member_names.get(code, ""))
            writer.writerow([code, name, len(missing_fields), ";".join(missing_fields)])
    print(f"  Output: {stageB_path}")

    final_path = TOPIXIMP_DIR / "01_filter1_passing_stocks.csv"
    with open(final_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        header = ["Code", "CompanyName"]
        for factor in FACTORS:
            for year in REQUIRED_YEARS:
                header.append(f"{factor}_{year}")
        writer.writerow(header)
        for code, row_data in stage_b_pass:
            name = factor_names.get(code, member_names.get(code, ""))
            row = [code, name]
            for factor in FACTORS:
                for year in REQUIRED_YEARS:
                    row.append(row_data[f"{factor}_{year}"])
            writer.writerow(row)
    print(f"\nFinal passing file: {final_path}")

    failure_counts = Counter()
    for code, missing_fields in stage_b_reject:
        for field in missing_fields:
            failure_counts[field] += 1

    summary_path = TOPIXIMP_DIR / "01_filter1_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("FILTER 1 SUMMARY (staged: TOPIX membership -> data availability)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Total stocks considered: {total:,}\n\n")
        f.write(f"STAGE A - TOPIX member in 2021, 2022, AND 2023:\n")
        f.write(f"    Passed:   {len(stage_a_pass):,}\n")
        f.write(f"    Rejected: {len(stage_a_reject):,}  (see 01_filter1_rejected_stageA.csv)\n\n")
        f.write(f"STAGE B - Complete ROE/ROCE/PE/PB/PS for 2021-2023 (Stage A survivors only):\n")
        f.write(f"    Passed:   {len(stage_b_pass):,}\n")
        f.write(f"    Rejected: {len(stage_b_reject):,}  (see 01_filter1_rejected_stageB.csv)\n\n")
        f.write(f"FINAL RESULT: {len(stage_b_pass):,} / {total:,} stocks passed both stages "
                f"({(len(stage_b_pass) / total * 100 if total else 0):.1f}%)\n\n")
        f.write("Top Stage B failure reasons:\n")
        for field, count in failure_counts.most_common(15):
            f.write(f"    {field}: missing in {count:,} rejected stocks\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(stage_b_pass):,} / {total:,} stocks passed both stages")
    print(f"Full summary written to: {summary_path}")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()