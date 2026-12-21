"""
MOMENTUM FILTER 1: History / Data Availability.

Per the deck: "Same as Value - needs 5+ years in Total Market Index to
ensure enough data for reliable statistical analysis."

This is IDENTICAL logic to topiximp_filter1_combined.py (Value's Filter 1):
    Stage A - real TOPIX membership in 2021 AND 2022 AND 2023
    Stage B - complete ROE/ROCE/PE/PB/PS data for those same 3 years

Kept as a separate script (rather than just reusing Value's output file)
so the Momentum pipeline is self-contained and traceable on its own, even
though the underlying logic and thresholds are identical to Value here.

Inputs:
    topix/00_topix_membership_yearwise.csv
    topix/03_roe_all_years.csv
    topix/04_roce_all_years.csv
    topix/05_pe_pb_ps_all_years.csv

Outputs (in momentumimp/):
    01_filter1_passing_stocks.csv
    01_filter1_rejected_stageA.csv
    01_filter1_rejected_stageB.csv
    01_filter1_SUMMARY.txt

Usage:
    python momentumimp_filter1.py
"""

import csv
from pathlib import Path
from collections import Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
# MOMENTUMIMP_DIR will be set after parsing args

import argparse

parser = argparse.ArgumentParser(description='Momentum Filter 1')
parser.add_argument('--years', type=str, default='2021,2022,2023', help='Comma-separated years (e.g., 2021,2022,2023)')
parser.add_argument('--out_dir', type=str, default='momentumimp', help='Output directory')
args, unknown = parser.parse_known_args()
REQUIRED_YEARS = [int(y) for y in args.years.split(',') if y]
OUT_DIR = Path(args.out_dir)
MOMENTUMIMP_DIR = OUT_DIR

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
    membership, names = {}, {}
    with open(MEMBERSHIP_FILE, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            code = row["Code"].strip()
            names[code] = row.get("CompanyName", "")
            membership[code] = {y: row.get(f"TOPIX_{y}", "").strip() == "Y" for y in REQUIRED_YEARS}
    return membership, names


def load_factor_values():
    names, values, loaded_files = {}, {}, {}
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
    MOMENTUMIMP_DIR.mkdir(parents=True, exist_ok=True)

    membership, member_names = load_membership()
    if membership is None:
        return
    factor_names, factor_values = load_factor_values()
    if factor_values is None:
        return

    all_codes = sorted(set(membership.keys()) | set(factor_values.keys()))
    total = len(all_codes)
    print(f"Total stocks across membership + factor files: {total:,}")

    stage_a_pass, stage_a_reject = [], []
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

    stageA_path = MOMENTUMIMP_DIR / "01_filter1_rejected_stageA.csv"
    with open(stageA_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "MissingYears"])
        for code, missing_years in stage_a_reject:
            name = member_names.get(code, factor_names.get(code, ""))
            writer.writerow([code, name, ";".join(str(y) for y in missing_years)])
    print(f"  Output: {stageA_path}")

    stage_b_pass, stage_b_reject = [], []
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

    print(f"\nSTAGE B (complete ROE/ROCE/PE/PB/PS for 2021-2023, Stage A survivors only):")
    print(f"  Passed: {len(stage_b_pass):,}")
    print(f"  Rejected: {len(stage_b_reject):,}")

    stageB_path = MOMENTUMIMP_DIR / "01_filter1_rejected_stageB.csv"
    with open(stageB_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "NumMissingFields", "MissingFields"])
        for code, missing_fields in stage_b_reject:
            name = factor_names.get(code, member_names.get(code, ""))
            writer.writerow([code, name, len(missing_fields), ";".join(missing_fields)])
    print(f"  Output: {stageB_path}")

    final_path = MOMENTUMIMP_DIR / "01_filter1_passing_stocks.csv"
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

    summary_path = MOMENTUMIMP_DIR / "01_filter1_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write("MOMENTUM FILTER 1 SUMMARY (History - same as Value)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Total stocks considered: {total:,}\n\n")
        f.write(f"STAGE A - TOPIX member in 2021, 2022, AND 2023:\n")
        f.write(f"    Passed:   {len(stage_a_pass):,}\n")
        f.write(f"    Rejected: {len(stage_a_reject):,}\n\n")
        f.write(f"STAGE B - Complete ROE/ROCE/PE/PB/PS for 2021-2023 (Stage A survivors only):\n")
        f.write(f"    Passed:   {len(stage_b_pass):,}\n")
        f.write(f"    Rejected: {len(stage_b_reject):,}\n\n")
        f.write(f"FINAL RESULT: {len(stage_b_pass):,} / {total:,} stocks passed both stages "
                f"({(len(stage_b_pass) / total * 100 if total else 0):.1f}%)\n\n")
        f.write("Top Stage B failure reasons:\n")
        for field, count in failure_counts.most_common(15):
            f.write(f"    {field}: missing in {count:,} rejected stocks\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(stage_b_pass):,} / {total:,} stocks passed Momentum Filter 1")
    print(f"Full summary: {summary_path}")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()
