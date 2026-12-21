"""
Same check as 06_check_data_availability.py, but scoped to the actual
Nikkei 225 constituents (reference/nikkei225_constituents.csv) instead of
every code in your data - since Nikkei 1000 is discontinued and doesn't
apply here.

For each year 2021-2026, checks whether EACH of the 225 index members has
data present in ALL FOUR file types (daily_quotes, statements, fs_details,
info), and outputs the yearwise list of names that pass.

Expects per-year files in data_csv/, named like:
    daily_quotes_2021.csv ... daily_quotes_2026.csv
    statements_2021.csv ... statements_2026.csv
    fs_details_2021.csv ... fs_details_2026.csv
    info_2021.csv ... info_2026.csv

Usage:
    python 07_check_data_availability_nikkei225.py

Output (in data_availability/):
    availability_nikkei225_<year>.csv   - all 225 names, Y/N per file type, for that year
    available_nikkei225_<year>.csv      - just the names with ALL FOUR present that year
    availability_nikkei225_summary.csv  - one row per constituent, showing which
                                           years it had complete data (your real,
                                           data-grounded "years of history" check)
"""

import csv
from pathlib import Path
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
OUT_DIR = ROOT / "data_availability"
CONSTITUENTS_FILE = ROOT / "reference" / "nikkei225_constituents.csv"

YEARS = [2021, 2022, 2023, 2024, 2025, 2026]


def normalize_code(raw: str) -> str:
    raw = raw.strip()
    if len(raw) == 5 and raw.endswith("0"):
        return raw[:4]
    return raw


def load_nikkei225():
    """Returns list of (code, company_name), 4-digit codes."""
    constituents = []
    with open(CONSTITUENTS_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            constituents.append((row["Code"].strip(), row["CompanyName"]))
    return constituents


def get_unique_codes(path: Path, code_column: str):
    codes = set()
    if not path.exists():
        return codes, False
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        header = next(reader, None)
        if header is None or code_column not in header:
            return codes, False
        idx = header.index(code_column)
        for row in reader:
            if idx < len(row) and row[idx]:
                codes.add(normalize_code(row[idx]))
    return codes, True


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    constituents = load_nikkei225()
    print(f"Checking {len(constituents)} Nikkei 225 constituents across {len(YEARS)} years.\n")

    per_code_complete_years = defaultdict(set)

    for year in YEARS:
        print(f"Year {year}:")
        dq_codes, dq_found = get_unique_codes(CSV_DIR / f"daily_quotes_{year}.csv", "Code")
        st_codes, st_found = get_unique_codes(CSV_DIR / f"statements_{year}.csv", "LocalCode")
        fs_codes, fs_found = get_unique_codes(CSV_DIR / f"fs_details_{year}.csv", "LocalCode")
        info_codes, info_found = get_unique_codes(CSV_DIR / f"info_{year}.csv", "Code")

        missing_files = [
            name for name, found in [
                ("daily_quotes", dq_found), ("statements", st_found),
                ("fs_details", fs_found), ("info", info_found),
            ] if not found
        ]
        if missing_files:
            print(f"  WARNING: file(s) not found or missing expected column: {missing_files}")

        all_path = OUT_DIR / f"availability_nikkei225_{year}.csv"
        available_path = OUT_DIR / f"available_nikkei225_{year}.csv"

        complete_count = 0
        with open(all_path, "w", newline="", encoding="utf-8") as f_all, \
             open(available_path, "w", newline="", encoding="utf-8") as f_complete:

            all_writer = csv.writer(f_all)
            all_writer.writerow([
                "Code", "CompanyName", "InDailyQuotes", "InStatements",
                "InFSDetails", "InInfo", "AllFourPresent",
            ])
            complete_writer = csv.writer(f_complete)
            complete_writer.writerow(["Code", "CompanyName"])

            for code, name in constituents:
                in_dq = code in dq_codes
                in_st = code in st_codes
                in_fs = code in fs_codes
                in_info = code in info_codes
                all_four = in_dq and in_st and in_fs and in_info

                all_writer.writerow([code, name, in_dq, in_st, in_fs, in_info, all_four])

                if all_four:
                    complete_writer.writerow([code, name])
                    complete_count += 1
                    per_code_complete_years[code].add(year)

        print(f"  {complete_count} / {len(constituents)} constituents have all 4 file types present")
        print(f"  -> {all_path.name}, {available_path.name}\n")

    summary_path = OUT_DIR / "availability_nikkei225_summary.csv"
    with open(summary_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "YearsComplete", "NumYearsComplete"] + [str(y) for y in YEARS])
        for code, name in constituents:
            years_complete = sorted(per_code_complete_years.get(code, set()))
            row = [
                code, name, ";".join(str(y) for y in years_complete), len(years_complete),
            ] + [("Y" if y in years_complete else "") for y in YEARS]
            writer.writerow(row)

    full_coverage = sum(1 for code, _ in constituents if len(per_code_complete_years.get(code, set())) == len(YEARS))
    print(f"{'=' * 60}")
    print(f"Summary written to: {summary_path}")
    print(f"Constituents with COMPLETE data across all {len(YEARS)} years: {full_coverage} / {len(constituents)}")


if __name__ == "__main__":
    main()
