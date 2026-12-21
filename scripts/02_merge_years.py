"""
STEP 2 of the pipeline.

Merges each file type across all years (2021-2026) into one continuous CSV,
column-name-safe: if a later year adds/renames/reorders a column, rows are
still matched up by column NAME (not position), and any column missing for
a given year is just left blank for those rows - nothing crashes, nothing
silently misaligns.

E.g. daily_quotes_2021.csv + ... + daily_quotes_2026.csv -> daily_quotes_all.csv

Expects filenames in data_csv/ to follow the pattern: <type>_<year>.csv

Usage:
    python 02_merge_years.py

Tip: run check_headers.py first if you want to see exactly what changed
between years before merging.
"""

import csv
import re
from pathlib import Path
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
MERGED_DIR = ROOT / "data_merged"

YEAR_SUFFIX = re.compile(r"_(20\d\d)$")


def group_files_by_type():
    groups = defaultdict(list)
    for f in sorted(CSV_DIR.glob("*.csv")):
        stem = f.stem
        m = YEAR_SUFFIX.search(stem)
        if not m:
            print(f"  (skip, no _YYYY suffix found): {f.name}")
            continue
        file_type = stem[: m.start()]
        year = int(m.group(1))
        groups[file_type].append((year, f))
    for file_type in groups:
        groups[file_type].sort(key=lambda pair: pair[0])
    return groups


def build_unified_header(year_files):
    """Union of all column names across every year, preserving first-seen order."""
    unified = []
    seen = set()
    per_year_headers = {}
    for year, path in year_files:
        with open(path, newline="", encoding="utf-8-sig") as f:
            header = next(csv.reader(f))
        per_year_headers[year] = header
        for col in header:
            if col not in seen:
                seen.add(col)
                unified.append(col)
    return unified, per_year_headers


def merge_group(file_type, year_files):
    out_path = MERGED_DIR / f"{file_type}_all.csv"
    print(f"\nMerging '{file_type}': {[y for y, _ in year_files]} -> {out_path.name}")

    unified_header, per_year_headers = build_unified_header(year_files)

    base_year = year_files[0][0]
    base_header = per_year_headers[base_year]
    for year, _ in year_files[1:]:
        h = per_year_headers[year]
        added = [c for c in h if c not in base_header]
        removed = [c for c in base_header if c not in h]
        if added or removed:
            print(f"  schema change in {year} vs {base_year}:")
            if added:
                print(f"    + {added}")
            if removed:
                print(f"    - {removed}")

    total_rows = 0
    with open(out_path, "w", newline="", encoding="utf-8") as fout:
        writer = csv.DictWriter(fout, fieldnames=unified_header, extrasaction="ignore")
        writer.writeheader()

        for year, path in year_files:
            with open(path, newline="", encoding="utf-8-sig") as fin:
                reader = csv.DictReader(fin)
                year_row_count = 0
                for row in reader:
                    # DictReader puts any ragged extra values under key None;
                    # extrasaction="ignore" on the writer drops those safely.
                    writer.writerow(row)
                    year_row_count += 1
                total_rows += year_row_count
                print(f"  {path.name}: {year_row_count:,} rows")

    print(f"  TOTAL: {total_rows:,} rows -> {out_path}")
    print(f"  unified header has {len(unified_header)} columns")


def main():
    MERGED_DIR.mkdir(parents=True, exist_ok=True)
    groups = group_files_by_type()

    if not groups:
        print(f"No files matching <type>_<year>.csv found in {CSV_DIR}")
        return

    print(f"Found {len(groups)} file type(s) to merge: {list(groups.keys())}")
    for file_type, year_files in groups.items():
        merge_group(file_type, year_files)

    print(f"\nAll done. Merged files are in: {MERGED_DIR}")
    print("Note: no de-duplication was applied across year boundaries.")
    print("Check DisclosureNumber (statements/fs_details) or Date+Code (daily_quotes)")
    print("for dupes if that matters for your use case.")


if __name__ == "__main__":
    main()
