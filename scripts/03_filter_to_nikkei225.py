"""
STEP 3 of the pipeline.

Filters each merged, all-years CSV in data_merged/ down to ONLY the
Nikkei 225 constituents, using reference/nikkei225_constituents.csv.

J-Quants `Code` / `LocalCode` columns use a 5-digit form with a trailing 0
(e.g. ticker 3186 -> "31860"). nikkei225_constituents.csv uses the plain
4-digit form. This script handles that conversion automatically.

Usage:
    python 03_filter_to_nikkei225.py

Reads from:  data_merged/<type>_all.csv
Writes to:   data_filtered/<type>_nikkei225.csv
"""

import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
MERGED_DIR = ROOT / "data_merged"
FILTERED_DIR = ROOT / "data_filtered"
CONSTITUENTS_FILE = ROOT / "reference" / "nikkei225_constituents.csv"

# (merged filename, column name holding the ticker code in that file)
CANDIDATE_FILES = [
    ("daily_quotes_all.csv", "Code"),
    ("statements_all.csv", "LocalCode"),
    ("fs_details_all.csv", "LocalCode"),
    ("info_all.csv", "Code"),
]


def load_nikkei225_codes():
    codes_4digit = set()
    with open(CONSTITUENTS_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            codes_4digit.add(row["Code"].strip())
    codes_5digit = {c + "0" for c in codes_4digit}
    return codes_4digit, codes_5digit


def filter_file(path: Path, code_col: str, codes_4, codes_5, out_dir: Path):
    if not path.exists():
        print(f"  (skip, not found): {path.name}")
        return

    out_path = out_dir / path.name.replace("_all.csv", "_nikkei225.csv")
    kept = 0
    total = 0

    with open(path, newline="", encoding="utf-8") as fin, \
         open(out_path, "w", newline="", encoding="utf-8") as fout:
        reader = csv.DictReader(fin)
        writer = csv.DictWriter(fout, fieldnames=reader.fieldnames, extrasaction="ignore")
        writer.writeheader()
        for row in reader:
            total += 1
            code = row.get(code_col, "").strip()
            if code in codes_4 or code in codes_5:
                writer.writerow(row)
                kept += 1

    print(f"  {path.name}: kept {kept:,} / {total:,} rows -> {out_path.name}")


def main():
    FILTERED_DIR.mkdir(parents=True, exist_ok=True)
    codes_4, codes_5 = load_nikkei225_codes()
    print(f"Loaded {len(codes_4)} Nikkei 225 constituent codes.\n")

    for filename, code_col in CANDIDATE_FILES:
        filter_file(MERGED_DIR / filename, code_col, codes_4, codes_5, FILTERED_DIR)

    print(f"\nDone. Filtered files are in: {FILTERED_DIR}")
    print("Use these for the Value/Momentum pipeline (ROE/ROCE checks, Alpha/Beta regression, etc).")


if __name__ == "__main__":
    main()
