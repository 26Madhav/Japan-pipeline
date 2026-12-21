"""
STEP 1 of the pipeline.

Converts every .xlsx file in data_raw/ to .csv in data_csv/, streaming
row-by-row so it works even on very large files (daily_quotes files can be
300MB+ as .xlsx).

Folder layout expected (relative to this script's parent 'japan_pipeline' folder):
    japan_pipeline/
        data_raw/      <- put your original .xlsx exports here
                          (daily_quotes_2021.xlsx ... daily_quotes_2026.xlsx,
                           statements_2021.xlsx ... statements_2026.xlsx,
                           info_2021.xlsx ... info_2026.xlsx,
                           fs_details_2021.xlsx ... fs_details_2026.xlsx)
        data_csv/      <- converted .csv files land here (this script writes them)

Usage (from anywhere):
    python 01_xlsx_to_csv.py
"""

import csv
from pathlib import Path
from openpyxl import load_workbook

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
RAW_DIR = ROOT / "data_raw"
CSV_DIR = ROOT / "data_csv"


def convert_one(xlsx_path: Path, out_dir: Path):
    csv_path = out_dir / (xlsx_path.stem + ".csv")
    if csv_path.exists():
        print(f"  skip (csv already exists): {csv_path.name}")
        return

    print(f"  converting: {xlsx_path.name}  ->  {csv_path.name}")
    wb = load_workbook(filename=str(xlsx_path), read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]

    row_count = 0
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if v is None else v for v in row])
            row_count += 1
            if row_count % 200000 == 0:
                print(f"    ... {row_count:,} rows written")

    wb.close()
    print(f"  done: {row_count:,} rows -> {csv_path.name}")


def main():
    CSV_DIR.mkdir(parents=True, exist_ok=True)
    xlsx_files = sorted(RAW_DIR.glob("*.xlsx"))

    if not xlsx_files:
        print(f"No .xlsx files found in {RAW_DIR}")
        print("Put your raw J-Quants .xlsx exports there first.")
        return

    print(f"Found {len(xlsx_files)} .xlsx file(s) in {RAW_DIR}\n")
    for f in xlsx_files:
        convert_one(f, CSV_DIR)

    print(f"\nAll done. Converted files are in: {CSV_DIR}")


if __name__ == "__main__":
    main()
