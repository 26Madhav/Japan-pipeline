"""
Runs the full pipeline in order:
  1. Convert raw .xlsx -> .csv          (data_raw/  -> data_csv/)
  2. Merge each type across all years   (data_csv/  -> data_merged/)
  3. Filter down to Nikkei 225          (data_merged/ -> data_filtered/)

Just drop your .xlsx files into data_raw/ (named like daily_quotes_2021.xlsx,
statements_2024.xlsx, info_2026.xlsx, fs_details_2023.xlsx, etc.) and run:

    python 00_run_all.py
"""

import subprocess
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent

STEPS = [
    "01_xlsx_to_csv.py",
    "02_merge_years.py",
    "03_filter_to_nikkei225.py",
]


def main():
    for step in STEPS:
        print(f"\n{'=' * 60}\nRunning {step}\n{'=' * 60}")
        result = subprocess.run([sys.executable, str(SCRIPT_DIR / step)])
        if result.returncode != 0:
            print(f"\n{step} failed (exit code {result.returncode}). Stopping.")
            sys.exit(result.returncode)

    print(f"\n{'=' * 60}\nPipeline complete. Check data_filtered/ for your final files.\n{'=' * 60}")


if __name__ == "__main__":
    main()
