"""
STEP 4 of the pipeline (run after 03_filter_to_nikkei225.py).

fs_details' `FinancialStatement` column is a stringified Python dict with
one label per accounting line-item - not usable directly for filtering or
joining. This script:

  1. Parses that dict properly (it's Python-repr, not JSON - single AND
     double quoted keys mixed in the same row, so we use ast.literal_eval,
     not json.loads).
  2. Extracts the fields needed for ROCE, handling the fact that IFRS
     filers use DIFFERENT key names than standard JP GAAP filers for the
     exact same concept (e.g. 'Current liabilities' vs
     'Current liabilities (IFRS)') - a plain .get() would silently return
     nothing for every IFRS company otherwise.
  3. Filters to Nikkei 225 constituents only.
  4. Computes Capital Employed and ROCE directly.
  5. Writes one flat, clean CSV - no more dict-in-a-cell.

Usage:
    python 04_parse_fs_details.py

Reads:  data_merged/fs_details_all.csv   (or pass a path as an argument)
Writes: data_filtered/fs_details_roce_nikkei225.csv
"""

import ast
import csv
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
DEFAULT_INPUT = ROOT / "data_merged" / "fs_details_all.csv"
OUTPUT = ROOT / "data_filtered" / "fs_details_roce_nikkei225.csv"
CONSTITUENTS_FILE = ROOT / "reference" / "nikkei225_constituents.csv"

# Each concept has a list of possible key names, in priority order.
# JP GAAP name first, IFRS variant(s) after - extend this list if you spot
# another accounting-standard variant (e.g. US-GAAP) in your data.
FIELD_ALIASES = {
    "TotalAssets": ["Assets", "Assets (IFRS)"],
    "CurrentLiabilities": ["Current liabilities", "Current liabilities (IFRS)"],
    "NonCurrentLiabilities": ["Non-current liabilities", "Non-current liabilities (IFRS)"],
    "ShareholdersEquity": [
        "Shareholders' equity",
        "Equity attributable to owners of parent (IFRS)",
        "Net assets",
        "Equity (IFRS)",
    ],
    "OperatingProfit": [
        "Operating profit (loss)",
        "Operating profit (loss) (IFRS)",
    ],
}


def load_nikkei225_codes():
    codes_4digit = set()
    with open(CONSTITUENTS_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            codes_4digit.add(row["Code"].strip())
    codes_5digit = {c + "0" for c in codes_4digit}
    return codes_4digit, codes_5digit


def extract_field(statement: dict, aliases: list):
    for name in aliases:
        if name in statement and statement[name] not in ("", None):
            try:
                return float(statement[name])
            except (TypeError, ValueError):
                return None
    return None


def main():
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_INPUT
    if not input_path.exists():
        print(f"Input file not found: {input_path}")
        print("Pass a path explicitly, e.g.:")
        print("  python 04_parse_fs_details.py ../data_csv/fs_details_2026.csv")
        return

    codes_4, codes_5 = load_nikkei225_codes()
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)

    out_fields = [
        "DisclosedDate", "DisclosedTime", "LocalCode", "DisclosureNumber",
        "TypeOfDocument", "TotalAssets", "CurrentLiabilities",
        "NonCurrentLiabilities", "ShareholdersEquity", "OperatingProfit",
        "CapitalEmployed", "ROCE",
    ]

    total = 0
    kept = 0
    parse_failures = 0
    missing_fields_count = 0

    with open(input_path, newline="", encoding="utf-8-sig") as fin, \
         open(OUTPUT, "w", newline="", encoding="utf-8") as fout:
        reader = csv.DictReader(fin)
        writer = csv.DictWriter(fout, fieldnames=out_fields)
        writer.writeheader()

        for row in reader:
            total += 1
            code = row.get("LocalCode", "").strip()
            if code not in codes_4 and code not in codes_5:
                continue

            try:
                statement = ast.literal_eval(row["FinancialStatement"])
            except (ValueError, SyntaxError):
                parse_failures += 1
                continue

            total_assets = extract_field(statement, FIELD_ALIASES["TotalAssets"])
            current_liab = extract_field(statement, FIELD_ALIASES["CurrentLiabilities"])
            non_current_liab = extract_field(statement, FIELD_ALIASES["NonCurrentLiabilities"])
            equity = extract_field(statement, FIELD_ALIASES["ShareholdersEquity"])
            operating_profit = extract_field(statement, FIELD_ALIASES["OperatingProfit"])

            capital_employed = None
            roce = None
            if total_assets is not None and current_liab is not None:
                capital_employed = total_assets - current_liab
                if operating_profit is not None and capital_employed:
                    roce = operating_profit / capital_employed

            if total_assets is None or current_liab is None or operating_profit is None:
                missing_fields_count += 1

            writer.writerow({
                "DisclosedDate": row.get("DisclosedDate", ""),
                "DisclosedTime": row.get("DisclosedTime", ""),
                "LocalCode": code,
                "DisclosureNumber": row.get("DisclosureNumber", ""),
                "TypeOfDocument": row.get("TypeOfDocument", ""),
                "TotalAssets": total_assets if total_assets is not None else "",
                "CurrentLiabilities": current_liab if current_liab is not None else "",
                "NonCurrentLiabilities": non_current_liab if non_current_liab is not None else "",
                "ShareholdersEquity": equity if equity is not None else "",
                "OperatingProfit": operating_profit if operating_profit is not None else "",
                "CapitalEmployed": capital_employed if capital_employed is not None else "",
                "ROCE": round(roce, 4) if roce is not None else "",
            })
            kept += 1

    print(f"Input:  {input_path}")
    print(f"Total rows scanned:        {total:,}")
    print(f"Kept (Nikkei 225 only):    {kept:,}")
    print(f"Dict parse failures:       {parse_failures:,}")
    print(f"Rows missing a needed field (still written, ROCE blank): {missing_fields_count:,}")
    print(f"Output: {OUTPUT}")


if __name__ == "__main__":
    main()
