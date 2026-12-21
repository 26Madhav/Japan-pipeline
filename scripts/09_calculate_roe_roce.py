"""
Builds the ROE/ROCE WIDE table (one row per company, ROE_2021..ROE_2026,
ROCE_2021..ROCE_2026) AND diagnoses exactly why any year might be missing
for a company - so a genuine data gap (e.g. your statements_2025.csv not
containing that company's annual filing) is never confused with a bug in
this script's bucketing logic.

WHY A YEAR CAN LEGITIMATELY BE MISSING:
    Most Japanese companies close their fiscal year in March, and file
    their annual (FY) report roughly 6-8 weeks later - i.e. the bulk of
    "fiscal year 2025" annual filings are DISCLOSED in April-June 2025.
    If your statements_2025.csv download's date range didn't fully cover
    that window, every March-fiscal-year company's FY2025 report would be
    missing from your data entirely - not a pivoting bug, a genuine gap
    in the source file for that year.

WHAT THIS SCRIPT CHECKS, PER COMPANY PER YEAR:
    1. Does ANY row (any doc type - FY, Q1, Q2, Q3) exist for this company
       in that fiscal year's data at all? (proves the company existed in
       your download for that period)
    2. Does an FY (annual) row specifically exist for that fiscal year?
       (this is what ROE/ROCE actually needs)
    3. If an FY row exists, could ROE/ROCE actually be computed from it?

This produces a clear three-level answer instead of a blank cell that
could mean any of "no data downloaded", "only quarterly filed", or
"annual filed but a required field was missing".

Inputs:
    data_filtered/statements_nikkei225.csv      (from 03_filter_to_nikkei225.py)
    data_filtered/fs_details_nikkei225.csv      (from 03_filter_to_nikkei225.py)
        -- falls back to data_merged/*_all.csv, filtering internally,
           if the _nikkei225 filtered versions aren't there yet.
    reference/nikkei225_constituents.csv

Outputs (TWO files, both needed - one for the numbers, one to explain any gaps):
    data_master/roe_roce_wide.csv           - the wide ROE/ROCE table you want
    data_master/roe_roce_coverage_report.csv - per company per year, WHY a
                                                cell is blank if it's blank

Usage:
    python 11_roe_roce_wide_with_diagnostics.py
"""

import ast
import csv
from pathlib import Path
from datetime import datetime

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
FILTERED_DIR = ROOT / "data_filtered"
MERGED_DIR = ROOT / "data_merged"
OUTPUT_DIR = ROOT / "data_master"
CONSTITUENTS_FILE = ROOT / "reference" / "nikkei225_constituents.csv"

STATEMENTS_FILTERED = FILTERED_DIR / "statements_nikkei225.csv"
STATEMENTS_MERGED = MERGED_DIR / "statements_all.csv"
FS_DETAILS_FILTERED = FILTERED_DIR / "fs_details_nikkei225.csv"
FS_DETAILS_MERGED = MERGED_DIR / "fs_details_all.csv"

YEARS = [2021, 2022, 2023, 2024, 2025, 2026]

FIELD_ALIASES = {
    "TotalAssets": ["Assets", "Assets (IFRS)"],
    "CurrentLiabilities": ["Current liabilities", "Current liabilities (IFRS)"],
    "OperatingProfit": ["Operating profit (loss)", "Operating profit (loss) (IFRS)"],
}


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

def normalize_code(raw: str) -> str:
    raw = (raw or "").strip()
    if len(raw) == 5 and raw.endswith("0"):
        return raw[:4]
    return raw


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def parse_year(date_str):
    if not date_str:
        return None
    try:
        return datetime.strptime(date_str.strip(), "%Y-%m-%d").year
    except ValueError:
        return None


def load_nikkei225():
    codes = set()
    names = {}
    with open(CONSTITUENTS_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            c = row["Code"].strip()
            codes.add(c)
            names[c] = row["CompanyName"]
    return codes, names


def extract_field(statement: dict, aliases: list):
    for name in aliases:
        if name in statement and statement[name] not in ("", None):
            val = safe_float(statement[name])
            if val is not None:
                return val
    return None


def pick_input(filtered_path: Path, merged_path: Path):
    if filtered_path.exists():
        return filtered_path, False  # False = not raw, already filtered to nikkei225
    if merged_path.exists():
        return merged_path, True     # True = raw, needs filtering by this script
    return None, None


# ---------------------------------------------------------------------------
# fs_details -> ROCE inputs, keyed by DisclosureNumber
# ---------------------------------------------------------------------------

def load_fs_details_by_disclosure(nikkei_codes):
    path, needs_filter = pick_input(FS_DETAILS_FILTERED, FS_DETAILS_MERGED)
    if path is None:
        print(f"WARNING: no fs_details file found ({FS_DETAILS_FILTERED} or {FS_DETAILS_MERGED})")
        print("ROCE will be blank for every row.")
        return {}

    print(f"Reading fs_details from: {path}  (filtering internally: {needs_filter})")
    result = {}
    parse_failures = 0
    total_rows = 0

    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            total_rows += 1
            code = normalize_code(row.get("LocalCode", ""))
            if needs_filter and code not in nikkei_codes:
                continue

            disclosure_num = row.get("DisclosureNumber", "")
            try:
                statement = ast.literal_eval(row["FinancialStatement"])
            except (ValueError, SyntaxError, KeyError):
                parse_failures += 1
                continue

            total_assets = extract_field(statement, FIELD_ALIASES["TotalAssets"])
            current_liab = extract_field(statement, FIELD_ALIASES["CurrentLiabilities"])
            operating_profit = extract_field(statement, FIELD_ALIASES["OperatingProfit"])

            result[disclosure_num] = {
                "TotalAssets": total_assets,
                "CurrentLiabilities": current_liab,
                "OperatingProfit": operating_profit,
            }

    print(f"  fs_details rows scanned: {total_rows:,}, parse failures: {parse_failures:,}, "
          f"usable records indexed: {len(result):,}")
    return result


# ---------------------------------------------------------------------------
# statements -> per-company-per-year records (ALL doc types, for coverage
# checking, plus the FY-specific ROE/ROCE computation)
# ---------------------------------------------------------------------------

def build_company_year_records(nikkei_codes, names, fs_by_disclosure):
    path, needs_filter = pick_input(STATEMENTS_FILTERED, STATEMENTS_MERGED)
    if path is None:
        print(f"Missing input: {STATEMENTS_FILTERED} or {STATEMENTS_MERGED}")
        return None

    print(f"Reading statements from: {path}  (filtering internally: {needs_filter})")

    coverage = {code: {y: {"any_filing": False, "fy_filing": False,
                            "roe": None, "roce": None,
                            "roce_reason": "", "disclosed_date": ""}
                        for y in YEARS}
                for code in nikkei_codes}

    total_rows = 0
    fy_rows = 0

    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            total_rows += 1
            code = normalize_code(row.get("LocalCode", ""))
            if needs_filter and code not in nikkei_codes:
                continue
            if code not in coverage:
                continue  # not one of our 225 (e.g. filtered file had stray rows)

            doc_type = row.get("TypeOfDocument", "")
            fy_end = row.get("CurrentFiscalYearEndDate", "")
            fy_end_year = parse_year(fy_end)
            disclosed_date = row.get("DisclosedDate", "")
            disclosed_year = parse_year(disclosed_date)

            # bucket this filing into a fiscal year for coverage purposes
            bucket_year = fy_end_year or disclosed_year
            if bucket_year not in YEARS:
                continue

            coverage[code][bucket_year]["any_filing"] = True

            if not doc_type.startswith("FY"):
                continue  # everything below is FY-specific
            fy_rows += 1
            coverage[code][bucket_year]["fy_filing"] = True

            # only keep the latest-disclosed FY filing if duplicates exist
            existing_disclosed = coverage[code][bucket_year]["disclosed_date"]
            if existing_disclosed and disclosed_date < existing_disclosed:
                continue
            coverage[code][bucket_year]["disclosed_date"] = disclosed_date

            profit = safe_float(row.get("Profit"))
            equity = safe_float(row.get("Equity"))
            roe = (profit / equity) if (profit is not None and equity) else None

            disclosure_num = row.get("DisclosureNumber", "")
            fs = fs_by_disclosure.get(disclosure_num, {})
            total_assets = fs.get("TotalAssets")
            current_liab = fs.get("CurrentLiabilities")
            operating_profit = fs.get("OperatingProfit")

            roce = None
            reason = ""
            if total_assets is not None and current_liab is not None and operating_profit is not None:
                capital_employed = total_assets - current_liab
                if capital_employed:
                    roce = operating_profit / capital_employed
            if roce is None:
                if disclosure_num not in fs_by_disclosure:
                    reason = "no matching fs_details record for this DisclosureNumber"
                else:
                    reason = "balance sheet fields not present in fs_details (common for some US-GAAP filers)"

            coverage[code][bucket_year]["roe"] = roe
            coverage[code][bucket_year]["roce"] = roce
            coverage[code][bucket_year]["roce_reason"] = reason

    print(f"  statements rows scanned: {total_rows:,}, FY rows found: {fy_rows:,}")
    return coverage


# ---------------------------------------------------------------------------
# output writers
# ---------------------------------------------------------------------------

def write_wide_table(coverage, names):
    out_path = OUTPUT_DIR / "roe_roce_wide.csv"
    header = ["Code", "CompanyName"]
    header += [f"ROE_{y}" for y in YEARS]
    header += [f"ROCE_{y}" for y in YEARS]

    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for code in sorted(coverage.keys()):
            row = [code, names.get(code, "")]
            for y in YEARS:
                v = coverage[code][y]["roe"]
                row.append(round(v, 4) if v is not None else "")
            for y in YEARS:
                v = coverage[code][y]["roce"]
                row.append(round(v, 4) if v is not None else "")
            writer.writerow(row)

    print(f"Wide table written: {out_path}")
    return out_path


def write_coverage_report(coverage, names):
    out_path = OUTPUT_DIR / "roe_roce_coverage_report.csv"
    header = ["Code", "CompanyName", "Year", "AnyFilingFound", "FYFilingFound",
              "ROE", "ROCE", "BlankReason"]

    missing_2025_any = []
    missing_2025_fy_only = []

    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for code in sorted(coverage.keys()):
            for y in YEARS:
                c = coverage[code][y]
                blank_reason = ""
                if not c["any_filing"]:
                    blank_reason = "NO DATA: no filing of any kind found for this company/year in your download"
                elif not c["fy_filing"]:
                    blank_reason = "quarterly filing(s) found but no annual FY filing for this year"
                elif c["roe"] is None and c["roce"] is None:
                    blank_reason = c["roce_reason"] or "FY filing found but ROE/ROCE could not be computed"
                elif c["roce"] is None:
                    blank_reason = c["roce_reason"]

                writer.writerow([
                    code, names.get(code, ""), y,
                    c["any_filing"], c["fy_filing"],
                    round(c["roe"], 4) if c["roe"] is not None else "",
                    round(c["roce"], 4) if c["roce"] is not None else "",
                    blank_reason,
                ])

                if y == 2025:
                    if not c["any_filing"]:
                        missing_2025_any.append(code)
                    elif not c["fy_filing"]:
                        missing_2025_fy_only.append(code)

    print(f"Coverage report written: {out_path}")
    print()
    print("=" * 70)
    print("2025 GAP DIAGNOSIS")
    print("=" * 70)
    print(f"Companies with ZERO filings of any kind found for 2025: {len(missing_2025_any)}")
    if missing_2025_any:
        print(f"  -> {missing_2025_any[:15]}{' ...' if len(missing_2025_any) > 15 else ''}")
        print("  This means your statements_2025.csv (or the merged file) genuinely")
        print("  does not contain ANY row for these companies in 2025 - check the")
        print("  raw file / re-download that year if this list is large.")
    print(f"Companies with quarterly data but NO annual FY filing for 2025: {len(missing_2025_fy_only)}")
    if missing_2025_fy_only:
        print(f"  -> {missing_2025_fy_only[:15]}{' ...' if len(missing_2025_fy_only) > 15 else ''}")
        print("  This means the download stopped before their annual report was filed -")
        print("  most likely if the 2025 file's date range ends before ~June 2025,")
        print("  since that's when most March-fiscal-year-end companies report.")
    if not missing_2025_any and not missing_2025_fy_only:
        print("No structural gap detected for 2025 - if cells are still blank, check")
        print("the coverage report's BlankReason column for the specific cause per row.")
    print("=" * 70)


# ---------------------------------------------------------------------------

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    nikkei_codes, names = load_nikkei225()
    print(f"Loaded {len(nikkei_codes)} Nikkei 225 constituents.\n")

    fs_by_disclosure = load_fs_details_by_disclosure(nikkei_codes)
    coverage = build_company_year_records(nikkei_codes, names, fs_by_disclosure)
    if coverage is None:
        return

    print()
    write_wide_table(coverage, names)
    write_coverage_report(coverage, names)


if __name__ == "__main__":
    main()