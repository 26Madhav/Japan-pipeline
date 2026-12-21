"""
IMP PIPELINE - SCRIPT 8: ROE/ROCE with a real fallback source, plus a gaps
report that explains every remaining blank cell.

Calculates using the Average Balance method:
    Avg_Equity = (Equity_Y + Equity_Y-1) / 2
If previous year is unavailable, falls back to Ending Balance (Equity_Y).

Requires: imp/01_stock_universe.csv (run imp_01 first, or imp_build_all.py)

Inputs:
    data_csv/fs_details_2021.csv ... _2026.csv
    data_csv/statements_2021.csv ... _2026.csv

Outputs (all in imp/):
    03_roe_all_years.csv          - ROE wide table, now with fallback applied
    04_roce_all_years.csv         - ROCE wide table (unchanged logic)
    08_roe_roce_gaps_report.csv   - per company per year: value, which
                                    source produced it, and the EXACT reason
                                    if still blank

Usage:
    python imp_08_roe_roce_with_fallback.py
"""

import ast
import csv
from pathlib import Path
from datetime import datetime

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
IMP_DIR = ROOT / "imp"
UNIVERSE_FILE = IMP_DIR / "01_stock_universe.csv"

YEARS = [2021, 2022, 2023, 2024, 2025, 2026]

FS_ALIASES = {
    "TotalAssets": ["Assets", "Assets (IFRS)"],
    "CurrentLiabilities": ["Current liabilities", "Current liabilities (IFRS)"],
    "OperatingProfit": ["Operating profit (loss)", "Operating profit (loss) (IFRS)"],
    "ProfitAttributableToOwners": [
        "Profit (loss) attributable to owners of parent",
        "Profit (loss) attributable to owners of parent (IFRS)",
    ],
    "EquityAttributableToOwners": [
        "Shareholders' equity",
        "Equity attributable to owners of parent (IFRS)",
    ],
}
FY_END_DATE_KEY = "Current fiscal year end date, DEI"


def normalize_code(raw):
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


def parse_date(s):
    if not s:
        return None
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def extract_field(statement, aliases):
    for name in aliases:
        if name in statement and statement[name] not in ("", None):
            val = safe_float(statement[name])
            if val is not None:
                return val
    return None


def load_universe():
    codes, names = set(), {}
    with open(UNIVERSE_FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            c = row["Code"].strip()
            codes.add(c)
            names[c] = row.get("CompanyName", "")
    return codes, names


def scan_fs_details(universe_codes):
    """code -> year -> {raw fields, disclosed_date}"""
    results = {}
    years_seen = set()

    for year in YEARS:
        path = CSV_DIR / f"fs_details_{year}.csv"
        if not path.exists():
            continue
        print(f"Reading {path.name} ...")
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                code = normalize_code(row.get("LocalCode", ""))
                if code not in universe_codes:
                    continue
                doc_type = row.get("TypeOfDocument", "")
                if not doc_type.startswith("FY"):
                    continue

                try:
                    statement = ast.literal_eval(row["FinancialStatement"])
                except (ValueError, SyntaxError, KeyError):
                    continue

                fy_end_str = statement.get(FY_END_DATE_KEY, "")
                try:
                    fy_year = datetime.strptime(fy_end_str.strip(), "%Y-%m-%d").year
                except (ValueError, AttributeError):
                    disclosed = row.get("DisclosedDate", "")
                    try:
                        fy_year = datetime.strptime(disclosed.strip(), "%Y-%m-%d").year
                    except ValueError:
                        continue

                years_seen.add(fy_year)

                total_assets = extract_field(statement, FS_ALIASES["TotalAssets"])
                current_liab = extract_field(statement, FS_ALIASES["CurrentLiabilities"])
                operating_profit = extract_field(statement, FS_ALIASES["OperatingProfit"])
                profit_owners = extract_field(statement, FS_ALIASES["ProfitAttributableToOwners"])
                equity_owners = extract_field(statement, FS_ALIASES["EquityAttributableToOwners"])
                disclosed_date = row.get("DisclosedDate", "")

                results.setdefault(code, {})
                existing = results[code].get(fy_year)
                if existing is None or disclosed_date >= existing.get("disclosed_date", ""):
                    results[code][fy_year] = {
                        "profit_owners": profit_owners,
                        "equity_owners": equity_owners,
                        "total_assets": total_assets,
                        "current_liab": current_liab,
                        "operating_profit": operating_profit,
                        "disclosed_date": disclosed_date,
                    }

    return results, years_seen


def scan_statements_for_roe_fallback(universe_codes):
    """code -> year -> {raw fields, disclosed_date} using Profit/Equity from statements.csv"""
    results = {}
    years_seen = set()

    for year in YEARS:
        path = CSV_DIR / f"statements_{year}.csv"
        if not path.exists():
            continue
        print(f"Reading {path.name} (for ROE fallback) ...")
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                code = normalize_code(row.get("LocalCode", ""))
                if code not in universe_codes:
                    continue
                doc_type = row.get("TypeOfDocument", "")
                if not doc_type.startswith("FY"):
                    continue

                fy_end = parse_date(row.get("CurrentFiscalYearEndDate", ""))
                fy_year = fy_end.year if fy_end else None
                if fy_year is None:
                    disclosed = parse_date(row.get("DisclosedDate", ""))
                    fy_year = disclosed.year if disclosed else None
                if fy_year is None:
                    continue

                years_seen.add(fy_year)

                profit = safe_float(row.get("Profit"))
                equity = safe_float(row.get("Equity"))
                disclosed_date = row.get("DisclosedDate", "")

                results.setdefault(code, {})
                existing = results[code].get(fy_year)
                if existing is None or disclosed_date >= existing.get("disclosed_date", ""):
                    results[code][fy_year] = {
                        "profit": profit, 
                        "equity": equity,
                        "disclosed_date": disclosed_date
                    }

    return results, years_seen


def main():
    universe_codes, names = load_universe()
    print(f"Universe size: {len(universe_codes):,} stocks\n")

    fs_results, fs_years = scan_fs_details(universe_codes)
    stmt_results, stmt_years = scan_statements_for_roe_fallback(universe_codes)

    all_years = sorted(fs_years | stmt_years)
    all_codes_sorted = sorted(universe_codes)
    print(f"\nFiscal years found (combined): {all_years}")

    combined = {}
    for code in all_codes_sorted:
        combined[code] = {}
        for y in all_years:
            fs = fs_results.get(code, {}).get(y, {})
            stmt = stmt_results.get(code, {}).get(y, {})
            
            fs_prev = fs_results.get(code, {}).get(y - 1, {})
            stmt_prev = stmt_results.get(code, {}).get(y - 1, {})

            # --- ROE (Primary from fs_details) ---
            profit = fs.get("profit_owners")
            eq_curr = fs.get("equity_owners")
            eq_prev = fs_prev.get("equity_owners")
            
            fs_roe = None
            fs_roe_reason = ""
            if profit is not None and eq_curr is not None:
                avg_eq = eq_curr
                if eq_prev is not None:
                    avg_eq = (eq_curr + eq_prev) / 2.0
                
                if avg_eq != 0:
                    fs_roe = profit / avg_eq
                else:
                    fs_roe_reason = "fs_details average equity is 0"
            else:
                fs_roe_reason = "fs_details has no Profit/Equity for this filing"
                
            # --- ROE (Fallback from statements) ---
            stmt_profit = stmt.get("profit")
            stmt_eq_curr = stmt.get("equity")
            stmt_eq_prev = stmt_prev.get("equity")
            
            stmt_roe = None
            if stmt_profit is not None and stmt_eq_curr is not None:
                avg_eq = stmt_eq_curr
                if stmt_eq_prev is not None:
                    avg_eq = (stmt_eq_curr + stmt_eq_prev) / 2.0
                
                if avg_eq != 0:
                    stmt_roe = stmt_profit / avg_eq
            
            # Decide final ROE
            if fs_roe is not None:
                final_roe, roe_source, roe_reason = fs_roe, "fs_details", ""
            elif stmt_roe is not None:
                final_roe, roe_source, roe_reason = stmt_roe, "statements_fallback", ""
            else:
                final_roe, roe_source = None, ""
                if code not in fs_results and code not in stmt_results:
                    roe_reason = "no FY filing found for this company in either source at all"
                elif y not in fs_results.get(code, {}) and y not in stmt_results.get(code, {}):
                    roe_reason = "no FY filing found for this company/year in either source"
                else:
                    base_reason = fs_roe_reason
                    roe_reason = (base_reason + "; also missing/zero Profit or Equity in statements").strip("; ")

            # --- ROCE (Primary only, no fallback) ---
            op = fs.get("operating_profit")
            ta_curr = fs.get("total_assets")
            cl_curr = fs.get("current_liab")
            
            ce_curr = None
            if ta_curr is not None and cl_curr is not None:
                ce_curr = ta_curr - cl_curr
                
            ce_prev = None
            ta_prev = fs_prev.get("total_assets")
            cl_prev = fs_prev.get("current_liab")
            if ta_prev is not None and cl_prev is not None:
                ce_prev = ta_prev - cl_prev
                
            final_roce = None
            roce_reason = ""
            if op is not None and ce_curr is not None:
                avg_ce = ce_curr
                if ce_prev is not None:
                    avg_ce = (ce_curr + ce_prev) / 2.0
                
                if avg_ce != 0:
                    final_roce = op / avg_ce
                else:
                    roce_reason = "Average Capital Employed is 0"
            else:
                if y not in fs_results.get(code, {}):
                    roce_reason = "no FY filing found in fs_details for this company/year (no fallback exists for ROCE)"
                else:
                    roce_reason = "fs_details has no Assets/Current-liabilities/Operating-profit for this filing (no fallback source exists for ROCE)"
                    
            if final_roce is not None:
                roce_reason = ""
                
            combined[code][y] = {
                "roe": final_roe, "roe_source": roe_source, "roe_reason": roe_reason,
                "roce": final_roce, "roce_reason": roce_reason,
            }

    roe_path = IMP_DIR / "03_roe_all_years.csv"
    with open(roe_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"] + [f"ROE_{y}" for y in all_years])
        for code in all_codes_sorted:
            row = [code, names.get(code, "")]
            for y in all_years:
                v = combined[code][y]["roe"]
                row.append(round(v, 4) if v is not None else "")
            writer.writerow(row)
    roe_covered = sum(1 for c in all_codes_sorted if any(combined[c][y]["roe"] is not None for y in all_years))
    print(f"\nROE: {roe_covered:,} / {len(all_codes_sorted):,} companies with at least one value")
    print(f"Output: {roe_path}")

    roce_path = IMP_DIR / "04_roce_all_years.csv"
    with open(roce_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"] + [f"ROCE_{y}" for y in all_years])
        for code in all_codes_sorted:
            row = [code, names.get(code, "")]
            for y in all_years:
                v = combined[code][y]["roce"]
                row.append(round(v, 4) if v is not None else "")
            writer.writerow(row)
    roce_covered = sum(1 for c in all_codes_sorted if any(combined[c][y]["roce"] is not None for y in all_years))
    print(f"ROCE: {roce_covered:,} / {len(all_codes_sorted):,} companies with at least one value")
    print(f"Output: {roce_path}")

    gaps_path = IMP_DIR / "08_roe_roce_gaps_report.csv"
    with open(gaps_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "Year", "ROE", "ROE_Source", "ROE_BlankReason",
                          "ROCE", "ROCE_BlankReason"])
        for code in all_codes_sorted:
            for y in all_years:
                c = combined[code][y]
                writer.writerow([
                    code, names.get(code, ""), y,
                    round(c["roe"], 4) if c["roe"] is not None else "",
                    c["roe_source"],
                    c["roe_reason"],
                    round(c["roce"], 4) if c["roce"] is not None else "",
                    c["roce_reason"],
                ])
    print(f"Gaps report: {gaps_path}")


if __name__ == "__main__":
    main()
