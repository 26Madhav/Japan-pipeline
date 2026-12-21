"""
IMP PIPELINE - single file, does everything, writes only into imp/.

Run once, in order:
    1. Stock universe               -> imp/01_stock_universe.csv
    2. Wide daily prices (all market)-> imp/02_daily_prices_wide.csv
    3. ROE, whole market, wide       -> imp/03_roe_all_years.csv
    4. ROCE, whole market, wide      -> imp/04_roce_all_years.csv
    5. PE/PB/PS, whole market, wide  -> imp/05_pe_pb_ps_all_years.csv
                                        imp/05_pe_pb_ps_coverage_report.csv

Reads directly from data_csv/<type>_<year>.csv for years 2021-2026 - no
separate merge step needed first.

Usage:
    python imp_build_all.py

If step 2 (the slow, full-market wide price file) fails or you want to
skip it, just comment out its call in main() and re-run - steps 3-5 don't
depend on step 2's output (they read daily_quotes/statements per-year
files directly for their own needs).
"""

import ast
import csv
from pathlib import Path
from datetime import datetime
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
IMP_DIR = ROOT / "imp"

YEARS = [2021, 2022, 2023, 2024, 2025, 2026]

ROE_ROCE_ALIASES = {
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


# ---------------------------------------------------------------------------
# shared helpers
# ---------------------------------------------------------------------------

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
    path = IMP_DIR / "01_stock_universe.csv"
    codes, names = set(), {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            c = row["Code"].strip()
            codes.add(c)
            names[c] = row.get("CompanyName", "")
    return codes, names


# ---------------------------------------------------------------------------
# STEP 1: stock universe
# ---------------------------------------------------------------------------

def step1_build_stock_universe():
    print("\n" + "=" * 70)
    print("STEP 1: Building stock universe")
    print("=" * 70)

    info_by_code = {}
    price_years = defaultdict(set)
    fundamentals_years = defaultdict(set)

    for year in YEARS:
        info_path = CSV_DIR / f"info_{year}.csv"
        if info_path.exists():
            with open(info_path, newline="", encoding="utf-8-sig") as f:
                for row in csv.DictReader(f):
                    code = normalize_code(row.get("Code", ""))
                    if not code:
                        continue
                    info_by_code[code] = {
                        "CompanyName": row.get("CompanyName", ""),
                        "Sector17": row.get("Sector17CodeName", row.get("Sector17Code", "")),
                        "Sector33": row.get("Sector33CodeName", row.get("Sector33Code", "")),
                        "MarketCode": row.get("MarketCodeName", row.get("MarketCode", "")),
                    }
        else:
            print(f"  (info_{year}.csv not found, skipping)")

        dq_path = CSV_DIR / f"daily_quotes_{year}.csv"
        if dq_path.exists():
            with open(dq_path, newline="", encoding="utf-8-sig") as f:
                reader = csv.reader(f)
                header = next(reader, None)
                if header and "Code" in header:
                    idx = header.index("Code")
                    seen = set()
                    for row in reader:
                        if idx < len(row) and row[idx]:
                            seen.add(normalize_code(row[idx]))
                    for c in seen:
                        price_years[c].add(year)
        else:
            print(f"  (daily_quotes_{year}.csv not found, skipping)")

        st_path = CSV_DIR / f"statements_{year}.csv"
        if st_path.exists():
            with open(st_path, newline="", encoding="utf-8-sig") as f:
                reader = csv.reader(f)
                header = next(reader, None)
                if header and "LocalCode" in header:
                    idx = header.index("LocalCode")
                    seen = set()
                    for row in reader:
                        if idx < len(row) and row[idx]:
                            seen.add(normalize_code(row[idx]))
                    for c in seen:
                        fundamentals_years[c].add(year)
        else:
            print(f"  (statements_{year}.csv not found, skipping)")

        print(f"Year {year} processed.")

    all_codes = set(info_by_code) | set(price_years) | set(fundamentals_years)
    print(f"\nTotal unique stock codes found: {len(all_codes):,}")

    IMP_DIR.mkdir(parents=True, exist_ok=True)
    out_path = IMP_DIR / "01_stock_universe.csv"
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "Code", "CompanyName", "Sector17", "Sector33", "MarketCode",
            "FirstYearWithPriceData", "LastYearWithPriceData", "YearsOfPriceData",
            "HasFundamentalsData",
        ])
        for code in sorted(all_codes):
            info = info_by_code.get(code, {})
            years_with_price = sorted(price_years.get(code, set()))
            writer.writerow([
                code, info.get("CompanyName", ""), info.get("Sector17", ""),
                info.get("Sector33", ""), info.get("MarketCode", ""),
                years_with_price[0] if years_with_price else "",
                years_with_price[-1] if years_with_price else "",
                len(years_with_price),
                "Y" if code in fundamentals_years else "N",
            ])
    print(f"Output: {out_path}")


# ---------------------------------------------------------------------------
# STEP 2: wide daily prices, whole market
# ---------------------------------------------------------------------------

def step2_build_wide_prices():
    print("\n" + "=" * 70)
    print("STEP 2: Building wide daily prices (whole market - this is the slow one)")
    print("=" * 70)

    data = {}
    codes_seen = set()
    total_rows = 0

    for year in YEARS:
        path = CSV_DIR / f"daily_quotes_{year}.csv"
        if not path.exists():
            print(f"  (daily_quotes_{year}.csv not found, skipping)")
            continue
        print(f"Reading {path.name} ...")
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            year_rows = 0
            for row in reader:
                year_rows += 1
                total_rows += 1
                date = row.get("Date", "").strip()
                code = normalize_code(row.get("Code", ""))
                open_px = row.get("AdjustmentOpen", "")
                close_px = row.get("AdjustmentClose", "")
                if not date or not code:
                    continue
                data.setdefault(date, {})[code] = (open_px, close_px)
                codes_seen.add(code)
                if total_rows % 1000000 == 0:
                    print(f"  ... {total_rows:,} rows read so far")
            print(f"  {path.name}: {year_rows:,} rows")

    if not data:
        print("No daily_quotes files found - skipping wide price file.")
        return

    print(f"\nTotal rows read: {total_rows:,}")
    print(f"Unique dates: {len(data):,}, unique codes: {len(codes_seen):,}")
    print(f"Output will have {len(data):,} rows x {len(codes_seen) * 2 + 1:,} columns")
    print("Writing output (slow step for the full market)...")

    sorted_codes = sorted(codes_seen)
    header = ["Date"]
    for code in sorted_codes:
        header.append(f"{code}_Open")
        header.append(f"{code}_Close")

    IMP_DIR.mkdir(parents=True, exist_ok=True)
    out_path = IMP_DIR / "02_daily_prices_wide.csv"
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        dates_sorted = sorted(data.keys())
        for i, date in enumerate(dates_sorted):
            row = [date]
            day_data = data[date]
            for code in sorted_codes:
                if code in day_data:
                    row.append(day_data[code][0])
                    row.append(day_data[code][1])
                else:
                    row.append("")
                    row.append("")
            writer.writerow(row)
            if (i + 1) % 250 == 0:
                print(f"  ... wrote {i + 1:,} / {len(dates_sorted):,} dates")

    print(f"Output: {out_path}")


# ---------------------------------------------------------------------------
# STEP 3 & 4: ROE and ROCE, whole market, from fs_details
# ---------------------------------------------------------------------------

def _compute_roe_roce_from_fs_details(universe_codes):
    """Shared scan of fs_details for both ROE and ROCE - one pass, both metrics."""
    results = {}  # code -> year -> {"roe":, "roce":, "disclosed_date":}
    years_seen = set()
    total_fy_rows = 0
    parse_failures = 0

    for year in YEARS:
        path = CSV_DIR / f"fs_details_{year}.csv"
        if not path.exists():
            print(f"  (fs_details_{year}.csv not found, skipping)")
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
                    parse_failures += 1
                    continue

                fy_end_str = statement.get(FY_END_DATE_KEY, "")
                try:
                    fy_end_year = datetime.strptime(fy_end_str.strip(), "%Y-%m-%d").year
                except (ValueError, AttributeError):
                    disclosed = row.get("DisclosedDate", "")
                    try:
                        fy_end_year = datetime.strptime(disclosed.strip(), "%Y-%m-%d").year
                    except ValueError:
                        continue

                total_fy_rows += 1
                years_seen.add(fy_end_year)

                total_assets = extract_field(statement, ROE_ROCE_ALIASES["TotalAssets"])
                current_liab = extract_field(statement, ROE_ROCE_ALIASES["CurrentLiabilities"])
                operating_profit = extract_field(statement, ROE_ROCE_ALIASES["OperatingProfit"])
                profit_owners = extract_field(statement, ROE_ROCE_ALIASES["ProfitAttributableToOwners"])
                equity_owners = extract_field(statement, ROE_ROCE_ALIASES["EquityAttributableToOwners"])

                roe = (profit_owners / equity_owners) if (profit_owners is not None and equity_owners) else None

                roce = None
                if total_assets is not None and current_liab is not None and operating_profit is not None:
                    capital_employed = total_assets - current_liab
                    if capital_employed:
                        roce = operating_profit / capital_employed

                disclosed_date = row.get("DisclosedDate", "")
                results.setdefault(code, {})
                existing = results[code].get(fy_end_year)
                if existing is None or disclosed_date >= existing.get("disclosed_date", ""):
                    results[code][fy_end_year] = {"roe": roe, "roce": roce, "disclosed_date": disclosed_date}

    print(f"\nTotal FY rows processed (universe only): {total_fy_rows:,}")
    print(f"Dict parse failures: {parse_failures:,}")
    print(f"Fiscal years found: {sorted(years_seen)}")
    return results, sorted(years_seen)


def step3_and_4_build_roe_roce(universe_codes, names):
    print("\n" + "=" * 70)
    print("STEP 3 & 4: Building ROE and ROCE (whole market, from fs_details)")
    print("=" * 70)

    results, years_sorted = _compute_roe_roce_from_fs_details(universe_codes)
    all_codes_sorted = sorted(universe_codes)

    roe_path = IMP_DIR / "03_roe_all_years.csv"
    with open(roe_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"] + [f"ROE_{y}" for y in years_sorted])
        for code in all_codes_sorted:
            row = [code, names.get(code, "")]
            cy = results.get(code, {})
            for y in years_sorted:
                v = cy.get(y, {}).get("roe")
                row.append(round(v, 4) if v is not None else "")
            writer.writerow(row)
    companies_with_roe = sum(
        1 for code in all_codes_sorted
        if any(results.get(code, {}).get(y, {}).get("roe") is not None for y in years_sorted)
    )
    print(f"ROE: {companies_with_roe:,} / {len(all_codes_sorted):,} companies with at least one value")
    print(f"Output: {roe_path}")

    roce_path = IMP_DIR / "04_roce_all_years.csv"
    with open(roce_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"] + [f"ROCE_{y}" for y in years_sorted])
        for code in all_codes_sorted:
            row = [code, names.get(code, "")]
            cy = results.get(code, {})
            for y in years_sorted:
                v = cy.get(y, {}).get("roce")
                row.append(round(v, 4) if v is not None else "")
            writer.writerow(row)
    companies_with_roce = sum(
        1 for code in all_codes_sorted
        if any(results.get(code, {}).get(y, {}).get("roce") is not None for y in years_sorted)
    )
    print(f"ROCE: {companies_with_roce:,} / {len(all_codes_sorted):,} companies with at least one value")
    print(f"Output: {roce_path}")


# ---------------------------------------------------------------------------
# STEP 5: PE / PB / PS, whole market
# ---------------------------------------------------------------------------

def _build_price_index(universe_codes):
    price_series = {}
    for year in YEARS:
        path = CSV_DIR / f"daily_quotes_{year}.csv"
        if not path.exists():
            print(f"  (daily_quotes_{year}.csv not found, skipping for price index)")
            continue
        print(f"Indexing prices from {path.name} ...")
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                code = normalize_code(row.get("Code", ""))
                if code not in universe_codes:
                    continue
                d = parse_date(row.get("Date", ""))
                close = safe_float(row.get("AdjustmentClose", ""))
                if d is None or close is None:
                    continue
                price_series.setdefault(code, []).append((d, close))
    for code in price_series:
        price_series[code].sort(key=lambda pair: pair[0])
    return price_series


def _find_price_on_or_after(series, target_date):
    for d, close in series:
        if d >= target_date:
            return d, close
    return None, None


def step5_build_pe_pb_ps(universe_codes, names):
    print("\n" + "=" * 70)
    print("STEP 5: Building PE / PB / PS (whole market)")
    print("=" * 70)

    price_series = _build_price_index(universe_codes)
    print(f"Priced stocks: {len(price_series):,}")

    results = {}
    years_seen = set()
    total_fy_rows = 0

    for year in YEARS:
        path = CSV_DIR / f"statements_{year}.csv"
        if not path.exists():
            print(f"  (statements_{year}.csv not found, skipping)")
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

                fy_end = parse_date(row.get("CurrentFiscalYearEndDate", ""))
                fy_year = fy_end.year if fy_end else None
                if fy_year is None:
                    disclosed = parse_date(row.get("DisclosedDate", ""))
                    fy_year = disclosed.year if disclosed else None
                if fy_year is None:
                    continue

                total_fy_rows += 1
                years_seen.add(fy_year)

                disclosed_date = parse_date(row.get("DisclosedDate", ""))
                eps = safe_float(row.get("EarningsPerShare"))
                bvps = safe_float(row.get("BookValuePerShare"))
                net_sales = safe_float(row.get("NetSales"))
                avg_shares = safe_float(row.get("AverageNumberOfShares"))

                entry_price = None
                reason = ""
                if disclosed_date and code in price_series:
                    _, entry_price = _find_price_on_or_after(price_series[code], disclosed_date)
                if entry_price is None:
                    reason = "no trading price found on/after DisclosedDate"

                pe = (entry_price / eps) if (entry_price and eps and eps > 0) else None
                pb = (entry_price / bvps) if (entry_price and bvps and bvps > 0) else None
                sales_per_share = (net_sales / avg_shares) if (net_sales is not None and avg_shares) else None
                ps = (entry_price / sales_per_share) if (entry_price and sales_per_share) else None

                if entry_price is not None and eps is None:
                    reason = "EarningsPerShare missing (PE blank)"
                if entry_price is not None and bvps is None:
                    reason = (reason + "; " if reason else "") + "BookValuePerShare missing (PB blank)"

                results.setdefault(code, {})
                existing = results[code].get(fy_year)
                disclosed_str = row.get("DisclosedDate", "")
                if existing is None or disclosed_str >= existing.get("disclosed_date", ""):
                    results[code][fy_year] = {
                        "pe": pe, "pb": pb, "ps": ps,
                        "reason": reason, "disclosed_date": disclosed_str,
                    }

    print(f"\nTotal FY rows processed: {total_fy_rows:,}")
    print(f"Fiscal years found: {sorted(years_seen)}")

    years_sorted = sorted(years_seen)
    all_codes_sorted = sorted(universe_codes)

    out_path = IMP_DIR / "05_pe_pb_ps_all_years.csv"
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        header = ["Code", "CompanyName"]
        header += [f"PE_{y}" for y in years_sorted]
        header += [f"PB_{y}" for y in years_sorted]
        header += [f"PS_{y}" for y in years_sorted]
        writer.writerow(header)
        for code in all_codes_sorted:
            row = [code, names.get(code, "")]
            cy = results.get(code, {})
            for y in years_sorted:
                v = cy.get(y, {}).get("pe")
                row.append(round(v, 2) if v is not None else "")
            for y in years_sorted:
                v = cy.get(y, {}).get("pb")
                row.append(round(v, 2) if v is not None else "")
            for y in years_sorted:
                v = cy.get(y, {}).get("ps")
                row.append(round(v, 2) if v is not None else "")
            writer.writerow(row)

    coverage_path = IMP_DIR / "05_pe_pb_ps_coverage_report.csv"
    with open(coverage_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "Year", "PE", "PB", "PS", "BlankReason"])
        for code in all_codes_sorted:
            cy = results.get(code, {})
            for y in years_sorted:
                c = cy.get(y)
                if c is None:
                    writer.writerow([code, names.get(code, ""), y, "", "", "",
                                      "no FY statements filing found for this company/year"])
                else:
                    writer.writerow([code, names.get(code, ""), y,
                                      round(c["pe"], 2) if c["pe"] is not None else "",
                                      round(c["pb"], 2) if c["pb"] is not None else "",
                                      round(c["ps"], 2) if c["ps"] is not None else "",
                                      c["reason"]])

    print(f"Output: {out_path}")
    print(f"Coverage report: {coverage_path}")


# ---------------------------------------------------------------------------

def main():
    IMP_DIR.mkdir(parents=True, exist_ok=True)

    step1_build_stock_universe()
    universe_codes, names = load_universe()
    print(f"\nUniverse loaded: {len(universe_codes):,} stocks")

    step2_build_wide_prices()
    step3_and_4_build_roe_roce(universe_codes, names)
    step5_build_pe_pb_ps(universe_codes, names)

    print("\n" + "=" * 70)
    print("ALL STEPS COMPLETE. Everything is in the imp/ folder:")
    print("  imp/01_stock_universe.csv")
    print("  imp/02_daily_prices_wide.csv")
    print("  imp/03_roe_all_years.csv")
    print("  imp/04_roce_all_years.csv")
    print("  imp/05_pe_pb_ps_all_years.csv")
    print("  imp/05_pe_pb_ps_coverage_report.csv")
    print("=" * 70)


if __name__ == "__main__":
    main()