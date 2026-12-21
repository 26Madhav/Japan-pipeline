"""
TOPIX PIPELINE - single file, mirrors imp_build_all.py but scoped to TOPIX
instead of Nikkei 225. Writes only into topix/.

HOW THE TOPIX UNIVERSE IS BUILT (READ THIS FIRST):
    TOPIX has ~1,700 constituents - too many to hand-curate reliably like
    the Nikkei 225 list. Since the 2022 TSE market restructuring, and
    especially after the "next-generation TOPIX" transition completed in
    October 2025, TOPIX is now overwhelmingly composed of TSE PRIME MARKET
    stocks (with legacy Standard-market names being phased out).

    This script builds the TOPIX universe as: every stock whose
    MarketCode/MarketCodeName in your own info_<year>.csv is "Prime"
    (TSE Prime Market). This is an APPROXIMATION, not the official JPX
    constituent list - a small number of edge cases (Special Alert stocks,
    issues pending delisting, very recently listed stocks) are excluded
    from real TOPIX but may still show as "Prime" in info.csv, and some
    legacy Standard-market names still in TOPIX won't be captured.

    For an EXACT match: download JPX's free monthly "List of TSE-listed
    Issues" file (https://www.jpx.co.jp/english/markets/statistics-equities/misc/01.html)
    and upload it - it can be cross-checked against this approximation.

Steps (same structure as imp_build_all.py):
    1. Build TOPIX universe            -> topix/01_topix_universe.csv
    2. Wide daily prices (TOPIX names) -> topix/02_daily_prices_wide.csv
    3. ROE, TOPIX universe, wide       -> topix/03_roe_all_years.csv
    4. ROCE, TOPIX universe, wide      -> topix/04_roce_all_years.csv
    5. PE/PB/PS, TOPIX universe, wide  -> topix/05_pe_pb_ps_all_years.csv

Usage:
    python topix_build_all.py
"""

import ast
import csv
from pathlib import Path
from datetime import datetime
from collections import defaultdict

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"
TOPIX_DIR = ROOT / "topix"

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

# MarketCodeName values that count as "Prime Market" (or its pre-2022
# restructuring equivalent). Your data uses Japanese labels - confirmed
# directly from your terminal output:
#   'プライム'   = Prime Market (current name, used from April 2022 onward)
#   '東証一部'   = TSE 1st Section (the OLD name for the same top tier,
#                  used in 2021 through early 2022 before the TSE market
#                  restructuring renamed it to Prime) - included so the
#                  universe is consistent across the whole 2021-2026 span
#                  instead of silently losing 2021/early-2022 top-tier
#                  stocks that hadn't been relabeled yet.
PRIME_MARKET_LABELS = {"プライム", "東証一部", "Prime", "Prime Market", "TSE Prime", "TSE Prime Market"}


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
    path = TOPIX_DIR / "01_topix_universe.csv"
    codes, names = set(), {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            c = row["Code"].strip()
            codes.add(c)
            names[c] = row.get("CompanyName", "")
    return codes, names


def step1_build_topix_universe():
    print("\n" + "=" * 70)
    print("STEP 1: Building TOPIX universe (Prime Market proxy)")
    print("=" * 70)

    prime_codes = {}
    market_labels_seen = defaultdict(int)

    for year in YEARS:
        info_path = CSV_DIR / f"info_{year}.csv"
        if not info_path.exists():
            print(f"  (info_{year}.csv not found, skipping)")
            continue
        with open(info_path, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                market_label = row.get("MarketCodeName", row.get("MarketCode", "")).strip()
                market_labels_seen[market_label] += 1
                if market_label in PRIME_MARKET_LABELS:
                    code = normalize_code(row.get("Code", ""))
                    if code:
                        prime_codes[code] = {
                            "CompanyName": row.get("CompanyName", ""),
                            "Sector17": row.get("Sector17CodeName", ""),
                            "Sector33": row.get("Sector33CodeName", ""),
                        }
        print(f"  Year {year}: {len(prime_codes):,} Prime-market codes so far")

    if not prime_codes:
        print("\nWARNING: 0 Prime-market stocks found. Actual MarketCodeName values seen in your data:")
        for label, count in sorted(market_labels_seen.items(), key=lambda x: -x[1]):
            print(f"    '{label}': {count:,} rows")
        print("Add the correct label to PRIME_MARKET_LABELS at the top of this script and re-run.")
        return

    print(f"\nTotal TOPIX-proxy (Prime Market) universe: {len(prime_codes):,} stocks")

    TOPIX_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TOPIX_DIR / "01_topix_universe.csv"
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "Sector17", "Sector33"])
        for code in sorted(prime_codes):
            info = prime_codes[code]
            writer.writerow([code, info["CompanyName"], info["Sector17"], info["Sector33"]])
    print(f"Output: {out_path}")


def step2_build_wide_prices(universe_codes):
    print("\n" + "=" * 70)
    print("STEP 2: Building wide daily prices (TOPIX universe)")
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
                code = normalize_code(row.get("Code", ""))
                if code not in universe_codes:
                    continue
                year_rows += 1
                total_rows += 1
                date = row.get("Date", "").strip()
                open_px = row.get("AdjustmentOpen", "")
                close_px = row.get("AdjustmentClose", "")
                if not date:
                    continue
                data.setdefault(date, {})[code] = (open_px, close_px)
                codes_seen.add(code)
            print(f"  {path.name}: {year_rows:,} TOPIX-universe rows")

    if not data:
        print("No daily_quotes data found for TOPIX universe - skipping wide price file.")
        return

    print(f"\nTotal rows: {total_rows:,}, unique dates: {len(data):,}, unique codes: {len(codes_seen):,}")

    sorted_codes = sorted(codes_seen)
    header = ["Date"]
    for code in sorted_codes:
        header += [f"{code}_Open", f"{code}_Close"]

    TOPIX_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TOPIX_DIR / "02_daily_prices_wide.csv"
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for i, date in enumerate(sorted(data.keys())):
            row = [date]
            day_data = data[date]
            for code in sorted_codes:
                if code in day_data:
                    row.extend(day_data[code])
                else:
                    row.extend(["", ""])
            writer.writerow(row)
            if (i + 1) % 250 == 0:
                print(f"  ... wrote {i + 1:,} dates")

    print(f"Output: {out_path}")


def step3_and_4_build_roe_roce(universe_codes, names):
    print("\n" + "=" * 70)
    print("STEP 3 & 4: Building ROE and ROCE (TOPIX universe, from fs_details)")
    print("=" * 70)

    results = {}
    years_seen = set()
    total_fy_rows = 0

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

                total_fy_rows += 1
                years_seen.add(fy_year)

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
                existing = results[code].get(fy_year)
                if existing is None or disclosed_date >= existing.get("disclosed_date", ""):
                    results[code][fy_year] = {"roe": roe, "roce": roce, "disclosed_date": disclosed_date}

    print(f"\nTotal FY rows processed (TOPIX universe): {total_fy_rows:,}")
    print(f"Fiscal years found: {sorted(years_seen)}")

    years_sorted = sorted(years_seen)
    all_codes_sorted = sorted(universe_codes)

    roe_path = TOPIX_DIR / "03_roe_all_years.csv"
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
    print(f"Output: {roe_path}")

    roce_path = TOPIX_DIR / "04_roce_all_years.csv"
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
    print(f"Output: {roce_path}")


def step5_build_pe_pb_ps(universe_codes, names):
    print("\n" + "=" * 70)
    print("STEP 5: Building PE / PB / PS (TOPIX universe)")
    print("=" * 70)

    price_series = {}
    for year in YEARS:
        path = CSV_DIR / f"daily_quotes_{year}.csv"
        if not path.exists():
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
    print(f"Priced stocks: {len(price_series):,}")

    results = {}
    years_seen = set()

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
                years_seen.add(fy_year)

                disclosed_date = parse_date(row.get("DisclosedDate", ""))
                eps = safe_float(row.get("EarningsPerShare"))
                bvps = safe_float(row.get("BookValuePerShare"))
                net_sales = safe_float(row.get("NetSales"))
                avg_shares = safe_float(row.get("AverageNumberOfShares"))

                entry_price = None
                if disclosed_date and code in price_series:
                    for d, close in price_series[code]:
                        if d >= disclosed_date:
                            entry_price = close
                            break

                pe = (entry_price / eps) if (entry_price and eps and eps > 0) else None
                pb = (entry_price / bvps) if (entry_price and bvps and bvps > 0) else None
                sales_per_share = (net_sales / avg_shares) if (net_sales is not None and avg_shares) else None
                ps = (entry_price / sales_per_share) if (entry_price and sales_per_share) else None

                results.setdefault(code, {})
                existing = results[code].get(fy_year)
                disclosed_str = row.get("DisclosedDate", "")
                if existing is None or disclosed_str >= existing.get("disclosed_date", ""):
                    results[code][fy_year] = {"pe": pe, "pb": pb, "ps": ps, "disclosed_date": disclosed_str}

    years_sorted = sorted(years_seen)
    all_codes_sorted = sorted(universe_codes)

    out_path = TOPIX_DIR / "05_pe_pb_ps_all_years.csv"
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

    print(f"Output: {out_path}")


def main():
    TOPIX_DIR.mkdir(parents=True, exist_ok=True)

    step1_build_topix_universe()
    universe_path = TOPIX_DIR / "01_topix_universe.csv"
    if not universe_path.exists():
        print("\nStopping - universe file wasn't created (see warning above).")
        return

    universe_codes, names = load_universe()
    print(f"\nTOPIX universe loaded: {len(universe_codes):,} stocks")

    step2_build_wide_prices(universe_codes)
    step3_and_4_build_roe_roce(universe_codes, names)
    step5_build_pe_pb_ps(universe_codes, names)

    print("\n" + "=" * 70)
    print("ALL STEPS COMPLETE. Everything is in the topix/ folder.")
    print("=" * 70)


if __name__ == "__main__":
    main()