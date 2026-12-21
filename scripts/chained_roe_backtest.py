"""
CHAINED ROE/RoCE-filter vs TOPIX Index Constituent Backtest.

Imports real constants and helper functions from topiximp_backtest_value_vs_topix.py.

FILTER SIDE:
    Phase 1: TOTAL_CAPITAL split equally across 2024 filter-passing stock list.
    Liquidate at 2025 checkpoint (real ending portfolio value).
    Phase 2: Reinvest liquidation value equally across 2025 filter-passing stock list.

TOPIX SIDE (CHAINED EQUAL-WEIGHT INDEX CONSTITUENTS):
    Phase 1: TOTAL_CAPITAL split equally across ALL 2024 TOPIX index constituent stocks.
    Liquidate at 2025 checkpoint (real ending portfolio value).
    Phase 2: Reinvest liquidation value equally across ALL 2025 TOPIX index constituent stocks.

Both sides use the EXACT SAME chaining logic and phase-builder function (build_chained_portfolio).
"""

import sys
import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from topiximp_backtest_value_vs_topix import (
    ROOT, TOPIXIMP_DIR, TOPIX_DIR,
    STOCKS_FILE, STOCK_PRICES_FILE,
    ENTRY_TARGET, CHECKPOINT_2025, CHECKPOINT_2026, TOTAL_CAPITAL,
    load_stock_universe, load_stock_prices,
    first_date_on_or_after, forward_fill, compute_metrics,
)

FILTER_YEAR2_FILE_OVERRIDE = None


def find_filter_year2_file():
    """
    Scans TOPIXIMP_DIR for a CSV that looks like the 2025 filter list: a
    "Code" column, filename different from the confirmed 2024 STOCKS_FILE,
    and containing "2025" or "filter" in the name.
    """
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        arg_path = Path(sys.argv[1])
        if not arg_path.is_absolute():
            arg_path = TOPIXIMP_DIR / arg_path.name if (TOPIXIMP_DIR / arg_path.name).exists() else ROOT / arg_path
        if arg_path.exists():
            print(f"Using CLI argument for Year 2 filter list: {arg_path.name}")
            return arg_path

    if FILTER_YEAR2_FILE_OVERRIDE is not None:
        return FILTER_YEAR2_FILE_OVERRIDE

    if not TOPIXIMP_DIR.exists():
        print(f"MISSING FOLDER: {TOPIXIMP_DIR}")
        return None

    all_csvs = sorted(TOPIXIMP_DIR.glob("*.csv"))
    candidates_2025 = []
    candidates_other = []

    for p in all_csvs:
        try:
            with open(p, newline="", encoding="utf-8-sig") as f:
                header = f.readline()
            if "Code" not in header:
                continue
        except Exception:
            continue

        if p.resolve() == STOCKS_FILE.resolve():
            continue

        name_lower = p.name.lower()
        if "topix" in name_lower or "constituent" in name_lower:
            continue  # ignore TOPIX constituent files here

        if "2025" in name_lower:
            candidates_2025.append(p)
        elif "filter" in name_lower or "passing" in name_lower:
            candidates_other.append(p)

    if len(candidates_2025) == 1:
        print(f"Auto-detected 2025 filter list: {candidates_2025[0].name}")
        return candidates_2025[0]
    elif len(candidates_2025) > 1:
        print(f"\nMultiple 2025 filter files found in {TOPIXIMP_DIR}:")
        for p in candidates_2025:
            print(f"  - {p.name}")
        return candidates_2025[0]

    print(f"\nNo 2025-specific filter file found in {TOPIXIMP_DIR}.")
    if candidates_other:
        print("Available passing stock files in topiximp/:")
        for p in candidates_other:
            print(f"  - {p.name}")
    print(f"Using default fallback (2024 STOCKS_FILE): {STOCKS_FILE.name}")
    return STOCKS_FILE


def find_topix_constituent_files():
    """
    Scans TOPIXIMP_DIR for CSV files with a 'Code' header containing:
      Year 1 (2024): ('topix' or 'constituent') AND '2024'
      Year 2 (2025): ('topix' or 'constituent') AND '2025'

    If ambiguous, prints candidates to pick.
    If missing, extracts them from topix/00_topix_membership_yearwise.csv.
    """
    if not TOPIXIMP_DIR.exists():
        print(f"MISSING FOLDER: {TOPIXIMP_DIR}")
        return None, None

    all_csvs = sorted(TOPIXIMP_DIR.glob("*.csv"))
    cand_2024 = []
    cand_2025 = []

    for p in all_csvs:
        try:
            with open(p, newline="", encoding="utf-8-sig") as f:
                header = f.readline()
            if "Code" not in header:
                continue
        except Exception:
            continue

        name_lower = p.name.lower()
        if "topix" in name_lower or "constituent" in name_lower:
            if "2024" in name_lower:
                cand_2024.append(p)
            elif "2025" in name_lower:
                cand_2025.append(p)

    file_2024 = None
    file_2025 = None

    if len(cand_2024) == 1:
        file_2024 = cand_2024[0]
        print(f"Auto-detected 2024 TOPIX constituent list: {file_2024.name}")
    elif len(cand_2024) > 1:
        print(f"\nAmbiguous 2024 TOPIX constituent files found in {TOPIXIMP_DIR}:")
        for p in cand_2024:
            print(f"  - {p.name}")
        file_2024 = cand_2024[0]

    if len(cand_2025) == 1:
        file_2025 = cand_2025[0]
        print(f"Auto-detected 2025 TOPIX constituent list: {file_2025.name}")
    elif len(cand_2025) > 1:
        print(f"\nAmbiguous 2025 TOPIX constituent files found in {TOPIXIMP_DIR}:")
        for p in cand_2025:
            print(f"  - {p.name}")
        file_2025 = cand_2025[0]

    # Fallback to yearwise membership file if missing
    mem_file = TOPIX_DIR / "00_topix_membership_yearwise.csv"
    if (file_2024 is None or file_2025 is None) and mem_file.exists():
        print(f"Extracting missing TOPIX constituent files from {mem_file.name} ...")
        with open(mem_file, newline="", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))

        if file_2024 is None:
            file_2024 = TOPIXIMP_DIR / "00_topix_constituents_2024.csv"
            codes_2024 = [r["Code"].strip() for r in rows if r.get("TOPIX_2024") == "Y"]
            with open(file_2024, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["Code"])
                for c in codes_2024:
                    writer.writerow([c])
            print(f"Generated {file_2024.name} ({len(codes_2024)} codes).")

        if file_2025 is None:
            file_2025 = TOPIXIMP_DIR / "00_topix_constituents_2025.csv"
            codes_2025 = [r["Code"].strip() for r in rows if r.get("TOPIX_2025") == "Y"]
            with open(file_2025, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["Code"])
                for c in codes_2025:
                    writer.writerow([c])
            print(f"Generated {file_2025.name} ({len(codes_2025)} codes).")

    return file_2024, file_2025


def load_universe_from(path):
    """Parametrized loader for single-column 'Code' CSV files."""
    if path is None or not path.exists():
        print(f"MISSING INPUT: {path}")
        return None
    with open(path, newline="", encoding="utf-8-sig") as f:
        codes = [row["Code"].strip() for row in csv.DictReader(f) if row.get("Code")]
    if not codes:
        print(f"WARNING: {path} loaded but contains 0 codes.")
    return codes


def build_phase_series(stock_series, universe_codes, start_date, capital, all_dates, end_date):
    """
    Equal-weight buy-and-hold portfolio series over [start_date, end_date],
    seeded with 'capital'.
    """
    codes_ok = [c for c in universe_codes if c in stock_series and start_date in stock_series[c]]
    if not codes_ok:
        return None, None

    per_stock_capital = capital / len(codes_ok)
    shares = {c: per_stock_capital / stock_series[c][start_date] for c in codes_ok}

    value_by_date = {}
    last_val = None
    for d in all_dates:
        if d < start_date or d > end_date:
            continue
        total, any_price = 0.0, False
        for c in codes_ok:
            ps = stock_series[c]
            if d in ps:
                total += shares[c] * ps[d]
                any_price = True
        if any_price:
            value_by_date[d] = total
            last_val = total
        elif last_val is not None:
            value_by_date[d] = last_val  # forward-fill within phase

    diagnostics = {
        "n_stocks": len(codes_ok),
        "n_universe": len(universe_codes),
        "per_stock_capital": per_stock_capital,
    }
    return value_by_date, diagnostics


def build_chained_portfolio(stock_series, universe_year1, universe_year2,
                           entry_date, rebalance_date, final_date, all_dates):
    """
    Continuous 2-year chained equal-weight portfolio:
    Phase 1 (year 1) -> liquidate at rebalance_date -> Phase 2 (year 2).
    """
    phase1_values, phase1_diag = build_phase_series(
        stock_series, universe_year1, entry_date, TOTAL_CAPITAL, all_dates, rebalance_date)
    if phase1_values is None or rebalance_date not in phase1_values:
        return None, None
    liquidation_value = phase1_values[rebalance_date]

    phase2_values, phase2_diag = build_phase_series(
        stock_series, universe_year2, rebalance_date, liquidation_value, all_dates, final_date)
    if phase2_values is None:
        return None, None

    combined = dict(phase1_values)
    combined.update(phase2_values)

    last_phase2_date = max(phase2_values)
    diag = {
        "phase1_stocks_used": phase1_diag["n_stocks"], "phase1_universe_size": phase1_diag["n_universe"],
        "phase1_start_capital": round(TOTAL_CAPITAL, 2), "phase1_end_value": round(liquidation_value, 2),
        "phase2_stocks_used": phase2_diag["n_stocks"], "phase2_universe_size": phase2_diag["n_universe"],
        "phase2_start_capital": round(liquidation_value, 2),
        "phase2_end_value": round(phase2_values[last_phase2_date], 2),
    }
    return combined, diag
