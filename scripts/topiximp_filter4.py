"""
TOPIXIMP - FILTER 4: Cheapness filter - top 50% by composite PE+PB+PS score.

Applied on top of Filter 3's survivors. Matches the deck exactly:
    "Top 50% on composite score of PE + PB + PS ratios. Among all quality
    stocks, we only pick the cheaper half."

HOW THE COMPOSITE SCORE IS BUILT (a real methodological choice, stated
explicitly since the deck doesn't spell out the mechanics):

    PE, PB, and PS are on different scales (a PE of 15 and a PB of 1.5
    aren't directly comparable), so combining them as a raw sum would let
    whichever ratio has the biggest numbers dominate the composite. To
    combine them fairly, each ratio is converted to a PERCENTILE RANK
    within this stock universe first (0 = cheapest, 1 = most expensive,
    for that ratio), and the composite score is the AVERAGE of the three
    percentile ranks. Lower composite score = cheaper overall. This is a
    standard, scale-invariant way to combine valuation ratios and is the
    most defensible interpretation of "composite score of PE + PB + PS"
    without the deck specifying exact weights or a normalization method.

    Which year's PE/PB/PS is used: the MOST RECENT year available for
    each stock (2023, the latest year in your factor data) - consistent
    with this being a point-in-time selection filter, not a multi-year
    check like Filters 1-3.

A stock needs ALL THREE of PE, PB, PS for that year to be included in the
ranking at all - if any is missing, it can't be fairly ranked against
stocks that have all three, so it's excluded and reported separately
(not silently dropped).

Input:  topiximp/03_filter3_passing_stocks.csv   (Filter 3 survivors)
        topix/05_pe_pb_ps_all_years.csv          (source PE/PB/PS values)
Outputs (in topiximp/):
    04_filter4_passing_stocks.csv        - the cheapest 50%, with their
                                            actual PE/PB/PS and composite score
    04_filter4_rejected_expensive.csv    - the more expensive 50%, ranked,
                                            for context
    04_filter4_excluded_missing_data.csv - stocks that couldn't be ranked
                                            at all (missing PE/PB/PS)
    04_filter4_SUMMARY.txt

Usage:
    python topiximp_filter4.py
"""

import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"

RANKING_YEAR = 2023

INPUT_STOCKS = TOPIXIMP_DIR / "03_filter3_passing_stocks.csv"
PE_PB_PS_FILE = TOPIX_DIR / "05_pe_pb_ps_all_years.csv"


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def percentile_ranks(values):
    """
    values: list of (code, value). Returns dict code -> percentile rank
    (0.0 = cheapest/lowest value, 1.0 = most expensive/highest value).
    Ties get the same rank (average rank method).
    """
    sorted_vals = sorted(values, key=lambda pair: pair[1])
    n = len(sorted_vals)
    ranks = {}
    i = 0
    while i < n:
        j = i
        while j < n and sorted_vals[j][1] == sorted_vals[i][1]:
            j += 1
        avg_rank = (i + j - 1) / 2
        percentile = avg_rank / (n - 1) if n > 1 else 0.0
        for k in range(i, j):
            ranks[sorted_vals[k][0]] = percentile
        i = j
    return ranks


def main():
    if not INPUT_STOCKS.exists():
        print(f"MISSING INPUT: {INPUT_STOCKS} - run topiximp_filter3.py first.")
        return
    if not PE_PB_PS_FILE.exists():
        print(f"MISSING INPUT: {PE_PB_PS_FILE} - run topix_build_all.py first.")
        return

    with open(INPUT_STOCKS, newline="", encoding="utf-8-sig") as f:
        stock_rows = list(csv.DictReader(f))
    stock_codes = [row["Code"].strip() for row in stock_rows]
    stock_names = {row["Code"].strip(): row.get("CompanyName", "") for row in stock_rows}
    print(f"Stocks entering Filter 4 (Filter 3 survivors): {len(stock_codes):,}")

    with open(PE_PB_PS_FILE, newline="", encoding="utf-8-sig") as f:
        pe_pb_ps_rows = {row["Code"].strip(): row for row in csv.DictReader(f)}

    pe_col, pb_col, ps_col = f"PE_{RANKING_YEAR}", f"PB_{RANKING_YEAR}", f"PS_{RANKING_YEAR}"

    rankable = []
    missing_data = []

    for code in stock_codes:
        row = pe_pb_ps_rows.get(code)
        if row is None:
            missing_data.append((code, "stock not found in PE/PB/PS file at all"))
            continue

        pe = safe_float(row.get(pe_col, ""))
        pb = safe_float(row.get(pb_col, ""))
        ps = safe_float(row.get(ps_col, ""))

        missing_fields = []
        if pe is None:
            missing_fields.append(pe_col)
        if pb is None:
            missing_fields.append(pb_col)
        if ps is None:
            missing_fields.append(ps_col)

        if missing_fields:
            missing_data.append((code, "; ".join(missing_fields)))
        else:
            rankable.append((code, pe, pb, ps))

    print(f"Rankable (have PE, PB, AND PS for {RANKING_YEAR}): {len(rankable):,}")
    print(f"Excluded (missing at least one ratio): {len(missing_data):,}")

    if not rankable:
        print("\nNo stocks have complete PE/PB/PS data for this year - cannot rank. Stopping.")
        return

    pe_ranks = percentile_ranks([(c, pe) for c, pe, pb, ps in rankable])
    pb_ranks = percentile_ranks([(c, pb) for c, pe, pb, ps in rankable])
    ps_ranks = percentile_ranks([(c, ps) for c, pe, pb, ps in rankable])

    composite = []
    for code, pe, pb, ps in rankable:
        score = (pe_ranks[code] + pb_ranks[code] + ps_ranks[code]) / 3.0
        composite.append((code, pe, pb, ps, score))

    composite.sort(key=lambda row: row[4])

    n = len(composite)
    cutoff = n // 2
    cheapest_half = composite[:cutoff] if cutoff > 0 else composite[:1]
    expensive_half = composite[len(cheapest_half):]

    print(f"\nTotal rankable: {n:,}")
    print(f"Cheapest 50% (PASS): {len(cheapest_half):,}")
    print(f"More expensive 50% (do not pass): {len(expensive_half):,}")

    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)

    pass_path = TOPIXIMP_DIR / "04_filter4_passing_stocks.csv"
    with open(pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "PE", "PB", "PS", "CompositeScore_LowerIsCheaper", "Rank"])
        for rank, (code, pe, pb, ps, score) in enumerate(cheapest_half, start=1):
            writer.writerow([code, stock_names.get(code, ""), pe, pb, ps, round(score, 4), rank])
    print(f"Output: {pass_path}")

    expensive_path = TOPIXIMP_DIR / "04_filter4_rejected_expensive.csv"
    with open(expensive_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "PE", "PB", "PS", "CompositeScore_LowerIsCheaper", "Rank"])
        for rank, (code, pe, pb, ps, score) in enumerate(expensive_half, start=len(cheapest_half) + 1):
            writer.writerow([code, stock_names.get(code, ""), pe, pb, ps, round(score, 4), rank])
    print(f"Output: {expensive_path}")

    missing_path = TOPIXIMP_DIR / "04_filter4_excluded_missing_data.csv"
    with open(missing_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "MissingReason"])
        for code, reason in missing_data:
            writer.writerow([code, stock_names.get(code, ""), reason])
    print(f"Output: {missing_path}")

    total = len(stock_codes)
    summary_path = TOPIXIMP_DIR / "04_filter4_SUMMARY.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write(f"FILTER 4 SUMMARY (cheapest 50% by PE+PB+PS composite, {RANKING_YEAR} data)\n")
        f.write("=" * 65 + "\n")
        f.write(f"Entered Filter 4 (Filter 3 survivors): {total:,}\n")
        f.write(f"Excluded (missing PE/PB/PS data): {len(missing_data):,}\n")
        f.write(f"Rankable: {len(rankable):,}\n")
        f.write(f"PASSED (cheapest 50%): {len(cheapest_half):,}\n")
        f.write(f"Did not pass (more expensive half): {len(expensive_half):,}\n")

    print(f"\n{'=' * 65}")
    print(f"FINAL ANSWER: {len(cheapest_half):,} / {total:,} stocks passed Filter 4 "
          f"(cheapest 50% of {len(rankable):,} rankable stocks)")
    print(f"Full summary: {summary_path}")
    print(f"{'=' * 65}")


if __name__ == "__main__":
    main()
