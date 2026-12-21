"""
TOPIXIMP - Modular Value Filter Funnel Runner

Runs the 4-step Value Filter Funnel (Filter 1 -> Filter 2 -> Filter 3 -> Filter 4)
for any configurable 3-year lookback period and ranking year.

Usage:
    python scripts/topiximp_run_funnel.py --period 1   (runs 2021-2023 lookback, 2023 ranking)
    python scripts/topiximp_run_funnel.py --period 2   (runs 2022-2024 lookback, 2024 ranking)
    python scripts/topiximp_run_funnel.py --all        (runs both periods)
"""

import sys
import csv
import math
import argparse
from pathlib import Path
from datetime import datetime
from collections import Counter

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIX_DIR = ROOT / "topix"
TOPIXIMP_DIR = ROOT / "topiximp"
CSV_DIR = ROOT / "data_csv"

MEMBERSHIP_FILE = TOPIX_DIR / "00_topix_membership_yearwise.csv"
STOCK_PRICES_FILE = TOPIX_DIR / "02_daily_prices_wide.csv"
SOURCE_FILES = {
    "ROE": TOPIX_DIR / "03_roe_all_years.csv",
    "ROCE": TOPIX_DIR / "04_roce_all_years.csv",
    "PE": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
    "PB": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
    "PS": TOPIX_DIR / "05_pe_pb_ps_all_years.csv",
}

FACTORS = ["ROE", "ROCE", "PE", "PB", "PS"]
THRESHOLD = 0.11
BETA_THRESHOLD = 0.7
ALPHA_THRESHOLD = 0.0
MIN_OVERLAPPING_DAYS = 30


def parse_date(s):
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            continue
    return None


def safe_float(s):
    if s in (None, ""):
        return None
    try:
        v = float(s)
        if v != v or v in (float("inf"), float("-inf")):
            return None
        return v
    except (TypeError, ValueError):
        return None


def log_returns_from_closes(dated_closes):
    returns = {}
    prev_close = None
    for d, close in dated_closes:
        if prev_close is not None and prev_close > 0 and close > 0:
            returns[d] = math.log(close / prev_close)
        prev_close = close
    return returns


def ols_alpha_beta(x_returns, y_returns):
    n = len(x_returns)
    if n < 2:
        return None, None
    sum_x = sum(x_returns)
    sum_y = sum(y_returns)
    sum_x2 = sum(x * x for x in x_returns)
    sum_xy = sum(x * y for x, y in zip(x_returns, y_returns))
    denom = n * sum_x2 - sum_x * sum_x
    if abs(denom) < 1e-12:
        return None, None
    beta = (n * sum_xy - sum_x * sum_y) / denom
    alpha = (sum_y - beta * sum_x) / n
    return alpha, beta


def percentile_ranks(values):
    """values: list of (code, value). Returns dict code -> percentile rank (0.0 to 1.0)."""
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


def run_funnel(required_years, ranking_year, label=""):
    TOPIXIMP_DIR.mkdir(parents=True, exist_ok=True)
    suffix = f"_{label}" if label else ""
    print(f"\n========================================================")
    print(f"RUNNING VALUE FUNNEL: Lookback {required_years}, Ranking Year {ranking_year} ({label})")
    print(f"========================================================")

    # ----------------------------------------------------
    # FILTER 1: Membership & Data Completeness
    # ----------------------------------------------------
    membership = {}
    member_names = {}
    with open(MEMBERSHIP_FILE, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            code = row["Code"].strip()
            member_names[code] = row.get("CompanyName", "")
            membership[code] = {y: row.get(f"TOPIX_{y}", "").strip() == "Y" for y in required_years}

    loaded_files = {}
    for factor, path in SOURCE_FILES.items():
        if path not in loaded_files:
            with open(path, newline="", encoding="utf-8-sig") as f:
                loaded_files[path] = list(csv.DictReader(f))

    factor_names = {}
    factor_values = {}
    for factor, path in SOURCE_FILES.items():
        for row in loaded_files[path]:
            code = row["Code"].strip()
            factor_names[code] = row.get("CompanyName", "")
            factor_values.setdefault(code, {}).setdefault(factor, {})
            for y in required_years:
                col = f"{factor}_{y}"
                if col in row:
                    factor_values[code][factor][y] = row[col].strip()

    all_codes = sorted(set(membership.keys()) | set(factor_values.keys()))
    total_considered = len(all_codes)

    f1_stage_a_pass = []
    f1_stage_a_reject = []
    for code in all_codes:
        years_in = membership.get(code, {})
        missing_years = [y for y in required_years if not years_in.get(y, False)]
        if not missing_years:
            f1_stage_a_pass.append(code)
        else:
            f1_stage_a_reject.append((code, missing_years))

    f1_stage_b_pass = []
    f1_stage_b_reject = []
    for code in f1_stage_a_pass:
        missing_fields = []
        row_data = {}
        for factor in FACTORS:
            for y in required_years:
                val = factor_values.get(code, {}).get(factor, {}).get(y, "")
                row_data[f"{factor}_{y}"] = val
                if val == "":
                    missing_fields.append(f"{factor}_{y}")
        if not missing_fields:
            f1_stage_b_pass.append((code, row_data))
        else:
            f1_stage_b_reject.append((code, missing_fields))

    print(f"FILTER 1:")
    print(f"  Total Considered: {total_considered:,}")
    print(f"  Stage A Pass (TOPIX member {required_years}): {len(f1_stage_a_pass):,}")
    print(f"  Stage B Pass (Complete Data): {len(f1_stage_b_pass):,}")

    # Save Filter 1 outputs
    f1_pass_path = TOPIXIMP_DIR / f"01_filter1_passing_stocks{suffix}.csv"
    header = ["Code", "CompanyName"] + [f"{f}_{y}" for f in FACTORS for y in required_years]
    with open(f1_pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for code, row_data in f1_stage_b_pass:
            name = factor_names.get(code, member_names.get(code, ""))
            writer.writerow([code, name] + [row_data[f"{f}_{y}"] for f in FACTORS for y in required_years])

    # Also save as default 01_filter1_passing_stocks.csv if period 1
    if label == "2024" or required_years == [2021, 2022, 2023]:
        with open(TOPIXIMP_DIR / "01_filter1_passing_stocks.csv", "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(header)
            for code, row_data in f1_stage_b_pass:
                name = factor_names.get(code, member_names.get(code, ""))
                writer.writerow([code, name] + [row_data[f"{f}_{y}"] for f in FACTORS for y in required_years])

    # ----------------------------------------------------
    # FILTER 2: Profitability Gate (ROE > 11% OR ROCE > 11%)
    # ----------------------------------------------------
    f2_pass = []
    f2_reject = []
    for code, row_data in f1_stage_b_pass:
        name = factor_names.get(code, member_names.get(code, ""))
        failures = []
        for y in required_years:
            roe = safe_float(row_data.get(f"ROE_{y}", ""))
            roce = safe_float(row_data.get(f"ROCE_{y}", ""))
            roe_ok = roe is not None and roe > THRESHOLD
            roce_ok = roce is not None and roce > THRESHOLD
            if not (roe_ok or roce_ok):
                roe_s = f"{roe*100:.2f}%" if roe is not None else "blank"
                roce_s = f"{roce*100:.2f}%" if roce is not None else "blank"
                failures.append(f"{y}: ROE={roe_s}, ROCE={roce_s}")
        if not failures:
            f2_pass.append((code, name, row_data))
        else:
            f2_reject.append((code, name, failures))

    print(f"FILTER 2 (ROE > 11% OR ROCE > 11% every year):")
    print(f"  Pass: {len(f2_pass):,} / {len(f1_stage_b_pass):,}")

    f2_pass_path = TOPIXIMP_DIR / f"02_filter2_passing_stocks{suffix}.csv"
    with open(f2_pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"])
        for code, name, _ in f2_pass:
            writer.writerow([code, name])

    # ----------------------------------------------------
    # FILTER 3: Alpha/Beta OLS Regression against 28 indices
    # ----------------------------------------------------
    f2_codes = {code for code, _, _ in f2_pass}
    stock_series = {code: [] for code in f2_codes}
    with open(STOCK_PRICES_FILE, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            d = parse_date(row.get("Date", ""))
            if d is None:
                continue
            for code in f2_codes:
                close = safe_float(row.get(f"{code}_Close", ""))
                if close is not None:
                    stock_series[code].append((d, close))

    for code in stock_series:
        stock_series[code].sort(key=lambda pair: pair[0])

    stock_year_returns = {code: {} for code in f2_codes}
    for code in f2_codes:
        for y in required_years:
            year_ser = [(d, cl) for d, cl in stock_series[code] if d.year == y]
            stock_year_returns[code][y] = log_returns_from_closes(year_ser)

    index_series = {}
    for path in sorted(CSV_DIR.glob("*_prices.csv")):
        idx_name = path.stem
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            close_col = "Adj Close" if "Adj Close" in (reader.fieldnames or []) else "Close"
            ser = []
            for row in reader:
                d = parse_date(row.get("Date", ""))
                close = safe_float(row.get(close_col, ""))
                if d is not None and close is not None:
                    ser.append((d, close))
            ser.sort(key=lambda pair: pair[0])
            index_series[idx_name] = ser

    index_year_returns = {idx_name: {} for idx_name in index_series}
    for idx_name, ser in index_series.items():
        for y in required_years:
            year_ser = [(d, cl) for d, cl in ser if d.year == y]
            index_year_returns[idx_name][y] = log_returns_from_closes(year_ser)

    f3_pass = []
    f3_reject = []
    for code, name, row_data in f2_pass:
        stock_pass_all = True
        year_failures = []
        for y in required_years:
            s_ret = stock_year_returns[code][y]
            year_pass = False
            for idx_name, idx_ret_dict in index_year_returns.items():
                i_ret = idx_ret_dict.get(y, {})
                common = sorted(set(s_ret.keys()) & set(i_ret.keys()))
                if len(common) < MIN_OVERLAPPING_DAYS:
                    continue
                x_vals = [i_ret[d] for d in common]
                y_vals = [s_ret[d] for d in common]
                alpha, beta = ols_alpha_beta(x_vals, y_vals)
                if alpha is not None and beta is not None and beta > BETA_THRESHOLD and alpha > ALPHA_THRESHOLD:
                    year_pass = True
                    break
            if not year_pass:
                stock_pass_all = False
                year_failures.append(str(y))
        if stock_pass_all:
            f3_pass.append((code, name, row_data))
        else:
            f3_reject.append((code, name, year_failures))

    print(f"FILTER 3 (Beta > 0.7 & Alpha > 0 vs min 1 index every year):")
    print(f"  Pass: {len(f3_pass):,} / {len(f2_pass):,}")

    f3_pass_path = TOPIXIMP_DIR / f"03_filter3_passing_stocks{suffix}.csv"
    with open(f3_pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName"])
        for code, name, _ in f3_pass:
            writer.writerow([code, name])

    # ----------------------------------------------------
    # FILTER 4: Valuation composite percentile rank (ranking_year PE+PB+PS)
    # ----------------------------------------------------
    pe_pb_ps_rows = {row["Code"].strip(): row for row in loaded_files[SOURCE_FILES["PE"]]}
    pe_col, pb_col, ps_col = f"PE_{ranking_year}", f"PB_{ranking_year}", f"PS_{ranking_year}"

    rankable = []
    missing_data = []
    for code, name, _ in f3_pass:
        row = pe_pb_ps_rows.get(code, {})
        pe = safe_float(row.get(pe_col, ""))
        pb = safe_float(row.get(pb_col, ""))
        ps = safe_float(row.get(ps_col, ""))
        if pe is not None and pb is not None and ps is not None:
            rankable.append((code, name, pe, pb, ps))
        else:
            missing_data.append((code, name, f"Missing {ranking_year} PE/PB/PS"))

    pe_ranks = percentile_ranks([(c, pe) for c, n, pe, pb, ps in rankable])
    pb_ranks = percentile_ranks([(c, pb) for c, n, pe, pb, ps in rankable])
    ps_ranks = percentile_ranks([(c, ps) for c, n, pe, pb, ps in rankable])

    composite = []
    for code, name, pe, pb, ps in rankable:
        score = (pe_ranks[code] + pb_ranks[code] + ps_ranks[code]) / 3.0
        composite.append((code, name, pe, pb, ps, score))

    composite.sort(key=lambda item: item[5])
    cutoff = len(composite) // 2
    cheapest_half = composite[:cutoff] if cutoff > 0 else composite[:1]
    expensive_half = composite[len(cheapest_half):]

    print(f"FILTER 4 (Cheapest 50% by composite score for {ranking_year}):")
    print(f"  Rankable: {len(rankable):,}")
    print(f"  Cheapest half (Pass): {len(cheapest_half):,}")

    f4_pass_path = TOPIXIMP_DIR / f"04_filter4_passing_stocks{suffix}.csv"
    with open(f4_pass_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "PE", "PB", "PS", "CompositeScore_LowerIsCheaper", "Rank"])
        for rank, (code, name, pe, pb, ps, score) in enumerate(cheapest_half, start=1):
            writer.writerow([code, name, pe, pb, ps, round(score, 4), rank])

    # Also save as default 04_filter4_passing_stocks.csv if period 1
    if label == "2024" or required_years == [2021, 2022, 2023]:
        with open(TOPIXIMP_DIR / "04_filter4_passing_stocks.csv", "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["Code", "CompanyName", "PE", "PB", "PS", "CompositeScore_LowerIsCheaper", "Rank"])
            for rank, (code, name, pe, pb, ps, score) in enumerate(cheapest_half, start=1):
                writer.writerow([code, name, pe, pb, ps, round(score, 4), rank])

    summary_dict = {
        "label": label,
        "required_years": required_years,
        "ranking_year": ranking_year,
        "total_considered": total_considered,
        "f1_stage_a_pass": len(f1_stage_a_pass),
        "f1_stage_b_pass": len(f1_stage_b_pass),
        "f2_pass": len(f2_pass),
        "f3_pass": len(f3_pass),
        "f4_rankable": len(rankable),
        "f4_pass": len(cheapest_half),
        "passing_stocks": [(code, name) for code, name, _, _, _, _ in cheapest_half],
    }

    summary_path = TOPIXIMP_DIR / f"04_filter4_SUMMARY{suffix}.txt"
    with open(summary_path, "w", encoding="utf-8") as f:
        f.write(f"FILTER FUNNEL SUMMARY: Lookback {required_years}, Ranking Year {ranking_year}\n")
        f.write("=" * 65 + "\n")
        f.write(f"Total stocks considered: {total_considered:,}\n")
        f.write(f"Filter 1 Stage A Pass (TOPIX member): {len(f1_stage_a_pass):,}\n")
        f.write(f"Filter 1 Stage B Pass (Complete Data): {len(f1_stage_b_pass):,}\n")
        f.write(f"Filter 2 Pass (ROE>11% or ROCE>11% every year): {len(f2_pass):,}\n")
        f.write(f"Filter 3 Pass (Beta>0.7 & Alpha>0 every year): {len(f3_pass):,}\n")
        f.write(f"Filter 4 Rankable: {len(rankable):,}\n")
        f.write(f"Filter 4 Pass (Cheapest 50%): {len(cheapest_half):,}\n")

    return summary_dict


def main():
    parser = argparse.ArgumentParser(description="Run TOPIX Value Filter Funnel.")
    parser.add_argument("--period", choices=["1", "2"], help="Run Period 1 (2021-2023) or Period 2 (2022-2024)")
    parser.add_argument("--all", action="store_true", help="Run both Period 1 and Period 2")
    args = parser.parse_args()

    if args.period == "1":
        run_funnel([2021, 2022, 2023], 2023, label="2024")
    elif args.period == "2":
        run_funnel([2022, 2023, 2024], 2024, label="2025")
    else:
        res1 = run_funnel([2021, 2022, 2023], 2023, label="2024")
        res2 = run_funnel([2022, 2023, 2024], 2024, label="2025")


if __name__ == "__main__":
    main()
