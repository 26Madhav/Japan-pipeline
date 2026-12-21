"""
Generate composition audit report for Period 1 vs Period 2 stock selection.

Outputs:
    topiximp/composition_change_audit.txt
    topiximp/composition_change_audit.csv
"""

import csv
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
TOPIXIMP_DIR = ROOT / "topiximp"


def load_f4_stocks(filename):
    path = TOPIXIMP_DIR / filename
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def generate_audit():
    stocks_2024 = load_f4_stocks("04_filter4_passing_stocks_2024.csv")
    if not stocks_2024:
        stocks_2024 = load_f4_stocks("04_filter4_passing_stocks.csv")
    stocks_2025 = load_f4_stocks("04_filter4_passing_stocks_2025.csv")

    dict_2024 = {r["Code"].strip(): r.get("CompanyName", "") for r in stocks_2024}
    dict_2025 = {r["Code"].strip(): r.get("CompanyName", "") for r in stocks_2025}

    codes_2024 = set(dict_2024.keys())
    codes_2025 = set(dict_2025.keys())

    retained = sorted(codes_2024 & codes_2025)
    removed = sorted(codes_2024 - codes_2025)
    added = sorted(codes_2025 - codes_2024)

    # 1. Write Text Audit
    txt_path = TOPIXIMP_DIR / "composition_change_audit.txt"
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("VALUE FILTER PORTFOLIO - TWO-PERIOD COMPOSITION AUDIT\n")
        f.write("=" * 65 + "\n\n")
        f.write(f"Period 1 Portfolio (Entry: 1 April 2024, Lookback: 2021-2023): {len(codes_2024)} stocks\n")
        f.write(f"Period 2 Portfolio (Entry: 1 April 2025, Lookback: 2022-2024): {len(codes_2025)} stocks\n\n")
        f.write(f"Composition Change Summary:\n")
        f.write(f"  - Retained in both periods: {len(retained)} stocks ({len(retained)/len(codes_2024)*100:.1f}% of Period 1)\n")
        f.write(f"  - Dropped after Period 1:  {len(removed)} stocks\n")
        f.write(f"  - Newly Added in Period 2: {len(added)} stocks\n\n")

        f.write("RETAINED STOCKS (Passed Filter 4 in both 2024 and 2025):\n")
        f.write("-" * 50 + "\n")
        for code in retained:
            f.write(f"  {code} : {dict_2025[code]}\n")

        f.write("\nDROPPED STOCKS (Passed 2024, failed/excluded in 2025):\n")
        f.write("-" * 50 + "\n")
        for code in removed:
            f.write(f"  {code} : {dict_2024[code]}\n")

        f.write("\nNEWLY ADDED STOCKS (Passed 2025, not in 2024 portfolio):\n")
        f.write("-" * 50 + "\n")
        for code in added:
            f.write(f"  {code} : {dict_2025[code]}\n")

    # 2. Write CSV Audit
    csv_path = TOPIXIMP_DIR / "composition_change_audit.csv"
    all_codes = sorted(codes_2024 | codes_2025)
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Code", "CompanyName", "In_Period1_2024", "In_Period2_2025", "Status"])
        for code in all_codes:
            name = dict_2025.get(code, dict_2024.get(code, ""))
            in_p1 = "Y" if code in codes_2024 else "N"
            in_p2 = "Y" if code in codes_2025 else "N"
            if in_p1 == "Y" and in_p2 == "Y":
                status = "Retained"
            elif in_p1 == "Y":
                status = "Dropped"
            else:
                status = "Added"
            writer.writerow([code, name, in_p1, in_p2, status])

    print(f"Composition change audit written to:")
    print(f"  - {txt_path}")
    print(f"  - {csv_path}")


if __name__ == "__main__":
    generate_audit()
