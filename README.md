# Japan Value Strategy Pipeline & Backtest Framework

A quantitative investment strategy framework for the Japanese equity market (TOPIX universe). It features a 4-step Value Filter Funnel, comprehensive raw data verification, stock-split adjustment engine, and portfolio backtesters comparing selected portfolios against equal-weighted TOPIX benchmark indexes.

---

## Strategy Overview & Funnel Architecture

The pipeline processes daily market price data, financial statements, and index membership across ~2,313 TOPIX constituent stocks through a 4-stage quality and valuation funnel:

1. **Filter 1 — Universe & Data Completeness**:
   Ensures continuous TOPIX index membership and price/fundamental data availability across 3-year lookback windows.
2. **Filter 2 — Financial Quality (ROE / ROCE)**:
   Filters for high capital efficiency. Requires $\text{ROE} > 11\%$ OR $\text{ROCE} > 11\%$ for every single year in the lookback period.
3. **Filter 3 — Alpha / Beta Market Sensitivity**:
   Runs OLS regressions against TOPIX benchmark returns. Requires $\beta \le 0.70$ and positive market alpha ($\alpha \ge 0.0$).
4. **Filter 4 — Valuation & Margin of Safety**:
   Excludes stocks trading at expensive valuation metrics ($\text{PE}$, $\text{PB}$, $\text{PS}$ upper bounds) to select a final high-conviction value portfolio.

---

## Key Performance Results (2024 – 2026 Backtest Window)

| Portfolio / Benchmark | Initial Capital | Final Value | Total Return | Alpha vs TOPIX | Annualized Volatility | Max Drawdown |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Japan Value Strategy Portfolio** | **Rs 100,000.00** | **Rs 138,863.44** | **+38.86%** | **+4.47%** | **18.87%** | **-19.46%** |
| Equal-Weighted TOPIX Universe | Rs 100,000.00 | Rs 134,389.16 | +34.39% | Baseline | 18.04% | -18.95% |

---

## Data Verification & Bug Resolution

Following initial backtest results showing implausible figures (e.g. 684% annualized volatility), a full workspace audit identified and resolved three core issues:

1. **Unadjusted Stock Splits**:
   Raw daily price files contain unadjusted nominal close prices. When stocks underwent 2:1 to 7:1 splits (e.g., Ajinomoto 2802, NEC 6701, KDDI 9433, IHI 7013, Nitori 9843), fixed-share backtests registered fake -50% to -85% position crashes. Dynamic split-detection multipliers (`shares *= k` on split dates) were added to the backtest engines.
2. **Metric Normalization**:
   ROE/ROCE values exported in mixed fraction vs percentage scale (e.g., `-2.9771` for -297.71%) were normalized prior to applying quality thresholds.
3. **TOPIX 1306 Benchmark Correction**:
   Adjusted Close prices on March 30–31, 2026 in `data_csv/topix_etf_1306_prices.csv` were aligned with dividend adjustment ratios (`0.981149`).

---

## Directory Structure

```
japan_pipeline/
├── scripts/                      # Core pipeline logic and backtest runners
│   ├── topiximp_run_funnel.py    # Modular 4-step filter funnel runner
│   ├── topiximp_filter2.py       # ROE / ROCE quality filter with metric normalization
│   ├── topiximp_backtest_value_vs_topix.py    # Split-adjusted value portfolio backtester
│   └── topiximp_compounded_backtest.py        # Compounded multi-period portfolio simulator
├── topix/                        # Universe, wide price series, and fundamental datasets
│   ├── 00_topix_membership_yearwise.csv
│   ├── 01_topix_universe.csv
│   ├── 02_daily_prices_wide.csv
│   ├── 03_roe_all_years.csv
│   ├── 04_roce_all_years.csv
│   └── 05_pe_pb_ps_all_years.csv
├── topiximp/                     # Filter outputs, summaries, and generated Excel reports
│   ├── 01_filter1_passing_stocks.csv
│   ├── 02_filter2_passing_stocks.csv
│   ├── 03_filter3_passing_stocks.csv
│   ├── 04_filter4_passing_stocks.csv
│   ├── backtest_value_vs_topix_report.xlsx
│   └── backtest_value_vs_topix_compounded_report.xlsx
├── data_csv/                     # Benchmark and sector index price files (e.g. TOPIX 1306 ETF)
└── market_segments/              # TSE market segment classifications and historical changes
```

---

## Usage Guide

### 1. Run the Value Filter Funnel
```bash
# Run Filter Funnel for default lookback periods (2021-2023 & 2022-2024)
python scripts/topiximp_run_funnel.py --all
```

### 2. Execute Strategy Backtests
```bash
# Run split-adjusted equal-weight Value Portfolio vs TOPIX Universe backtest
python scripts/topiximp_backtest_value_vs_topix.py

# Run multi-period compounded simulation backtest
python scripts/topiximp_compounded_backtest.py
```
