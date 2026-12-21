# Momentum strategies from the papers: Japan backtest

Implements 12-1 momentum, Pandhe (vol-adjusted, hysteresis, sector caps) and Bro (liquidity-improving momentum + LIQIM) from `momentum_strategies_methods.pdf` on the TOPIX data in this repo.

Run from the repo root: `python scripts/momentum_papers_backtest.py` (about 2 min). Outputs go to `momentum_papers/`.

## Files
- `../scripts/momentum_papers_backtest.py`: the backtest
- `momentum_papers_report.xlsx`: summary, daily NAV, monthly returns, every rebalance and holding, assumptions
- `summary.csv`, `nav_daily.csv`: same results as CSV
- `momentum_papers_report_SYNTHETIC_TEST.xlsx`: code test only, run with RANDOM volume/market-cap data to prove the Bro and liquidity-filter paths work. Results are meaningless.

## Results (1 Feb 2022 – 30 Jun 2026, after costs)

| Strategy                         | CAGR   | Ann. volatility   |   Sharpe (rf=0) | Max drawdown   | Avg monthly one-way turnover   |
|:---------------------------------|:-------|:------------------|----------------:|:---------------|:-------------------------------|
| 12-1 momentum (top 30, keep<=50) | 27.9%  | 30.1%             |            1    | -37.7%         | 26.6%                          |
| Pandhe B=60 (base)               | 22.2%  | 26.6%             |            0.91 | -32.6%         | 29.0%                          |
| Pandhe B=30 (no buffer)          | 24.9%  | 26.3%             |            1    | -27.1%         | 43.8%                          |
| Pandhe B=60 cap 2/sector         | 25.7%  | 22.9%             |            1.15 | -29.4%         | 34.4%                          |
| Pandhe B=60 cap 3/sector         | 26.1%  | 24.9%             |            1.09 | -33.1%         | 31.4%                          |
| Pandhe B=60 cap 4/sector         | 22.9%  | 25.8%             |            0.95 | -33.4%         | 29.6%                          |
| Pandhe B=60 cap 5/sector         | 22.4%  | 26.5%             |            0.92 | -34.6%         | 29.3%                          |
| TOPIX ETF 1306 (price)           | 18.9%  | 19.5%             |            1.02 | -23.4%         | nan                            |

## Status
- 12-1 and Pandhe: run, with the deviations below.
- Bro + LIQIM: coded but NOT run. The repo has no traded-value data. Add `momentum_inputs/turnover_value_wide.csv` and `momentum_inputs/market_cap_wide.csv` (Date x 4-char code, yen) from J-Quants and re-run; this also switches on the 12-1 top-500 universe and the 10% liquidity filter.

## Assumptions and deviations from the PDF

- **[All] Prices:** Used topix/02_daily_prices_adjusted.csv closes. They are adjusted for splits only (repo's own heuristic split detector), NOT for dividends, so all returns are price returns. The detector also rescaled every daily fall >30%, so a genuine crash of that size would have been removed.
- **[All] Open prices:** Opens in the 'adjusted' file are not split-adjusted; only closes are used.
- **[All] Point-in-time universe:** TOPIX membership is only available as one Y/N flag per calendar year, so a stock's flag for the decision year is used for all 12 decisions that year. A stock added/removed mid-year can be in/out a few months early.
- **[All] Delistings:** Delisted stocks stay in until their last close. If a held stock stops trading mid-month, it is sold at its last close and the money sits in cash (0% return) until the next rebalance. Suspended days use the last close.
- **[All] Decision / trade timing:** Decision = last trading day of each month at the close; trade at the close of the next trading day (as the PDF says). A stock must have a close on both days to be bought.
- **[All] Missing-month rule:** 'A stock missing a month of prices gets no score': a stock needs at least one close in each of the 12 months t-12 ... t-1; the score uses the last close of month t-1 and of month t-12.
- **[All] Sample period:** Prices start Jan 2021, so the first 12-1 score is at end-Jan 2022; first trade 1 Feb 2022, last day 30 Jun 2026 (~4.4 years, 53 rebalances). That is short for a momentum test; treat Sharpe/alpha as rough.
- **[All] Benchmarks:** TOPIX ETF 1306 unadjusted Close (price return, consistent with the strategies). Sharpe uses a 0% risk-free rate (JGB yields were ~0).
- **[All] Costs:** Costs are charged on traded value (buys + sells) at each rebalance, including the first purchase and the monthly reset to equal weight.
- **[All] Ties:** Equal scores are ranked by stock code (lower code first).
- **[12-1] Rules applied as stated:** Rank on 12-1, hold 30 equal-weighted, keep a holding while ranked <= 50, fill free places with best-ranked names not held, first month buy the top 30, 0.10% per buy and per sell.
- **[12-1] Universe:** PDF: 500 largest stocks by market value (as of the day before). No market-cap data in the repo, so the universe is every stock flagged as a TOPIX member for the decision year (~1,600-2,200 names instead of 500). Supply momentum_inputs/market_cap_wide.csv to follow the PDF.
- **[12-1] Liquidity filter:** PDF: drop the 10% least-traded (lowest median daily traded value, last 3 months). No traded-value data in the repo (prices are Open/Close only), so this filter is SKIPPED.
- **[Pandhe] Volatility window:** Vol = std of daily returns from month-end t-12 to month-end t-1 (same 11 months as the 12-1 return) x sqrt(252). A stock needs prices on at least 80% of those days (threshold is mine; the PDF doesn't give one).
- **[Pandhe] Costs:** 0.4234% per round trip charged as 0.2117% on each buy and each sell.
- **[Pandhe] Negative scores:** Score = return / vol is used as is, so in a month where few stocks went up, a negative score can still rank in the top 30 (the PDF doesn't say to exclude them).
- **[Pandhe] Universe:** PDF: Nifty 500 members on the date. Japan has no Nifty 500; used every stock flagged as a TOPIX member for the decision year. A TOPIX 500 universe (ScaleCategory Core30+Large70+Mid400 in J-Quants listed_info) would be the closer match but that file only exists for Nikkei 225 stocks in the repo.
- **[Pandhe] Sector caps:** Sector variants use TSE Sector17 (17 sectors; closest to the broad NSE sectors). Japan also has Sector33; switch with sector_col. A held stock is kept while ranked <= 60; new names come from the top 30 and, if sector caps leave places empty, from further down the ranking ('take the next one').
- **[Bro] NOT RUN:** Bro needs daily traded value for Amihud illiquidity. The repo only has Open/Close prices, so Bro and the LIQIM factor are not run. Code is in place: add momentum_inputs/turnover_value_wide.csv (and market_cap_wide.csv for value weights) and re-run.

## Checks done
- 12-1 scores match a hand calculation exactly; monthly returns match an independent recomputation (diff < 1e-15).
- Always 30 holdings; keep rules (rank <= 50 / 60, new Pandhe names from top 30) never broken; sector caps never exceeded.
- Biggest stock-months (Unitika 3103, GMO Internet 4784, Kioxia 285A) checked against raw prices: real moves, not split errors.