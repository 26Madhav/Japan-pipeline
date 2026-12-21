# Momentum experiments: trying to reduce drawdown

Goal: cut the max drawdown of the paper strategies (12-1 and Pandhe B=60, from `../momentum_papers/`) without losing return.

Script: `../scripts/momentum_experiments.py` (run from the repo root, ~2.5 min). It reuses the engine in `momentum_papers_backtest.py`, so universe, keep rules, costs, next-day execution and delisting handling are all identical to the paper runs.

## What was tested

| # | Test | What changed |
|---|------|--------------|
| A | **Weekly rebalancing** | Decide on the last trading day of each week (instead of each month), trade next day's close. Keep rule (rank ≤ 50 / ≤ 60) and equal weights reset every week. |
| B1 | **Rank-weighted** | Holdings sorted by current rank; weight ∝ (31 − position). Best stock 6.5%, worst 0.2% (instead of 3.3% each). |
| B2 | **Score-weighted** | Weight ∝ the stock's own score (12-1 return, or return/vol for Pandhe); negative scores get 0. |
| A+B | Weekly + rank, weekly + score | Both changes together. |

**One definition change, needed for a fair test.** The paper score uses calendar month-ends, which don't exist mid-month. So every run here (monthly and weekly) uses a trading-day version: close 21 trading days ago ÷ close 252 trading days ago − 1, and for Pandhe the same window's annualised vol. Every test is compared against the **monthly / equal run with this same score**, not against the paper number.

Heads-up: for 12-1 this small definition change alone moves CAGR from 27.9% (month-end) to 20.4% (day-offset), with the same drawdown. Returns in this 4.4-year sample are very sensitive to small details, so don't over-read CAGR differences of a few points.

## Results (1 Feb 2022 – 30 Jun 2026, after costs)

| Run | CAGR | Sharpe | Max DD | Calmar | Worst month | Turnover/yr | Costs/yr | Max weight |
|---|---|---|---|---|---|---|---|---|
| 12-1, paper score (reference) | 27.9% | 1.00 | -37.7% | 0.74 | -21.7% | 314% | 0.7% | 3.3% |
| **12-1, monthly, equal (baseline)** | 20.4% | 0.79 | **-37.5%** | 0.54 | -22.0% | 310% | 0.6% | 3.3% |
| 12-1, monthly, rank | 24.8% | 0.86 | -40.4% | 0.61 | -23.5% | 391% | 0.8% | 6.5% |
| 12-1, monthly, score | 25.4% | 0.87 | -41.2% | 0.62 | -21.9% | 337% | 0.7% | 19.4% |
| 12-1, weekly, equal | 24.3% | 0.89 | -37.4% | 0.65 | -22.6% | 467% | 1.0% | 3.3% |
| 12-1, weekly, rank | 25.4% | 0.87 | -40.9% | 0.62 | -23.3% | 768% | 1.6% | 6.5% |
| 12-1, weekly, score | 30.1% | 0.98 | -40.3% | 0.75 | -22.5% | 573% | 1.2% | 22.4% |
| Pandhe, paper score (reference) | 22.2% | 0.91 | -32.6% | 0.68 | -20.3% | 342% | 1.5% | 3.3% |
| **Pandhe, monthly, equal (baseline)** | 22.5% | 0.92 | **-31.6%** | 0.71 | -19.1% | 336% | 1.5% | 3.3% |
| Pandhe, monthly, rank | 25.2% | 0.96 | -32.3% | 0.78 | -20.2% | 466% | 2.0% | 6.5% |
| Pandhe, monthly, score | 24.6% | 0.96 | -31.8% | 0.77 | -19.4% | 364% | 1.6% | 9.2% |
| Pandhe, weekly, equal | 24.7% | 1.00 | -31.5% | 0.78 | -19.8% | 485% | 2.1% | 3.3% |
| Pandhe, weekly, rank | 23.1% | 0.90 | -32.8% | 0.70 | -21.8% | 905% | 3.9% | 6.5% |
| Pandhe, weekly, score | 25.9% | 1.00 | -30.9% | 0.84 | -20.4% | 581% | 2.5% | 14.9% |
| TOPIX ETF 1306 | 18.9% | 1.02 | -23.4% | 0.81 | -10.1% | – | – | – |

Calmar = CAGR ÷ |max drawdown| (higher is better). Turnover is one-way, summed per year.

![Drawdowns](drawdowns.png)

## Verdicts (vs the same strategy's monthly / equal baseline)

"Worked" = max drawdown at least 1 percentage point shallower without Sharpe falling by more than 0.05.

| Test | 12-1: MaxDD change | 12-1 verdict | Pandhe: MaxDD change | Pandhe verdict |
|---|---|---|---|---|
| Weekly rebalancing | +0.2 pp | **No** (no DD change; higher return but 1.5x turnover) | +0.1 pp | **No** (same; Sharpe +0.08) |
| Rank-weighted | −2.9 pp | **No** (deeper DD) | −0.7 pp | **No** |
| Score-weighted | −3.6 pp | **No** (deeper DD; one stock up to 19%) | −0.2 pp | **No** |
| Weekly + rank | −3.4 pp | **No** | −1.2 pp | **No** (costs 3.9%/yr) |
| Weekly + score | −2.8 pp | **No** (best CAGR, but deeper DD and 22% in one stock) | +0.7 pp | **No** (tiny, < 1 pp) |

**Bottom line: none of these reduced drawdown.** Weekly rebalancing leaves it unchanged. Rank and score weighting make it slightly worse, because they put more money in the most extreme winners, which are exactly the stocks that fall hardest in a reversal.

## Why nothing moved the drawdown

- In every run, the max drawdown is the same event: peak in March 2024, trough on **5 Aug 2024** (the Japan market crash: the TOPIX ETF fell 10.8% that day and ~19% over three sessions), recovered around mid-2025.
- Momentum was already bleeding from March 2024 before the crash; then the crash hit the high-beta winners hardest.
- These tests only change **how often** you trade or **how much** you put in each of the same ~30 momentum stocks. That doesn't change the portfolio's exposure to a market-wide crash: beta stays ~1.4–1.8 (monthly regression). A one-day crash also can't be dodged by rebalancing faster: weekly rebalancing reacts after the fact.
- To actually cut drawdown, the change has to cut **market or crash exposure**, not reshuffle within the same names. Untested ideas: volatility targeting (scale exposure down when recent strategy vol is high), inverse-volatility weights, a market-trend filter (e.g. hold cash or reduce exposure when TOPIX is below its 200-day average), or hedging part of the beta with TOPIX futures.

## Caveats

- Only 4.4 years and one big drawdown event, so a "better max drawdown" mostly means "did slightly better on 5 Aug 2024". Treat all differences here as noise-level unless they're large.
- Weekly runs use the same per-trade costs as monthly (0.10% per side for 12-1, 0.2117% per side for Pandhe); weekly turnover is 1.5–2.5x higher, so costs matter more.
- All the data caveats from `../momentum_papers/README.md` apply (price-only returns, yearly TOPIX membership, no liquidity filter, no market-cap universe).

## Files

- `momentum_experiments_report.xlsx`: Summary, Verdicts, NAV and drawdown (daily), monthly returns, holdings for every run (`R00`–`R13`, see "Sheet index")
- `experiments_summary.csv`, `experiments_verdicts.csv`, `experiments_nav_daily.csv`: the same results as CSV
- `drawdowns.png`: the drawdown chart above
