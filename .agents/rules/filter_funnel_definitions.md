# Filter Funnel Definitions
This file defines the canonical, established filter funnel logic for the Japan-pipeline project. Do NOT use TOPIX membership as Filter 1.

## Definitions (Chained Funnel)

1. **Filter 1 Pass (Completeness):** 
   * Simply closing-price availability: at least 95% of trading days across the 3-year window have a valid closing price.
   * AND the stock is tradeable (has a valid price) on the specific entry/exit date this window feeds into. 
   * *Note: NOT TOPIX membership, NOT ROE/ROCE/PE/PB/PS completeness — those are no longer part of Filter 1.*
2. **Filter 1 Rejected:** Everything else in the universe (insufficient price coverage, or missing on the entry/exit date). Every universe stock is Pass or Rejected — no third excluded category.

3. **Filter 2 Pass (Quality):** 
   * Sourced from the **Filter 1 Pass** pool.
   * ROE > 11% OR ROCE > 11% for EVERY required year.
4. **Filter 2 Rejected:** Passed Filter 1, but rejected specifically by Filter 2 (Filter 1 Pass MINUS Filter 2 Pass).

5. **Filter 3 Pass (Alpha/Beta Momentum):** 
   * Sourced from the **Filter 2 Pass** pool.
   * YEARLY (not pooled) regressions: Beta > 0.7 AND Alpha > 0 vs >= 1 of the 28 tracked indices.
   * EVERY required year must pass.
6. **Filter 3 Rejected:** Passed Filter 2, but rejected specifically by Filter 3 (Filter 2 Pass MINUS Filter 3 Pass).

7. **Filter 4 Pass (Value):** 
   * Sourced from the **Filter 3 Pass** pool.
   * Cheapest 50% by composite percentile rank of PE + PB + PS, using the most recent year's data.
8. **Filter 4 Rejected:** Passed Filter 3, but is in the more expensive half on the Filter 4 composite ranking (Filter 3 Pass MINUS Filter 4 Pass).

## Reporting Structure
When generating PPT-ready Excel summaries, standard 4-way comparison sheets should typically follow this structure:
- `TOPIX | TOPIX EW | Filter Pass | Filter Rejected`
- Cumulative (Full Period) results first, followed by Periodic results.
- Always include "No. of Stocks".
- When styling Excel outputs, use the established dark mode (TradingView-style) theme where Best = Dark Green background and Worst = Dark Red background.
