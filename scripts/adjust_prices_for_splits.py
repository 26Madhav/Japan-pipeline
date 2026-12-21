import pandas as pd
import numpy as np
import os

BASE_DIR = r"d:\Downloads\japan_pipeline"
PRICES_FILE = os.path.join(BASE_DIR, "topix", "02_daily_prices_wide.csv")
ADJ_PRICES_FILE = os.path.join(BASE_DIR, "topix", "02_daily_prices_adjusted.csv")

print("Loading prices...")
prices = pd.read_csv(PRICES_FILE, parse_dates=["Date"]).set_index("Date")

# Common forward split ratios (new shares / old shares) -> ratio of price drop
split_ratios = {
    round(1/2, 4): 2,
    round(1/3, 4): 3,
    round(1/4, 4): 4,
    round(1/5, 4): 5,
    round(1/10, 4): 10,
    round(2/3, 4): 1.5,
    round(2/5, 4): 2.5,
    round(3/5, 4): 1.6667,
    round(3/4, 4): 1.3333
}

# Reverse splits (price jumps drastically)
reverse_split_ratios = {
    2.0: 0.5,
    3.0: 0.3333,
    4.0: 0.25,
    5.0: 0.2,
    10.0: 0.1
}

split_count = 0
reverse_split_count = 0
missed_split_count = 0

prices_adj = prices.copy()

for col in prices_adj.columns:
    if not col.endswith("_Close"):
        continue
        
    s = prices_adj[col].dropna()
    if len(s) < 2: continue
    
    ratio = s / s.shift(1)
    ratio = ratio.dropna()
    
    # Drops > 30%
    drops = ratio[ratio < 0.70]
    for date, val in drops.items():
        closest_factor = None
        min_diff = 1.0
        
        for k, factor in split_ratios.items():
            diff = abs(val - k)
            if diff < 0.15:  # Widened tolerance to catch noisy splits
                if diff < min_diff:
                    min_diff = diff
                    closest_factor = factor
                
        if closest_factor is not None:
            mask = prices_adj.index < date
            prices_adj.loc[mask, col] = prices_adj.loc[mask, col] / closest_factor
            split_count += 1
        else:
            # If no standard split matches, it's still a massive >30% drop (impossible by daily limit).
            # We assume it's a bizarre fractional split and adjust by the literal ratio.
            mask = prices_adj.index < date
            prices_adj.loc[mask, col] = prices_adj.loc[mask, col] * val
            missed_split_count += 1
            print(f"Fallback Forward Split adjustment for {col} on {date.date()}: ratio {val:.4f}")

    # Spikes > 50% (Reverse splits)
    spikes = ratio[ratio > 1.50]
    for date, val in spikes.items():
        closest_factor = None
        min_diff = 1.0
        
        for k, factor in reverse_split_ratios.items():
            # If val is 10.5 and k is 10.0, diff is 0.5 (which is 5% error on 10.0)
            # Use relative diff
            rel_diff = abs(val - k) / k
            if rel_diff < 0.20: # 20% relative tolerance for massive spikes
                if rel_diff < min_diff:
                    min_diff = rel_diff
                    closest_factor = factor
                    
        if closest_factor is not None:
            mask = prices_adj.index < date
            prices_adj.loc[mask, col] = prices_adj.loc[mask, col] / closest_factor
            reverse_split_count += 1
        else:
            # Fallback for bizarre reverse split
            mask = prices_adj.index < date
            prices_adj.loc[mask, col] = prices_adj.loc[mask, col] * val
            missed_split_count += 1
            print(f"Fallback Reverse Split adjustment for {col} on {date.date()}: ratio {val:.4f}")

print(f"\nSuccessfully adjusted {split_count} standard forward splits.")
print(f"Successfully adjusted {reverse_split_count} standard reverse splits.")
print(f"Successfully adjusted {missed_split_count} fallback non-standard splits.")
print("Writing adjusted prices to disk...")
prices_adj.reset_index().to_csv(ADJ_PRICES_FILE, index=False)
print("Done!")
