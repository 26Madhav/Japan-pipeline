"""
Fetches Japan index prices from Yahoo Finance, free, no API key needed -
your J-Quants plan doesn't include Indices Data access, so this is the
fallback source.

ALL TICKERS BELOW WERE VERIFIED against NEXT FUNDS' own official ETF
lineup page (nextfunds.jp/en/lineup/) or direct Yahoo Finance listings
before being included - none are guessed.

    DIRECT INDEX TICKERS (the real index value itself):
        ^N225   Nikkei 225

    ETF PROXIES, confirmed via NEXT FUNDS' official lineup:
        1306.T  NF TOPIX ETF                          -> TOPIX
        1311.T  NF TOPIX Core30 ETF                    -> TOPIX Core30
        1319.T  NF Nikkei 300 ETF                      -> Nikkei 300
        1321.T  NF Nikkei 225 ETF                      -> Nikkei 225 (2nd source/cross-check)
        1343.T  NF TSE REIT ETF                        -> TSE REIT Index
        1476.T  iShares Core Japan REIT ETF            -> TSE REIT Index (2nd source/cross-check)
        1591.T  NF JPX-Nikkei 400 ETF                  -> JPX-Nikkei 400 (Nomura's own, the primary one)
        1592.T  Listed Index Fund JPX-Nikkei 400       -> JPX-Nikkei 400 (2nd source/cross-check, different provider)
        1615.T  NF TOPIX Banks ETF                     -> TOPIX Banks Index (NOTE: distinct from the TOPIX-17 Banks sector below)
        159A.T  NF JPX Prime 150 ETF                   -> JPX Prime 150 (launched Mar 2024 - NOT enough history for 2021-2023)

    ALL 17 TOPIX-17 SECTOR ETFs (the complete series, confirmed from the
    same official NEXT FUNDS lineup - this fully replaces the earlier
    "only 1 of 17 sectors covered" gap):
        1617.T  Foods                    1626.T  IT & Services, Others
        1618.T  Energy Resources         1627.T  Electric Power & Gas
        1619.T  Construction & Materials 1628.T  Transportation & Logistics
        1620.T  Raw Materials & Chemicals 1629.T  Commercial & Wholesale Trade
        1621.T  Pharmaceutical           1630.T  Retail Trade
        1622.T  Automobiles & Transportation Equipment  1631.T  Banks
        1623.T  Steel & Nonferrous Metals 1632.T  Financials (ex Banks)
        1624.T  Machinery                1633.T  Real Estate
        1625.T  Electric Appliances & Precision Instruments

STILL NOT COVERED - no reliable free ticker found even after this deeper
search, rather than guess wrong:
    TOPIX Large70, TOPIX Mid400, TOPIX Small, TOPIX 500, TOPIX 1000,
    TSE Growth Market 250, Nikkei 500. NEXT FUNDS does not appear to
    offer standalone ETFs for these specific size-based sub-indices.
    If you need these specifically, the J-Quants Indices API (plan
    upgrade) remains the reliable path.

^TOPX (direct TOPIX index) failed on the last run - Yahoo's US site
doesn't seem to carry that exact symbol. Not re-added here since 1306.T
already gives a reliable TOPIX proxy with full history.

Requires: pip install yfinance

Output: ONE file per ticker, full 2021-2026 range, in data_csv/.

Usage:
    python fetch_yahoo_indices.py
"""

from pathlib import Path
import yfinance as yf

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT = SCRIPT_DIR.parent
CSV_DIR = ROOT / "data_csv"

START_DATE = "2021-01-01"
END_DATE = "2026-12-31"

# ticker -> (display name, output filename, is_direct_index)
INDICES = {
    "^N225": ("Nikkei 225 (direct index)", "nikkei225_prices.csv", True),

    "1306.T": ("NF TOPIX ETF -> TOPIX", "topix_etf_1306_prices.csv", False),
    "1311.T": ("NF TOPIX Core30 ETF -> TOPIX Core30", "topix_core30_etf_1311_prices.csv", False),
    "1319.T": ("NF Nikkei 300 ETF -> Nikkei 300", "nikkei300_etf_1319_prices.csv", False),
    "1321.T": ("NF Nikkei 225 ETF -> Nikkei 225 (cross-check)", "nikkei225_etf_1321_prices.csv", False),
    "1343.T": ("NF TSE REIT ETF -> TSE REIT Index", "tse_reit_etf_1343_prices.csv", False),
    "1476.T": ("iShares Core Japan REIT ETF -> TSE REIT Index (cross-check)", "japan_reit_etf_1476_prices.csv", False),
    "1591.T": ("NF JPX-Nikkei 400 ETF -> JPX-Nikkei 400 (primary)", "jpx_nikkei400_etf_1591_prices.csv", False),
    "1592.T": ("Listed Index Fund JPX-Nikkei 400 -> JPX-Nikkei 400 (cross-check)", "jpx_nikkei400_etf_1592_prices.csv", False),
    "1615.T": ("NF TOPIX Banks ETF -> TOPIX Banks Index", "topix_banks_index_etf_1615_prices.csv", False),
    "159A.T": ("NF JPX Prime 150 ETF -> JPX Prime 150 (short history, launched 2024)", "jpx_prime150_etf_159A_prices.csv", False),

    # Full TOPIX-17 sector series
    "1617.T": ("NF TOPIX-17 FOODS ETF", "topix17_foods_1617_prices.csv", False),
    "1618.T": ("NF TOPIX-17 ENERGY RESOURCES ETF", "topix17_energy_resources_1618_prices.csv", False),
    "1619.T": ("NF TOPIX-17 CONSTRUCTION & MATERIALS ETF", "topix17_construction_materials_1619_prices.csv", False),
    "1620.T": ("NF TOPIX-17 RAW MATERIALS & CHEMICALS ETF", "topix17_raw_materials_chemicals_1620_prices.csv", False),
    "1621.T": ("NF TOPIX-17 PHARMACEUTICAL ETF", "topix17_pharmaceutical_1621_prices.csv", False),
    "1622.T": ("NF TOPIX-17 AUTOMOBILES & TRANSPORTATION EQUIPMENT ETF", "topix17_automobiles_transport_equip_1622_prices.csv", False),
    "1623.T": ("NF TOPIX-17 STEEL & NONFERROUS METALS ETF", "topix17_steel_nonferrous_metals_1623_prices.csv", False),
    "1624.T": ("NF TOPIX-17 MACHINERY ETF", "topix17_machinery_1624_prices.csv", False),
    "1625.T": ("NF TOPIX-17 ELECTRIC APPLIANCES & PRECISION INSTRUMENTS ETF", "topix17_electric_appliances_precision_1625_prices.csv", False),
    "1626.T": ("NF TOPIX-17 IT & SERVICES, OTHERS ETF", "topix17_it_services_others_1626_prices.csv", False),
    "1627.T": ("NF TOPIX-17 ELECTRIC POWER & GAS ETF", "topix17_electric_power_gas_1627_prices.csv", False),
    "1628.T": ("NF TOPIX-17 TRANSPORTATION & LOGISTICS ETF", "topix17_transport_logistics_1628_prices.csv", False),
    "1629.T": ("NF TOPIX-17 COMMERCIAL & WHOLESALE TRADE ETF", "topix17_commercial_wholesale_trade_1629_prices.csv", False),
    "1630.T": ("NF TOPIX-17 RETAIL TRADE ETF", "topix17_retail_trade_1630_prices.csv", False),
    "1631.T": ("NF TOPIX-17 BANKS ETF", "topix17_banks_1631_prices.csv", False),
    "1632.T": ("NF TOPIX-17 FINANCIALS (EX BANKS) ETF", "topix17_financials_ex_banks_1632_prices.csv", False),
    "1633.T": ("NF TOPIX-17 REAL ESTATE ETF", "topix17_real_estate_1633_prices.csv", False),
}


def fetch_and_save(ticker, name, filename, is_direct_index):
    kind = "direct index" if is_direct_index else "ETF proxy"
    print(f"\nFetching {name} [{ticker}, {kind}] from {START_DATE} to {END_DATE} ...")
    df = yf.download(
        ticker,
        start=START_DATE,
        end=END_DATE,
        auto_adjust=False,   # keep raw Open/High/Low/Close, not adjusted-only
        progress=False,
        multi_level_index=False,
    )

    if df is None or df.empty:
        print(f"  WARNING: no data returned for {ticker}. Check the ticker symbol")
        print(f"  is still valid on Yahoo Finance, or try again (Yahoo occasionally")
        print(f"  rate-limits or has transient errors).")
        return False

    df = df.reset_index()  # make Date a normal column instead of the index
    CSV_DIR.mkdir(parents=True, exist_ok=True)
    out_path = CSV_DIR / filename
    df.to_csv(out_path, index=False)

    print(f"  {len(df):,} rows -> {out_path}")
    print(f"  Date range: {df['Date'].min()} to {df['Date'].max()}")
    return True


def main():
    results = {}
    for ticker, (name, filename, is_direct_index) in INDICES.items():
        results[name] = fetch_and_save(ticker, name, filename, is_direct_index)

    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    for name, success in results.items():
        print(f"  {name}: {'OK' if success else 'FAILED - see warning above'}")

    print("\nNOT covered (no verified free ticker found even after a deeper search -")
    print("NEXT FUNDS does not appear to offer standalone ETFs for these):")
    print("  TOPIX Large70, TOPIX Mid400, TOPIX Small, TOPIX 500, TOPIX 1000,")
    print("  TSE Growth Market 250, Nikkei 500.")
    print("  (159A.T / JPX Prime 150 WAS fetched above, but only launched March")
    print("  2024 - it will have real data for 2024-2026 only, blank/missing for")
    print("  2021-2023, which is a genuine history gap, not a fetch failure.)")


if __name__ == "__main__":
    main()
