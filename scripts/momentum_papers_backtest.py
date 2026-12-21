# Backtests the 12-1, Bro and Pandhe momentum strategies from the methods PDF on the Japan TOPIX data.
# Run from the repo root: python scripts/momentum_papers_backtest.py (add --selftest-synthetic to test Bro on fake volume).

from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd

TRADING_DAYS = 252

# Short sheet names, Excel caps them at 31 chars
SHORT = {
    "12-1 momentum (top 30, keep<=50)": "12-1",
    "Pandhe B=60 (base)": "Pandhe B60",
    "Pandhe B=30 (no buffer)": "Pandhe B30",
    "Pandhe B=60 cap 2/sector": "Pandhe cap2",
    "Pandhe B=60 cap 3/sector": "Pandhe cap3",
    "Pandhe B=60 cap 4/sector": "Pandhe cap4",
    "Pandhe B=60 cap 5/sector": "Pandhe cap5",
    "Bro: improving winners (long)": "Bro long",
}

# Every deviation from the PDF gets logged here and ends up in the report
ASSUMPTIONS: list[tuple[str, str, str]] = []


def note(strategy: str, topic: str, text: str) -> None:
    if (strategy, topic, text) not in ASSUMPTIONS:
        ASSUMPTIONS.append((strategy, topic, text))


@dataclass
class Data:
    close: pd.DataFrame            # Date x Code, split-adjusted close
    member: pd.DataFrame           # Year x Code, True if in TOPIX that year
    sectors: pd.DataFrame          # sector and name for each code
    bench: pd.Series               # TOPIX ETF close
    turnover: pd.DataFrame | None = None   # Date x Code, yen traded
    mcap: pd.DataFrame | None = None       # Date x Code, yen market cap
    synthetic: bool = False
    first_valid: pd.Series = field(default=None)
    last_valid: pd.Series = field(default=None)


def _read_wide(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, index_col=0, parse_dates=True)
    df.columns = [str(c) for c in df.columns]
    return df.sort_index()


def load_data(root: Path, synthetic: bool = False, seed: int = 7) -> Data:
    px = _read_wide(root / "topix" / "02_daily_prices_adjusted.csv")
    close = px.filter(like="_Close")
    close.columns = [c.replace("_Close", "") for c in close.columns]
    close = close.where(close > 0)

    mem = pd.read_csv(root / "topix" / "00_topix_membership_yearwise.csv", dtype={"Code": str})
    mem = mem.set_index("Code")
    member = pd.DataFrame(
        {int(c.split("_")[1]): mem[c].eq("Y") for c in mem.columns if c.startswith("TOPIX_")}
    ).T  # Year x Code
    member = member.reindex(columns=close.columns, fill_value=False)

    sectors = pd.read_csv(root / "topix" / "01_topix_universe.csv", dtype={"Code": str}).set_index("Code")

    etf = pd.read_csv(root / "data_csv" / "topix_etf_1306_prices.csv", index_col=0, parse_dates=True)
    bench = etf["Close"].sort_index()

    d = Data(close=close, member=member, sectors=sectors, bench=bench, synthetic=synthetic)

    # Optional files (Date x code, yen) that switch on the liquidity filter, top-500 universe and Bro
    inp = root / "momentum_inputs"
    if synthetic:
        rng = np.random.default_rng(seed)
        shares = pd.Series(rng.lognormal(18, 1.2, close.shape[1]), index=close.columns)
        d.mcap = close.mul(shares, axis=1)
        noise = rng.lognormal(0, 0.6, close.shape)
        d.turnover = d.mcap * 0.004 * noise
        d.turnover = d.turnover.where(close.notna())
    else:
        if (inp / "turnover_value_wide.csv").exists():
            d.turnover = _read_wide(inp / "turnover_value_wide.csv").reindex(index=close.index, columns=close.columns)
        if (inp / "market_cap_wide.csv").exists():
            d.mcap = _read_wide(inp / "market_cap_wide.csv").reindex(index=close.index, columns=close.columns)

    d.first_valid = close.apply(pd.Series.first_valid_index)
    d.last_valid = close.apply(pd.Series.last_valid_index)
    return d


def month_end_dates(idx: pd.DatetimeIndex) -> pd.DatetimeIndex:
    """Last trading day of each month."""
    s = pd.Series(idx, index=idx)
    return pd.DatetimeIndex(s.groupby([idx.year, idx.month]).max().values)


def monthly_close(close: pd.DataFrame) -> pd.DataFrame:
    """Last close of each month, NaN if the stock didn't trade that month."""
    me = month_end_dates(close.index)
    g = close.groupby([close.index.year, close.index.month]).last()
    g.index = me
    return g


def score_12_1(mclose: pd.DataFrame) -> pd.DataFrame:
    """Close of month t-1 over close of month t-12, only if every month in between has a price."""
    p_lag1 = mclose.shift(1)
    p_lag12 = mclose.shift(12)
    complete = mclose.shift(1).notna().rolling(12).sum() == 12  # months t-12..t-1
    return (p_lag1 / p_lag12 - 1).where(complete)


def vol_same_window(close: pd.DataFrame, me: pd.DatetimeIndex, min_frac: float = 0.8) -> pd.DataFrame:
    """Annualised daily vol over the same 11 months the 12-1 return uses."""
    ret = close.pct_change(fill_method=None)
    out = {}
    for i in range(12, len(me)):
        a, b = me[i - 12], me[i - 1]
        w = ret.loc[(ret.index > a) & (ret.index <= b)]
        n = w.notna().sum()
        v = w.std() * np.sqrt(TRADING_DAYS)
        out[me[i]] = v.where(n >= min_frac * len(w))
    return pd.DataFrame(out).T.reindex(me)


def amihud_monthly(close: pd.DataFrame, turnover: pd.DataFrame) -> pd.DataFrame:
    """Monthly Amihud: average |daily return| per billion yen traded."""
    ret = close.pct_change(fill_method=None).abs()
    tv = turnover.where(turnover > 0)
    daily = (ret / tv) * 1e9
    me = month_end_dates(close.index)
    g = daily.groupby([daily.index.year, daily.index.month]).mean()
    g.index = me
    return g


def liqc(illiq_m: pd.DataFrame, mode: str = "diff") -> pd.DataFrame:
    """Prior 11-month average illiquidity minus this month's; positive means getting easier to trade."""
    prev = illiq_m.shift(1).rolling(11, min_periods=11).mean()
    last = illiq_m
    if mode == "diff":
        return prev - last
    return np.log(prev / last)  # 'log' mode


def topix_members(d: Data, date: pd.Timestamp) -> pd.Index:
    yr = date.year
    if yr not in d.member.index:
        yr = max(y for y in d.member.index if y <= yr)
    row = d.member.loc[yr]
    return row.index[row.values]


def tradeable(d: Data, codes: pd.Index, date: pd.Timestamp) -> pd.Index:
    px = d.close.loc[date, codes]
    return px.index[px.notna().values]


def universe_12_1(d: Data, dec: pd.Timestamp, prev_day: pd.Timestamp) -> pd.Index:
    base = topix_members(d, dec)
    if d.mcap is not None:
        mc = d.mcap.loc[prev_day].reindex(base).dropna()
        base = mc.sort_values(ascending=False).index[:500]
    else:
        note("12-1", "Universe",
             "PDF: 500 largest stocks by market value (as of the day before). No market-cap data in the repo, "
             "so the universe is every stock flagged as a TOPIX member for the decision year "
             "(~1,600-2,200 names instead of 500). Supply momentum_inputs/market_cap_wide.csv to follow the PDF.")
    if d.turnover is not None:
        lo = d.close.index.get_loc(dec)
        win = d.turnover.iloc[max(0, lo - 62): lo + 1][base]  # ~3 months of trading days ending at decision date
        med = win.median()
        cut = med.quantile(0.10)
        base = med.index[(med > cut).values]
    else:
        note("12-1", "Liquidity filter",
             "PDF: drop the 10% least-traded (lowest median daily traded value, last 3 months). No traded-value "
             "data in the repo (prices are Open/Close only), so this filter is SKIPPED.")
    return tradeable(d, pd.Index(base), dec)


def universe_pandhe(d: Data, dec: pd.Timestamp) -> pd.Index:
    note("Pandhe", "Universe",
         "PDF: Nifty 500 members on the date. Japan has no Nifty 500; used every stock flagged as a TOPIX member "
         "for the decision year. A TOPIX 500 universe (ScaleCategory Core30+Large70+Mid400 in J-Quants listed_info) "
         "would be the closer match but that file only exists for Nikkei 225 stocks in the repo.")
    return tradeable(d, topix_members(d, dec), dec)


def universe_bro(d: Data, dec: pd.Timestamp) -> pd.Index:
    note("Bro", "Universe",
         "PDF: US ordinary shares priced $5-$1,000. Used TOPIX members for the decision year with NO price filter "
         "(a dollar price band has no sensible yen equivalent; Japanese share prices are mostly within ¥100-¥50,000 anyway).")
    return tradeable(d, topix_members(d, dec), dec)


def rank_series(score: pd.Series) -> pd.Series:
    s = score.dropna()
    s = s.sort_index().sort_values(ascending=False, kind="mergesort")  # ties go to the lower code
    return pd.Series(np.arange(1, len(s) + 1), index=s.index)


def select_with_buffer(ranks: pd.Series, current: list[str], n: int, keep_within: int,
                       enter_within: int | None, sector: pd.Series | None = None,
                       cap: int | None = None) -> list[str]:
    """Keep holdings ranked within keep_within, then fill the gaps with the best names not held."""
    kept = [c for c in current if c in ranks.index and ranks[c] <= keep_within]
    kept = sorted(kept, key=lambda c: ranks[c])
    held = []
    counts: dict[str, int] = {}
    for c in kept:  # sector cap also applies to kept names (they were capped when bought)
        s = sector.get(c, "NA") if sector is not None else None
        if cap is not None and counts.get(s, 0) >= cap:
            continue
        held.append(c)
        if cap is not None:
            counts[s] = counts.get(s, 0) + 1
    ordered = ranks.sort_values().index
    # With a sector cap we may need to dig below the entry rank to fill all slots
    passes = [ordered[ranks[ordered] <= (enter_within or len(ranks))]]
    if cap is not None:
        passes.append(ordered)
    for pool in passes:
        for c in pool:
            if len(held) >= n:
                break
            if c in held:
                continue
            if cap is not None:
                s = sector.get(c, "NA")
                if counts.get(s, 0) >= cap:
                    continue
                counts[s] = counts.get(s, 0) + 1
            held.append(c)
    return held


@dataclass
class Result:
    name: str
    nav: pd.Series
    monthly: pd.DataFrame        # per rebalance: date, n, turnover, cost, period return
    holdings: pd.DataFrame       # long table: exec_date, code, weight, rank/score
    costs_bps_side: float


def simulate(name: str, d: Data, schedule: list[tuple[pd.Timestamp, pd.Timestamp, dict[str, float], dict]],
             cost_side: float) -> Result:
    """Runs the book day by day: trade at each exec date close, charge costs on buys and sells."""
    close = d.close
    dates = close.index
    start = schedule[0][1]
    px_ff = close.ffill()
    last_valid = d.last_valid

    shares: dict[str, float] = {}
    cash = 1.0
    nav = {}
    rows, hold_rows = [], []
    sched = {e: (dec, w, info) for dec, e, w, info in schedule}
    prev_nav_at_reb = None
    cur_reb = None

    for t in dates[dates >= start]:
        # Mark to market, and cash out anything that just stopped trading
        value = cash
        for c in list(shares):
            p = px_ff.at[t, c]
            value += shares[c] * p
            if t >= last_valid[c]:
                cash += shares[c] * close.at[last_valid[c], c]
                del shares[c]
        # Rebalance at today's close
        if t in sched:
            dec, w, info = sched[t]
            cur_vals = {c: shares[c] * px_ff.at[t, c] for c in shares}
            tgt_vals = {c: value * wt for c, wt in w.items()}
            allc = set(cur_vals) | set(tgt_vals)
            traded = sum(abs(tgt_vals.get(c, 0.0) - cur_vals.get(c, 0.0)) for c in allc)
            cost = cost_side * traded
            post = value - cost
            shares = {c: post * wt / close.at[t, c] for c, wt in w.items()}
            cash = post - sum(post * wt for wt in w.values())
            if prev_nav_at_reb is not None:
                rows[-1]["period_return"] = value / prev_nav_at_reb - 1
            rows.append(dict(decision_date=dec, exec_date=t, n_holdings=len(w),
                             turnover_one_way=traded / value / 2, cost=cost / value,
                             names_in=info.get("n_in", np.nan), names_out=info.get("n_out", np.nan),
                             universe_size=info.get("universe", np.nan), period_return=np.nan))
            for c, wt in w.items():
                hold_rows.append(dict(exec_date=t, code=c, weight=wt,
                                      name=d.sectors["CompanyName"].get(c, ""),
                                      sector17=d.sectors["Sector17"].get(c, ""),
                                      rank=info.get("ranks", {}).get(c, np.nan),
                                      score=info.get("scores", {}).get(c, np.nan)))
            prev_nav_at_reb = post
            value = post
        nav[t] = value
    if rows:
        rows[-1]["period_return"] = value / prev_nav_at_reb - 1
    # Start NAV at 1.0 the day before the first trade so the first buy cost counts
    i0 = dates.get_loc(start)
    if i0 > 0:
        nav = {dates[i0 - 1]: 1.0, **nav}
    return Result(name, pd.Series(nav), pd.DataFrame(rows), pd.DataFrame(hold_rows), cost_side * 1e4)


def calendar(d: Data):
    me = month_end_dates(d.close.index)
    dates = d.close.index
    out = []
    for m in me:
        i = dates.get_loc(m)
        if i + 1 >= len(dates) or i == 0:
            continue
        out.append((m, dates[i - 1], dates[i + 1]))  # decision, day before, execution
    return me, out


def run_ranked(name: str, d: Data, score: pd.DataFrame, universe_fn, n: int, keep: int,
               enter: int | None, cost_side: float, sector_cap: int | None = None,
               sector_col: str = "Sector17") -> Result:
    _, cal = calendar(d)
    sector = d.sectors[sector_col] if sector_cap else None
    current: list[str] = []
    schedule = []
    for dec, prev_day, ex in cal:
        if dec not in score.index:
            continue
        uni = universe_fn(dec, prev_day)
        s = score.loc[dec].reindex(uni)
        s = s[d.close.loc[ex, s.index].notna()]  # must actually trade on the execution day
        if s.notna().sum() < n:
            continue
        ranks = rank_series(s)
        if not current:
            new = select_with_buffer(ranks, [], n, keep_within=n, enter_within=n, sector=sector, cap=sector_cap)
        else:
            new = select_with_buffer(ranks, current, n, keep_within=keep, enter_within=enter,
                                     sector=sector, cap=sector_cap)
        info = dict(universe=len(ranks), n_in=len(set(new) - set(current)), n_out=len(set(current) - set(new)),
                    ranks={c: int(ranks[c]) for c in new}, scores={c: float(s[c]) for c in new})
        schedule.append((dec, ex, {c: 1.0 / len(new) for c in new}, info))
        current = new
    return simulate(name, d, schedule, cost_side)


def run_bro(d: Data, mom: pd.DataFrame, lc: pd.DataFrame, cost_side: float, long_short: bool):
    _, cal = calendar(d)
    long_sched, short_sched = [], []
    for dec, prev_day, ex in cal:
        if dec not in mom.index or dec not in lc.index:
            continue
        uni = universe_bro(d, dec)
        df = pd.DataFrame({"mom": mom.loc[dec].reindex(uni), "liqc": lc.loc[dec].reindex(uni)}).dropna()
        df = df[d.close.loc[ex, df.index].notna()]
        if d.mcap is not None:
            df["mcap"] = d.mcap.loc[dec].reindex(df.index)
            df = df.dropna()
        if len(df) < 50:
            continue
        df["mq"] = pd.qcut(df["mom"].rank(method="first"), 5, labels=False) + 1
        df["lq"] = df.groupby("mq")["liqc"].transform(
            lambda x: pd.qcut(x.rank(method="first"), 5, labels=False) + 1)  # dependent sort
        legs = {"long": df[(df.mq == 5) & (df.lq == 5)], "short": df[(df.mq == 1) & (df.lq == 1)]}
        for leg, sub in legs.items():
            if "mcap" in sub:
                w = sub["mcap"] / sub["mcap"].sum()
            else:
                w = pd.Series(1.0 / len(sub), index=sub.index)
            info = dict(universe=len(df), scores=sub["liqc"].to_dict())
            (long_sched if leg == "long" else short_sched).append((dec, ex, w.to_dict(), info))
    res_long = simulate("Bro: improving winners (long)", d, long_sched, cost_side) if long_sched else None
    res_short = simulate("Bro: deteriorating losers (short leg)", d, short_sched, cost_side) if (long_short and short_sched) else None
    return res_long, res_short


def period_returns(d: Data, ex_dates: list[pd.Timestamp]) -> list[pd.Series]:
    """Each stock's return between consecutive trade dates."""
    px_ff = d.close.ffill()
    out = []
    for a, b in zip(ex_dates[:-1], ex_dates[1:]):
        pa = d.close.loc[a]
        pb = px_ff.loc[b]
        out.append((pb / pa - 1).where(pa.notna()))
    return out


def run_liqim(d: Data, lc: pd.DataFrame) -> pd.Series:
    _, cal = calendar(d)
    cal = [c for c in cal if c[0] in lc.index]
    exs = [c[2] for c in cal]
    rets = period_returns(d, exs)
    out = {}
    for (dec, prev_day, ex), r in zip(cal[:-1], rets):
        uni = universe_bro(d, dec)
        df = pd.DataFrame({"liqc": lc.loc[dec].reindex(uni), "mcap": d.mcap.loc[dec].reindex(uni),
                           "r": r.reindex(uni)}).dropna()
        if len(df) < 60:
            continue
        df["big"] = df["mcap"] > df["mcap"].median()
        legs = {}
        for big, g in df.groupby("big"):
            lo, hi = g["liqc"].quantile([0.3, 0.7])
            for tag, sub in (("I", g[g.liqc >= hi]), ("D", g[g.liqc <= lo])):
                legs[(big, tag)] = np.average(sub["r"], weights=sub["mcap"])
        out[ex] = 0.5 * (legs[(False, "I")] + legs[(True, "I")]) - 0.5 * (legs[(False, "D")] + legs[(True, "D")])
    return pd.Series(out, name="LIQIM")


def run_benchmarks(d: Data, start: pd.Timestamp, end: pd.Timestamp) -> dict[str, pd.Series]:
    b = d.bench.reindex(d.close.index).ffill().loc[start:end]
    return {"TOPIX ETF 1306 (price)": b / b.iloc[0]}


def metrics(nav: pd.Series, bench: pd.Series | None = None) -> dict:
    nav = nav.dropna()
    r = nav.pct_change().dropna()
    yrs = (nav.index[-1] - nav.index[0]).days / 365.25
    dd = nav / nav.cummax() - 1
    out = {
        "Start": nav.index[0].date(), "End": nav.index[-1].date(),
        "Total return": nav.iloc[-1] / nav.iloc[0] - 1,
        "CAGR": (nav.iloc[-1] / nav.iloc[0]) ** (1 / yrs) - 1,
        "Ann. volatility": r.std() * np.sqrt(TRADING_DAYS),
        "Sharpe (rf=0)": r.mean() / r.std() * np.sqrt(TRADING_DAYS) if r.std() > 0 else np.nan,
        "Max drawdown": dd.min(),
    }
    if bench is not None:
        b = bench.reindex(nav.index).ffill().pct_change()
        j = pd.concat([r, b], axis=1, sort=True).dropna()
        if len(j) > 20:
            beta = np.cov(j.iloc[:, 0], j.iloc[:, 1])[0, 1] / j.iloc[:, 1].var()
            out["Beta vs TOPIX"] = beta
            out["Ann. alpha vs TOPIX"] = (j.iloc[:, 0].mean() - beta * j.iloc[:, 1].mean()) * TRADING_DAYS
    return out


def write_report(results: list[Result], benches: dict[str, pd.Series], liqim: pd.Series | None,
                 bro_ls: pd.Series | None, out_dir: Path, synthetic: bool) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    tag = "_SYNTHETIC_TEST" if synthetic else ""
    xlsx = out_dir / f"momentum_papers_report{tag}.xlsx"
    bench = benches["TOPIX ETF 1306 (price)"]

    summ = []
    for r in results:
        m = metrics(r.nav, bench)
        m.update({"Strategy": r.name, "Avg holdings": r.monthly["n_holdings"].mean(),
                  "Avg monthly one-way turnover": r.monthly["turnover_one_way"].iloc[1:].mean(),
                  "Cost per side (bps)": r.costs_bps_side,
                  "Total costs paid (% of NAV, summed)": r.monthly["cost"].sum(),
                  "Rebalances": len(r.monthly)})
        summ.append(m)
    start = min(r.nav.index[0] for r in results)
    for name, s in benches.items():
        m = metrics(s / s.iloc[0], bench)
        m["Strategy"] = name
        summ.append(m)
    summary = pd.DataFrame(summ).set_index("Strategy")

    navs = pd.DataFrame({r.name: r.nav for r in results})
    for name, s in benches.items():
        navs[name] = s
    navs = navs.loc[start:]
    for name in benches:  # strategies already start at 1.0; benchmarks start at the first trade date
        navs[name] = navs[name] / navs[name].dropna().iloc[0]

    me = month_end_dates(navs.index)
    monthly_ret = navs.reindex(me).pct_change().iloc[1:]
    monthly_ret.index = monthly_ret.index.strftime("%Y-%m")

    with pd.ExcelWriter(xlsx, engine="openpyxl") as xw:
        if synthetic:
            pd.DataFrame({"WARNING": ["Turnover and market cap in this file are RANDOM numbers. "
                                      "This run only tests that the code works. Do not use the results."]}
                         ).to_excel(xw, "README", index=False)
        summary.to_excel(xw, "Summary")
        navs.to_excel(xw, "NAV daily")
        monthly_ret.to_excel(xw, "Monthly returns")
        for r in results:
            short = SHORT.get(r.name, r.name[:20])
            r.monthly.to_excel(xw, f"{short} rebal", index=False)
            r.holdings.to_excel(xw, f"{short} hold", index=False)
        if liqim is not None:
            liqim.to_frame().to_excel(xw, "LIQIM factor")
        if bro_ls is not None:
            bro_ls.to_frame("Bro long-short daily NAV").to_excel(xw, "Bro long-short")
        pd.DataFrame(ASSUMPTIONS, columns=["Strategy", "Topic", "What I did and why"]).to_excel(
            xw, "Assumptions", index=False)

    # Basic formatting: header colours, % columns, widths
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    wb = load_workbook(xlsx)
    pct_cols = {"Total return", "CAGR", "Ann. volatility", "Max drawdown", "Ann. alpha vs TOPIX",
                "Avg monthly one-way turnover", "Total costs paid (% of NAV, summed)",
                "turnover_one_way", "cost", "period_return", "weight"}
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[1]]
        for j, h in enumerate(hdr, start=1):
            ws.cell(1, j).font = Font(bold=True, color="FFFFFF")
            ws.cell(1, j).fill = PatternFill("solid", fgColor="1F2937")
            col = ws.cell(1, j).column_letter
            ws.column_dimensions[col].width = 14 if j > 1 else 34
            if h in pct_cols or ws.title == "Monthly returns" and j > 1:
                for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    for cell in row:
                        cell.number_format = "0.00%"
            if h in ("Sharpe (rf=0)", "Beta vs TOPIX"):
                for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    for cell in row:
                        cell.number_format = "0.00"
        if ws.title == "Assumptions":
            ws.column_dimensions["A"].width = 12
            ws.column_dimensions["B"].width = 22
            ws.column_dimensions["C"].width = 140
        ws.freeze_panes = "B2"
    wb.save(xlsx)

    summary.to_csv(out_dir / f"summary{tag}.csv")
    navs.to_csv(out_dir / f"nav_daily{tag}.csv")
    return xlsx


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(Path(__file__).resolve().parent.parent),
                    help="Japan-pipeline repo root")
    ap.add_argument("--out", default=None, help="output folder (default <root>/momentum_papers)")
    ap.add_argument("--liqc-mode", default="diff", choices=["diff", "log"])
    ap.add_argument("--bro-cost-bps", type=float, default=0.0)
    ap.add_argument("--selftest-synthetic", action="store_true")
    a = ap.parse_args(argv)
    root = Path(a.root)
    out = Path(a.out) if a.out else root / "momentum_papers"

    d = load_data(root, synthetic=a.selftest_synthetic)
    print(f"Prices: {d.close.shape[1]} stocks, {d.close.index[0].date()} -> {d.close.index[-1].date()}")
    print(f"Turnover data: {'yes' if d.turnover is not None else 'NO'}   Market cap data: {'yes' if d.mcap is not None else 'NO'}"
          + ("   (SYNTHETIC)" if d.synthetic else ""))

    # Assumptions that apply to every strategy
    note("All", "Prices",
         "Used topix/02_daily_prices_adjusted.csv closes. They are adjusted for splits only (repo's own heuristic "
         "split detector), NOT for dividends, so all returns are price returns. The detector also rescaled every "
         "daily fall >30%, so a genuine crash of that size would have been removed.")
    note("All", "Open prices", "Opens in the 'adjusted' file are not split-adjusted; only closes are used.")
    note("All", "Point-in-time universe",
         "TOPIX membership is only available as one Y/N flag per calendar year, so a stock's flag for the decision "
         "year is used for all 12 decisions that year. A stock added/removed mid-year can be in/out a few months early.")
    note("All", "Delistings",
         "Delisted stocks stay in until their last close. If a held stock stops trading mid-month, it is sold at its "
         "last close and the money sits in cash (0% return) until the next rebalance. Suspended days use the last close.")
    note("All", "Decision / trade timing",
         "Decision = last trading day of each month at the close; trade at the close of the next trading day "
         "(as the PDF says). A stock must have a close on both days to be bought.")
    note("All", "Missing-month rule",
         "'A stock missing a month of prices gets no score': a stock needs at least one close in each of the 12 months "
         "t-12 ... t-1; the score uses the last close of month t-1 and of month t-12.")
    note("All", "Sample period",
         "Prices start Jan 2021, so the first 12-1 score is at end-Jan 2022; first trade 1 Feb 2022, last day 30 Jun 2026 "
         "(~4.4 years, 53 rebalances). That is short for a momentum test; treat Sharpe/alpha as rough.")
    note("All", "Benchmarks",
         "TOPIX ETF 1306 unadjusted Close (price return, consistent with the strategies). "
         "Sharpe uses a 0% risk-free rate (JGB yields were ~0).")
    note("All", "Costs",
         "Costs are charged on traded value (buys + sells) at each rebalance, including the first purchase "
         "and the monthly reset to equal weight.")
    note("All", "Ties", "Equal scores are ranked by stock code (lower code first).")

    close, me_all = d.close, month_end_dates(d.close.index)
    mclose = monthly_close(close)
    mom = score_12_1(mclose)
    results: list[Result] = []

    # 12-1
    note("12-1", "Rules applied as stated",
         "Rank on 12-1, hold 30 equal-weighted, keep a holding while ranked <= 50, fill free places with best-ranked "
         "names not held, first month buy the top 30, 0.10% per buy and per sell.")
    r1 = run_ranked("12-1 momentum (top 30, keep<=50)", d, mom,
                    lambda dec, prev: universe_12_1(d, dec, prev), n=30, keep=50, enter=None, cost_side=0.0010)
    results.append(r1)
    print("12-1 done")

    # Pandhe
    vol = vol_same_window(close, me_all)
    pscore = mom / vol
    note("Pandhe", "Volatility window",
         "Vol = std of daily returns from month-end t-12 to month-end t-1 (same 11 months as the 12-1 return) x sqrt(252). "
         "A stock needs prices on at least 80% of those days (threshold is mine; the PDF doesn't give one).")
    note("Pandhe", "Costs", "0.4234% per round trip charged as 0.2117% on each buy and each sell.")
    note("Pandhe", "Negative scores",
         "Score = return / vol is used as is, so in a month where few stocks went up, a negative score can still rank "
         "in the top 30 (the PDF doesn't say to exclude them).")
    pfun = lambda dec, prev: universe_pandhe(d, dec)
    results.append(run_ranked("Pandhe B=60 (base)", d, pscore, pfun, 30, keep=60, enter=30, cost_side=0.002117))
    results.append(run_ranked("Pandhe B=30 (no buffer)", d, pscore, pfun, 30, keep=30, enter=30, cost_side=0.002117))
    note("Pandhe", "Sector caps",
         "Sector variants use TSE Sector17 (17 sectors; closest to the broad NSE sectors). Japan also has Sector33; "
         "switch with sector_col. A held stock is kept while ranked <= 60; new names come from the top 30 and, if "
         "sector caps leave places empty, from further down the ranking ('take the next one').")
    for cap in (2, 3, 4, 5):
        results.append(run_ranked(f"Pandhe B=60 cap {cap}/sector", d, pscore, pfun, 30, keep=60, enter=30,
                                  cost_side=0.002117, sector_cap=cap))
    print("Pandhe done")

    # Bro (only runs if traded value is available)
    liqim = bro_ls = None
    if d.turnover is None:
        note("Bro", "NOT RUN",
             "Bro needs daily traded value for Amihud illiquidity. The repo only has Open/Close prices, so Bro and the "
             "LIQIM factor are not run. Code is in place: add momentum_inputs/turnover_value_wide.csv "
             "(and market_cap_wide.csv for value weights) and re-run.")
        print("Bro SKIPPED: no traded-value data")
    else:
        illiq = amihud_monthly(close, d.turnover)
        lc = liqc(illiq, a.liqc_mode)
        note("Bro", "Liquidity change",
             f"Amihud = monthly mean of |daily return| / yen traded. LIQC at month-end t = mean illiquidity over months "
             f"t-11..t-1 minus illiquidity in month t (the month just ended); positive = improving. Mode '{a.liqc_mode}': "
             "the PDF doesn't say whether it is a difference or a ratio. Months need 11 prior months of data.")
        note("Bro", "Sorts", "Momentum quintiles across all stocks, then liquidity-change quintiles within each momentum "
             "quintile (dependent sort). Hold top-momentum x top-LIQC, value-weighted, re-formed monthly, no keep rule.")
        note("Bro", "Costs", f"The PDF gives no costs for Bro; used {a.bro_cost_bps} bps per side.")
        if d.mcap is None:
            note("Bro", "Weights", "No market-cap data, so Bro is EQUAL-weighted (PDF says value-weighted).")
        bl, bs = run_bro(d, mom, lc, a.bro_cost_bps / 1e4, long_short=True)
        if bl is not None:
            results.append(bl)
        if bl is not None and bs is not None:
            lr = bl.nav.pct_change().fillna(0)
            sr = bs.nav.reindex(bl.nav.index).pct_change().fillna(0)
            bro_ls = (1 + lr - sr).cumprod()
            note("Bro", "Long-short", "Long-short = daily long-leg return minus daily short-leg return (each leg fully "
                 "funded, re-formed monthly), compounded; reported on its own sheet.")
        if d.mcap is not None:
            liqim = run_liqim(d, lc)
            note("Bro", "LIQIM", "Factor built as in the PDF (median mcap split, 30/70 LIQC percentiles, value-weighted, "
                 "improving minus deteriorating, average of small and big). Monthly returns, exec-date to exec-date.")
        print("Bro done")

    first_trade = min(r.monthly["exec_date"].iloc[0] for r in results)
    benches = run_benchmarks(d, first_trade, d.close.index[-1])
    xlsx = write_report(results, benches, liqim, bro_ls, out, d.synthetic)

    # Print a quick summary
    pd.set_option("display.width", 200)
    s = pd.read_csv(out / f"summary{'_SYNTHETIC_TEST' if d.synthetic else ''}.csv", index_col=0)
    cols = ["Total return", "CAGR", "Ann. volatility", "Sharpe (rf=0)", "Max drawdown", "Avg monthly one-way turnover"]
    print(s[[c for c in cols if c in s]].round(4).to_string())
    print(f"\nReport: {xlsx}")
    print("\nAssumptions / deviations from the PDF:")
    for st, tp, tx in ASSUMPTIONS:
        print(f"  [{st}] {tp}: {tx}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
