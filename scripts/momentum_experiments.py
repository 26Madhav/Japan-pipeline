# Drawdown experiments on 12-1 and Pandhe: weekly vs monthly rebalancing, and rank or score based weights.
# Run from the repo root: python scripts/momentum_experiments.py (results go to momentum_experiments/).

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import momentum_papers_backtest as mp  # noqa: E402

# Weekly decisions have no month-end, so both frequencies use trading-day offsets: skip 21, look back 252
SKIP, LOOK = 21, 252


def day_offset_scores(close: pd.DataFrame, min_frac: float = 0.8):
    """12-1 return and Pandhe score on every trading day."""
    p_skip = close.shift(SKIP)
    p_look = close.shift(LOOK)
    win = LOOK - SKIP
    coverage = close.shift(SKIP).notna().rolling(win).sum() / win
    mom = (p_skip / p_look - 1).where(coverage >= min_frac)
    ret = close.pct_change(fill_method=None)
    vol = ret.shift(SKIP).rolling(win - 1, min_periods=int(min_frac * (win - 1))).std() * np.sqrt(mp.TRADING_DAYS)
    return mom, mom / vol


def decision_calendar(d: mp.Data, freq: str, start: pd.Timestamp):
    dates = d.close.index
    s = pd.Series(dates, index=dates)
    if freq == "M":
        dec = s.groupby([dates.year, dates.month]).max().values
    else:  # last trading day of each week
        iso = dates.isocalendar()
        dec = s.groupby([iso.year.values, iso.week.values]).max().values
    out = []
    for m in sorted(pd.DatetimeIndex(dec)):
        i = dates.get_loc(m)
        if m < start or i + 1 >= len(dates):
            continue
        out.append((m, dates[i - 1], dates[i + 1]))
    return out


def make_weights(names: list[str], ranks: pd.Series, scores: pd.Series, scheme: str) -> dict[str, float]:
    n = len(names)
    if scheme == "equal":
        return {c: 1.0 / n for c in names}
    if scheme == "rank":
        order = sorted(names, key=lambda c: ranks[c])
        raw = {c: n - i for i, c in enumerate(order)}  # n, n-1, ..., 1
    elif scheme == "score":
        raw = {c: max(float(scores[c]), 0.0) for c in names}
        if sum(raw.values()) <= 0:
            return {c: 1.0 / n for c in names}
    else:
        raise ValueError(scheme)
    tot = sum(raw.values())
    return {c: v / tot for c, v in raw.items()}


def run(name: str, d: mp.Data, cal, score: pd.DataFrame, keep: int, enter: int | None,
        cost_side: float, scheme: str) -> mp.Result:
    n = 30
    current: list[str] = []
    schedule = []
    for dec, prev, ex in cal:
        uni = mp.tradeable(d, mp.topix_members(d, dec), dec)
        s = score.loc[dec].reindex(uni)
        s = s[d.close.loc[ex, s.index].notna()].dropna()
        if len(s) < n:
            continue
        ranks = mp.rank_series(s)
        if not current:
            new = mp.select_with_buffer(ranks, [], n, keep_within=n, enter_within=n)
        else:
            new = mp.select_with_buffer(ranks, current, n, keep_within=keep, enter_within=enter)
        w = make_weights(new, ranks, s, scheme)
        info = dict(universe=len(ranks), n_in=len(set(new) - set(current)), n_out=len(set(current) - set(new)),
                    ranks={c: int(ranks[c]) for c in new}, scores={c: float(s[c]) for c in new})
        schedule.append((dec, ex, w, info))
        current = new
    return mp.simulate(name, d, schedule, cost_side)


def stats(nav: pd.Series, bench: pd.Series, rebal: pd.DataFrame | None) -> dict:
    nav = nav.dropna()
    r = nav.pct_change().dropna()
    yrs = (nav.index[-1] - nav.index[0]).days / 365.25
    cagr = (nav.iloc[-1] / nav.iloc[0]) ** (1 / yrs) - 1
    dd = nav / nav.cummax() - 1
    trough = dd.idxmin()
    peak = nav.loc[:trough].idxmax()
    rec = nav.loc[trough:][nav.loc[trough:] >= nav.loc[peak]]
    mret = nav.resample("ME").last().pct_change().dropna()
    bm = bench.reindex(nav.index).ffill().resample("ME").last().pct_change().dropna()
    j = pd.concat([mret, bm], axis=1, sort=True).dropna()
    X = np.column_stack([np.ones(len(j)), j.iloc[:, 1]])
    co, *_ = np.linalg.lstsq(X, j.iloc[:, 0], rcond=None)
    e = j.iloc[:, 0] - X @ co
    se = np.sqrt(e.var(ddof=2) * np.linalg.inv(X.T @ X)[0, 0])
    out = {
        "CAGR": cagr,
        "Ann. volatility": r.std() * np.sqrt(mp.TRADING_DAYS),
        "Sharpe (rf=0)": r.mean() / r.std() * np.sqrt(mp.TRADING_DAYS),
        "Max drawdown": dd.min(),
        "Calmar (CAGR / |MaxDD|)": cagr / abs(dd.min()),
        "Worst month": mret.min(),
        "% of days >10% below peak": (dd < -0.10).mean(),
        "MaxDD peak": peak.date(),
        "MaxDD trough": trough.date(),
        "Recovered on": rec.index[0].date() if len(rec) else "not yet",
        "Beta (monthly)": co[1],
        "Alpha/yr (monthly)": co[0] * 12,
        "Alpha t-stat": co[0] / se,
    }
    if rebal is not None:
        out["Rebalances"] = len(rebal)
        out["Turnover per year (one-way)"] = rebal["turnover_one_way"].iloc[1:].sum() / yrs
        out["Costs per year"] = rebal["cost"].sum() / yrs
        out["Max single weight"] = np.nan
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(Path(__file__).resolve().parent.parent))
    ap.add_argument("--out", default=None)
    a = ap.parse_args(argv)
    root = Path(a.root)
    out = Path(a.out) if a.out else root / "momentum_experiments"
    out.mkdir(parents=True, exist_ok=True)

    d = mp.load_data(root)
    close = d.close
    mom_d, pan_d = day_offset_scores(close)

    # Paper month-end scores, kept as reference rows
    me = mp.month_end_dates(close.index)
    mom_p = mp.score_12_1(mp.monthly_close(close))
    pan_p = mom_p / mp.vol_same_window(close, me)

    start = pd.Timestamp("2022-01-31")  # same start for every run
    cal = {"monthly": decision_calendar(d, "M", start), "weekly": decision_calendar(d, "W", start)}

    strategies = {
        "12-1": dict(day=mom_d, paper=mom_p, keep=50, enter=None, cost=0.0010),
        "Pandhe": dict(day=pan_d, paper=pan_p, keep=60, enter=30, cost=0.002117),
    }

    results: dict[str, tuple[mp.Result, dict]] = {}
    for sname, cfg in strategies.items():
        r = run(f"{sname} | paper month-end score | monthly | equal", d, cal["monthly"], cfg["paper"],
                cfg["keep"], cfg["enter"], cfg["cost"], "equal")
        results[r.name] = (r, dict(strategy=sname, score="paper month-end", freq="monthly", weights="equal"))
        for freq in ("monthly", "weekly"):
            for scheme in ("equal", "rank", "score"):
                r = run(f"{sname} | {freq} | {scheme}", d, cal[freq], cfg["day"], cfg["keep"], cfg["enter"],
                        cfg["cost"], scheme)
                results[r.name] = (r, dict(strategy=sname, score="day-offset", freq=freq, weights=scheme))
                print("done", r.name)

    bench = d.bench.reindex(close.index).ffill()
    first_exec = min(r.monthly["exec_date"].iloc[0] for r, _ in results.values())
    bnav = bench.loc[first_exec:] / bench.loc[first_exec]

    rows = []
    for name, (r, meta) in results.items():
        s = stats(r.nav, bench, r.monthly)
        s["Max single weight"] = r.holdings["weight"].max()
        rows.append({"Run": name, **meta, **s})
    rows.append({"Run": "TOPIX ETF 1306 (price)", "strategy": "Benchmark", **stats(bnav, bench, None)})
    summ = pd.DataFrame(rows).set_index("Run")

    # Compare each test with the same strategy's monthly equal-weight run
    verdict = []
    for sname in strategies:
        base = summ.loc[f"{sname} | monthly | equal"]
        for name in summ.index:
            if not name.startswith(sname + " |") or name == f"{sname} | monthly | equal" or "paper" in name:
                continue
            row = summ.loc[name]
            d_dd = row["Max drawdown"] - base["Max drawdown"]  # positive = shallower
            d_sh = row["Sharpe (rf=0)"] - base["Sharpe (rf=0)"]
            d_cg = row["CAGR"] - base["CAGR"]
            ok = d_dd > 0.01 and d_sh > -0.05
            verdict.append(dict(Test=name, **{"vs baseline": f"{sname} | monthly | equal",
                                "Change in MaxDD (pp, + = shallower)": d_dd * 100,
                                "Change in Sharpe": d_sh, "Change in CAGR (pp)": d_cg * 100,
                                "Change in worst month (pp)": (row["Worst month"] - base["Worst month"]) * 100,
                                "Change in costs/yr (pp)": (row["Costs per year"] - base["Costs per year"]) * 100,
                                "Reduced drawdown?": "YES" if ok else "NO"}))
    verdict = pd.DataFrame(verdict)

    navs = pd.DataFrame({n: r.nav for n, (r, _) in results.items()})
    navs["TOPIX ETF 1306 (price)"] = bnav
    dds = navs / navs.cummax() - 1

    xlsx = out / "momentum_experiments_report.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as xw:
        summ.to_excel(xw, "Summary")
        verdict.to_excel(xw, "Verdicts", index=False)
        navs.to_excel(xw, "NAV daily")
        dds.to_excel(xw, "Drawdown daily")
        mret = navs.resample("ME").last().pct_change().iloc[1:]
        mret.index = mret.index.strftime("%Y-%m")
        mret.to_excel(xw, "Monthly returns")
        for i, (n, (r, meta)) in enumerate(results.items()):
            tag = f"R{i:02d}"
            r.holdings.assign(run=n).to_excel(xw, f"{tag} hold", index=False)
        pd.DataFrame([(f"R{i:02d}", n) for i, n in enumerate(results)], columns=["Sheet", "Run"]).to_excel(
            xw, "Sheet index", index=False)
    _format(xlsx)
    _chart(navs, out / "drawdowns.png")
    summ.to_csv(out / "experiments_summary.csv")
    verdict.to_csv(out / "experiments_verdicts.csv", index=False)
    navs.to_csv(out / "experiments_nav_daily.csv")

    pd.set_option("display.width", 250)
    show = ["CAGR", "Sharpe (rf=0)", "Max drawdown", "Calmar (CAGR / |MaxDD|)", "Worst month",
            "Turnover per year (one-way)", "Costs per year", "Max single weight", "Alpha t-stat"]
    print(summ[show].round(3).to_string())
    print(verdict.round(2).to_string())
    print("Report:", xlsx)
    return 0


def _chart(navs: pd.DataFrame, path: Path) -> None:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    dd = (navs / navs.cummax() - 1) * 100
    series = {"monthly | equal": ("Monthly, equal (baseline)", "#257de0"),
              "weekly | equal": ("Weekly, equal", "#f47230"),
              "monthly | rank": ("Monthly, rank-weighted", "#00b894"),
              "monthly | score": ("Monthly, score-weighted", "#f2a600")}
    crash = pd.Timestamp("2024-08-05")
    fig, axs = plt.subplots(2, 1, figsize=(11, 7.5), sharex=True, sharey=True)
    for ax, st in zip(axs, ["12-1", "Pandhe"]):
        for k, (lab, c) in series.items():
            ax.plot(dd.index, dd[f"{st} | {k}"], color=c, lw=1.6, label=lab)
        ax.plot(dd.index, dd["TOPIX ETF 1306 (price)"], color="#666666", lw=1.4, ls="--", label="TOPIX ETF 1306")
        ax.set_title(f"{st}: drawdown from previous peak", loc="left", fontsize=12, color="#191919")
        ax.grid(axis="y", color="#e5e5e5", lw=0.8)
        ax.set_axisbelow(True)
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("left", "bottom"):
            ax.spines[sp].set_color("#bbbbbb")
        ax.tick_params(colors="#666666")
        ax.set_ylabel("% below peak", color="#666666")
        ax.axvline(crash, color="#999999", lw=0.8, ls=":")
        y = dd[f"{st} | monthly | equal"].asof(crash)
        ax.annotate("5 Aug 2024 crash: every\nvariant bottoms here", xy=(crash, y),
                    xytext=(pd.Timestamp("2025-08-15"), -38), fontsize=9, color="#444444",
                    arrowprops=dict(arrowstyle="-", color="#999999", lw=0.8))
    axs[1].legend(loc="lower left", frameon=False, fontsize=9, ncol=3)
    fig.tight_layout()
    fig.savefig(path, dpi=130)
    plt.close(fig)


def _format(xlsx: Path) -> None:
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    wb = load_workbook(xlsx)
    pct = {"CAGR", "Ann. volatility", "Max drawdown", "Worst month", "% of days >10% below peak",
           "Alpha/yr (monthly)", "Turnover per year (one-way)", "Costs per year", "Max single weight",
           "weight", "turnover_one_way", "cost"}
    for ws in wb.worksheets:
        for j, c in enumerate(ws[1], start=1):
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F2937")
            ws.column_dimensions[c.column_letter].width = 40 if j == 1 else 15
            if c.value in pct or ws.title in ("Monthly returns", "Drawdown daily") and j > 1:
                for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    for cell in row:
                        cell.number_format = "0.0%"
        mp._fix_dates(ws)
        ws.freeze_panes = "B2"
    wb.save(xlsx)


if __name__ == "__main__":
    sys.exit(main())
