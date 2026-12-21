#!/usr/bin/env python3
"""Daily US stock screen (value list and early-growth list) built on free, GitHub-hosted data.

Usage:  python screener.py [--out DIR] [--prev previous_screen.xlsx] [--store DIR] [--enrich enrich.csv]
                           [--tickers-out tickers.csv] [--summary summary.md]
Writes: DIR/stock_screen_YYYY-MM-DD.xlsx and prints a summary (both top 10s, changes, warnings).
--store reads fundamentals built locally from SEC data instead of the GitHub mirror.
"""
import argparse, datetime as dt, io, json, os, subprocess, sys, time, urllib.request

try:
    import pandas as pd, numpy as np, pyarrow, openpyxl, xlsxwriter  # noqa: F401
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "--break-system-packages",
                           "pandas", "numpy", "pyarrow", "openpyxl", "xlsxwriter"])
    import pandas as pd, numpy as np, xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

RAW = "https://raw.githubusercontent.com/"
SRC = {
    "gate0": RAW + "imrsrfer/edgar-store/main/store/gate0.csv",        # SEC XBRL metrics per company
    "facts": RAW + "imrsrfer/edgar-store/main/store/facts.parquet",    # SEC XBRL history, all filers
    "lists": [RAW + f"rreichel3/US-Stock-Symbols/main/{x}/{x}_full_tickers.json" for x in ("nasdaq", "nyse", "amex")],
    "closes": RAW + "vickarzz/stock-screener/main/docs/data/us.json",  # optional: latest close, 52-wk range
}

CFG = dict(                      # every threshold lives here
    min_mktcap=50e6,             # data-quality floor only; all caps above this are included
    us_only=True,                # domestic 10-K/10-Q filers listed as United States
    pe_max=20, pfcf_max=20,      # core valuation gate
    growth_cagr=0.15,            # revenue CAGR that unlocks the growth-adjusted gate
    pe_max_growth=30, pfcf_max_growth=30,
    roic_min=0.12, fcf_conv_min=0.80,
    rev_cagr_min=0.08,           # needs 3 years of history; the 5-year figure also counts where it exists
    nd_ebitda_max=3.0, int_burden_max=0.20,   # burden 20% of EBIT ~ interest coverage 5x
    assumed_debt_cost=0.06,      # used only to estimate debt when a filer does not tag it
    share_cagr_max=0.02, sbc_rev_max=0.10,
    share_chain_min_years=2,     # clean year-on-year changes needed to measure share growth when the 5y / 3y figure is missing
    unmeasured_dilution_passes=True,   # share growth still unknown: True = pass with a flag, False = fail the gate
    roic_score_cap=0.40,         # ROIC above this earns no extra score (buybacks shrink equity and inflate it)
    # early-growth list
    g_rev_min=0.15,              # revenue growth, last four quarters and 3-year CAGR where it exists
    g_max_mktcap=10e9,           # early-stage proxy; raise or remove to let large caps in
    g_share_cagr_max=0.05, g_sbc_rev_max=0.20,
    # SIC ranges (inclusive) treated as commodity producers: mining and oil and gas, basic chemicals and plastics,
    # industrial organic and farm chemicals, refining, steel and primary metals
    commodity_sic=((1000, 1499), (2810, 2829), (2860, 2879), (2911, 2911), (3310, 3341)),
    # price target: free cash flow per share grown at pt_growth for pt_years, exit multiple, discounted
    pt_growth=0.15, pt_years=5, pt_discount=0.10, pt_exit_multiple=15,
    max_filing_age_days=460,     # drop filers whose newest numbers are older than ~15 months
    stale_store_days=45,
    stale_price_sessions=1,      # warn when closes are this many trading days behind the last completed session
)


def fetch(url, tries=3):
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "screener"})
            return urllib.request.urlopen(req, timeout=180).read()
        except Exception as e:  # noqa: BLE001
            err = e
            time.sleep(3 * (i + 1))
    raise RuntimeError(f"DOWNLOAD FAILED: {url} ({err})")


def b(s):  # tolerant boolean column
    return s.astype(str).str.lower().eq("true")


def nyse_sessions(start, end):
    """NYSE trading days from start to end, inclusive: weekdays minus the exchange's holidays."""
    from pandas.tseries.holiday import (AbstractHolidayCalendar, GoodFriday, Holiday, USLaborDay, USMartinLutherKingJr,
                                        USMemorialDay, USPresidentsDay, USThanksgivingDay, nearest_workday, sunday_to_monday)

    class NYSE(AbstractHolidayCalendar):
        rules = [Holiday("New Year's Day", month=1, day=1, observance=sunday_to_monday), USMartinLutherKingJr,
                 USPresidentsDay, GoodFriday, USMemorialDay,
                 Holiday("Juneteenth", month=6, day=19, start_date="2022-06-19", observance=nearest_workday),
                 Holiday("Independence Day", month=7, day=4, observance=nearest_workday), USLaborDay, USThanksgivingDay,
                 Holiday("Christmas Day", month=12, day=25, observance=nearest_workday)]

    return pd.bdate_range(start, end).difference(NYSE().holidays(pd.Timestamp(start), pd.Timestamp(end)))


def last_session_before(day):
    """The newest trading day strictly before `day`: the freshest close a run on `day` can expect to find."""
    return nyse_sessions(day - dt.timedelta(days=10), day - dt.timedelta(days=1))[-1].date()


def sessions_behind(price_day, expected):
    """How many trading days `price_day` lags `expected` (0 when it is as new or newer)."""
    return max(0, len(nyse_sessions(price_day, expected)) - 1)


def priced_in_growth(multiple, years, exit_multiple, discount):
    """The price-target formula solved backwards: the yearly growth in earnings power that a given
    price / earnings-power multiple already assumes, for the same years, exit multiple and discount rate."""
    m = np.asarray(multiple, dtype=float)
    lo, hi = np.full(m.shape, 1e-9), np.full(m.shape, 50.0)          # q = (1 + growth) / (1 + discount)
    for _ in range(80):                                               # bisection: the multiple rises with q
        q = (lo + hi) / 2
        flat = q == 1                                                 # growth equal to the discount rate
        run = np.where(flat, years, np.expm1(years * np.log(q)) / np.where(flat, 1, q - 1))   # 1 + q + ... + q^(years-1)
        k = q * run + exit_multiple * q ** years
        hi, lo = np.where(k > m, q, hi), np.where(k > m, lo, q)
    return np.where(m > 0, (lo + hi) / 2 * (1 + discount) - 1, np.nan)


def load_prices(warn):
    frames = []
    for u in SRC["lists"]:
        frames.append(pd.DataFrame(json.loads(fetch(u))))
    n = pd.concat(frames, ignore_index=True)
    n["ticker"] = n["symbol"].str.strip().str.replace("/", "-", regex=False)
    n["px"] = pd.to_numeric(n["lastsale"].str.replace(r"[$,]", "", regex=True), errors="coerce")
    n["mc_listed"] = pd.to_numeric(n["marketCap"], errors="coerce")
    n = n.sort_values("mc_listed", ascending=False).drop_duplicates("ticker")
    n = n[["ticker", "px", "mc_listed", "country", "sector", "industry"]]
    price_date = None
    try:  # optional enrichment: fresher close and 52-week position
        d = json.loads(fetch(SRC["closes"], tries=2))
        v = pd.DataFrame(d["stocks"])[["ticker", "close", "high_52w", "low_52w", "price_date"]].drop_duplicates("ticker")
        v = v.rename(columns={"price_date": "close_date"})
        n = n.merge(v, on="ticker", how="left")
        price_date = v["close_date"].mode().iloc[0]   # date most closes actually carry
    except Exception as e:  # noqa: BLE001
        warn.append(f"Optional close/52-week file unavailable ({e}); using listing-file prices only.")
        n["close"] = np.nan; n["high_52w"] = np.nan; n["low_52w"] = np.nan; n["close_date"] = None
    ok = n["close"].notna() & n["px"].gt(0) & (n["close"] / n["px"]).between(0.5, 2.0)
    n["price"] = np.where(ok, n["close"], n["px"])
    n["price_date"] = n["close_date"].where(ok)   # blank = priced from the listing file, which carries no date
    n["mc_listed"] = np.where(ok, n["mc_listed"] * n["close"] / n["px"], n["mc_listed"])
    n["off_high"] = np.where(n["high_52w"].gt(0), n["price"] / n["high_52w"] - 1, np.nan)
    return n, price_date


def fy_history(facts, ciks):
    """Fiscal-year values per company for the concepts we need, newest filing wins."""
    need = ["net_income", "revenue", "shares_diluted", "ocf", "capex"]
    f = facts[(facts["fiscal_period"] == "FY") & facts["concept"].isin(need) & facts["cik"].isin(ciks)]
    f = f.sort_values("filed").drop_duplicates(["cik", "concept", "fiscal_year"], keep="last")
    return f.set_index(["cik", "concept", "fiscal_year"])["value"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=".")
    ap.add_argument("--prev", default=None)
    ap.add_argument("--store", default=None, help="folder holding gate0.csv and facts.parquet built from SEC data")
    ap.add_argument("--enrich", default=None, help="CSV of extra per-ticker data (analysts, insiders, holders, short interest)")
    ap.add_argument("--tickers-out", default=None, help="write the passing tickers here, for the enrichment step")
    ap.add_argument("--summary", default=None, help="write a short Markdown summary here")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    today = dt.date.today()
    warn = []

    fcols = ["cik", "concept", "fiscal_year", "fiscal_period", "value", "filed"]
    if a.store:
        g = pd.read_csv(os.path.join(a.store, "gate0.csv"), low_memory=False)
        facts = pd.read_parquet(os.path.join(a.store, "facts.parquet"), columns=fcols)
        fund_src = "SEC EDGAR bulk XBRL data, downloaded and built by this job"
    else:
        g = pd.read_csv(io.BytesIO(fetch(SRC["gate0"])), low_memory=False)
        facts = pd.read_parquet(io.BytesIO(fetch(SRC["facts"])), columns=fcols)
        fund_src = "SEC EDGAR XBRL filings via the github.com/imrsrfer/edgar-store mirror"
    px, price_date = load_prices(warn)

    store_date = pd.to_datetime(g["sec_download_date"]).max().date()
    if (today - store_date).days > CFG["stale_store_days"]:
        warn.append(f"Fundamentals store was built {store_date} ({(today - store_date).days} days ago); "
                    "filings since then are missing.")
    if price_date:
        expected = last_session_before(today)
        behind = sessions_behind(dt.date.fromisoformat(price_date), expected)
        if behind >= CFG["stale_price_sessions"]:
            warn.append(f"Closes are dated {price_date}: {behind} trading day{'s' if behind > 1 else ''} behind the last completed "
                        f"session ({expected}). Prices, market caps, targets and the valuation gates are that old.")

    funnel = [("SEC filers with a ticker (financials and REITs already excluded by the source)", g["ticker"].notna().sum())]
    g = g[g["ticker"].notna()].copy()
    g["ticker"] = g["ticker"].str.replace(".", "-", regex=False)
    d = g.merge(px, on="ticker", how="inner")
    funnel.append(("Listed on Nasdaq / NYSE / NYSE American with a price", len(d)))

    if CFG["us_only"]:
        d = d[d["filing_form"].isin(["10-K", "10-Q"]) & d["reporting_currency"].eq("USD")
              & d["country"].fillna("").isin(["United States", ""])]
    funnel.append(("US domestic filers (no ADRs / foreign issuers)", len(d)))

    # ---- pick the freshest income / cash-flow basis: trailing twelve months if sound, else fiscal year
    ttm_ok = ~b(d["ttm_unavailable"]) & ~b(d["ttm_window_misaligned"]) & ~b(d["ttm_suspect"]) & d["ttm_revenue"].notna()
    pick = lambda t, f: np.where(ttm_ok & d[t].notna(), d[t], d[f])  # noqa: E731
    d["rev"], d["ni"], d["oi"] = pick("ttm_revenue", "revenue"), pick("ttm_net_income", "net_income"), pick("ttm_operating_income", "operating_income")
    d["ocf_"], d["capex_"] = pick("ttm_ocf", "ocf"), pick("ttm_capex", "capex")
    d["sbc_"], d["da_"] = pick("ttm_sbc", "sbc"), pick("ttm_dep_amort", "dep_amort")
    d["pretax_"] = pick("ttm_pretax_income", "pretax_income")
    d["as_of"] = pd.to_datetime(np.where(ttm_ok, d["ttm_window_end"], d["period_end"]))
    d["basis"] = np.where(ttm_ok, "TTM", "FY")
    d = d[(pd.Timestamp(today) - d["as_of"]).dt.days <= CFG["max_filing_age_days"]]

    bad = b(d["capex_broken"]) | b(d["net_income_suspect"]) | b(d["shares_scale_suspect"]) | b(d["capex_tag_hold"]) \
        | b(d["revenue_subset_suspect"]) | b(d["fy_flows_stale"]) | d["capex_"].isna() | d["ocf_"].isna()
    d = d[~bad].copy()
    funnel.append(("Current filings and no data-integrity flags on revenue, income, capex or shares", len(d)))

    # ---- balance sheet: latest quarter when available
    lq = lambda q, f: d[q].where(d[q].notna() & ~b(d["latest_q_stale"]), d[f])  # noqa: E731
    d["equity_"], d["cash_"] = lq("latest_q_equity", "equity"), lq("latest_q_cash", "cash").fillna(0)
    debt = lq("latest_q_total_debt", "total_debt")
    d["debt_known"] = debt.notna() & ~b(d["total_debt_partial"])
    # where debt is not fully tagged, estimate it from the interest it implies (conservative backstop)
    implied = ((d["oi"] - d["pretax_"]).clip(lower=0) / CFG["assumed_debt_cost"]).fillna(0)
    d["debt_"] = np.where(d["debt_known"], debt, np.fmax(debt.fillna(0), implied))
    # no usable debt tag and no interest showing below operating income: debt is unknown, and counted as none
    d["debt_blind"] = ~d["debt_known"] & ~(d["debt_"] > 0)

    # ---- market value (larger of exchange-reported cap and price x diluted shares, to avoid false cheapness)
    sh = d["latest_q_shares_diluted"].fillna(d["shares_diluted"])
    mc_calc = d["price"] * sh
    d["mktcap"] = np.fmax(d["mc_listed"], mc_calc)
    d["mc_gap"] = (d["mc_listed"] / mc_calc - 1).abs() > 0.30
    d = d[d["mktcap"] >= CFG["min_mktcap"]].copy()
    funnel.append((f"Market cap at least ${CFG['min_mktcap'] / 1e6:.0f}M", len(d)))

    # ---- metrics
    d["fcf"] = d["ocf_"] - d["capex_"]
    d["fcf_sbc"] = d["fcf"] - d["sbc_"].fillna(0)
    d["pe"] = np.where(d["ni"] > 0, d["mktcap"] / d["ni"], np.nan)
    d["pfcf"] = np.where(d["fcf"] > 0, d["mktcap"] / d["fcf"], np.nan)
    d["fcf_yield_sbc"] = d["fcf_sbc"] / d["mktcap"]
    ev = d["mktcap"] + d["debt_"] - d["cash_"]
    d["ev_ebit"] = np.where(d["oi"] > 0, ev / d["oi"], np.nan)
    tax = d["effective_tax"].clip(0, 0.35).fillna(0.21)
    cap = d["equity_"] + d["debt_"]
    d["roic"] = np.where(cap > 0, d["oi"] * (1 - tax) / cap, np.nan)
    d["fcf_conv"] = np.where(d["ni"] > 0, d["fcf"] / d["ni"], np.nan)
    d["op_margin"] = d["oi"] / d["rev"]
    ebitda = d["oi"] + d["da_"].fillna(0)
    d["nd_ebitda"] = np.where(ebitda > 0, (d["debt_"] - d["cash_"]) / ebitda, np.nan)
    d["int_burden"] = np.where(d["oi"] > 0, ((d["oi"] - d["pretax_"]) / d["oi"]).clip(lower=0), np.nan)
    d["sbc_rev"] = d["sbc_"].fillna(0) / d["rev"]
    q = d[[f"revenue_growth_yoy_q{i}" for i in (1, 2, 3, 4)]]
    d["rev_recent"] = q.mean(axis=1)

    h = fy_history(facts, set(d["cik"]))
    def at(concept, back):
        idx = pd.MultiIndex.from_arrays([d["cik"], [concept] * len(d), d["latest_fiscal_year"] - back])
        return pd.Series(h.reindex(idx).to_numpy(), index=d.index)
    # three years of history are required; five-year figures are applied as well wherever they exist
    d["rev_g"] = d[["revenue_cagr_3y", "revenue_cagr_5y"]].min(axis=1).where(d["revenue_cagr_3y"].notna())
    d["hist"] = np.where(d["revenue_cagr_5y"].notna(), "5y", np.where(d["revenue_cagr_3y"].notna(), "3y", "<3y"))
    ni0, ni3, ni5 = at("net_income", 0), at("net_income", 3), at("net_income", 5)
    d["ni_cagr"] = np.where((ni0 > 0) & (ni5 > 0), (ni0 / ni5) ** 0.2 - 1,
                            np.where(ni5.isna() & (ni0 > 0) & (ni3 > 0), (ni0 / ni3) ** (1 / 3) - 1, np.nan))
    d["ni_up"] = (ni0 > ni3) & ~(ni0 <= ni5)
    fcf0, fcf3, fcf5 = (at("ocf", k) - at("capex", k) for k in (0, 3, 5))
    up3 = np.where(d["fcf_per_share_cagr_3y"].notna(), d["fcf_per_share_cagr_3y"] > 0, fcf0 > fcf3)
    down5 = np.where(d["fcf_per_share_cagr_5y"].notna(), d["fcf_per_share_cagr_5y"] <= 0, fcf0 <= fcf5)
    d["fcf_up"] = up3 & ~down5
    d["fcf_ps_cagr"] = d["fcf_per_share_cagr_5y"].fillna(d["fcf_per_share_cagr_3y"])
    d["rev_recent"] = d["rev_recent"].fillna(at("revenue", 0) / at("revenue", 1) - 1)
    d["rev_accel"] = d["rev_recent"] - d["rev_g"]
    s0, s5 = at("shares_diluted", 0), at("shares_diluted", 5)
    split = b(d["shares_history_scale_break"]) | b(d["dilution_share_scale_break"]) | b(d["shares_split_basis_break"])
    d["share_cagr"] = np.where(~split & (s0 > 0) & (s5 > 0), (s0 / s5) ** 0.2 - 1, d["dilution_cagr_3y"])
    d.loc[split & d["dilution_cagr_3y"].isna(), "share_cagr"] = np.nan
    # Where that leaves no figure (a split, or a year filed in thousands instead of units), chain the year-on-year
    # changes that are clean. A jump of 1.5x or more in either direction (a split, an IPO conversion, a units slip)
    # is a break in the series, not dilution.
    sy = [at("shares_diluted", k) for k in range(6)]
    yoy = pd.concat([(sy[k] / sy[k + 1]).where((sy[k] > 0) & (sy[k + 1] > 0)) for k in range(5)], axis=1)
    yoy = yoy.where((yoy > 2 / 3) & (yoy < 1.5))
    clean = yoy.notna().sum(axis=1)
    chained = (np.exp(np.log(yoy).mean(axis=1)) - 1).where(clean >= CFG["share_chain_min_years"])
    d["share_basis"] = np.where(d["share_cagr"].notna(), "reported", np.where(chained.notna(), "chained", "none"))
    d["share_cagr"] = d["share_cagr"].fillna(chained)
    d["share_chg_1y"] = yoy.iloc[:, 0] - 1

    # ---- extra fields for the growth list and the price target
    d["g_growth"] = d[["rev_recent", "revenue_cagr_3y"]].min(axis=1).where(d["rev_recent"].notna())
    d["g_accel"] = d["rev_recent"] - d["revenue_cagr_3y"]
    d["margin_gain"] = d["op_margin"] - d["operating_margin_2y_ago"]
    # earnings power: the lower of free cash flow after stock comp and net income, so that one-off
    # working-capital inflows or non-cash gains cannot inflate the price target
    d["ep"] = np.fmin(d["fcf_sbc"], d["ni"])
    d["ep_margin"] = d["ep"] / d["rev"]
    d["p_ep_growth"] = np.where((d["ep"] > 0) & (d["g_growth"] > 0), d["mktcap"] / d["ep"] / (100 * d["g_growth"]), np.nan)
    d["ep_ps"] = d["ep"] * d["price"] / d["mktcap"]
    sic = pd.to_numeric(d["sic"], errors="coerce")
    d["commodity"] = np.logical_or.reduce([sic.between(lo, hi) for lo, hi in CFG["commodity_sic"]])
    g_, r_, n_, m_ = CFG["pt_growth"], CFG["pt_discount"], CFG["pt_years"], CFG["pt_exit_multiple"]
    qr = (1 + g_) / (1 + r_)
    K = n_ + m_ if g_ == r_ else qr * (1 - qr ** n_) / (1 - qr) + m_ * qr ** n_
    d["target"] = (d["ep_ps"] * K).clip(lower=0)
    d["upside"] = d["target"] / d["price"] - 1
    # the same formula run backwards: the growth today's price already assumes, to set against the company's own
    d["implied_g"] = priced_in_growth((d["price"] / d["ep_ps"]).where(d["ep_ps"] > 0), n_, m_, r_)
    dil_ok = lambda cap: (d["share_cagr"] <= cap) | (d["share_cagr"].isna() & CFG["unmeasured_dilution_passes"])  # noqa: E731

    def screen(gates):
        keep, fun = pd.Series(True, index=d.index), []
        for name, m in gates.items():
            keep &= pd.Series(m, index=d.index).fillna(False).astype(bool)
            fun.append((name, int(keep.sum())))
        p = d[keep].copy()
        fl = pd.Series("", index=p.index)
        undated = p["price_date"].isna()
        older = (p["price_date"].fillna("9999") < price_date) if price_date else pd.Series(False, index=p.index)
        for cond, text in ((~p["debt_known"] & ~p["debt_blind"], "debt estimated from interest"),
                           (p["debt_blind"], "debt not tagged, counted as none"),
                           (p["share_basis"].eq("chained"), "share growth from clean years only"),
                           (p["share_cagr"].isna(), "share count growth not measured"),
                           (b(p["fail_ni_over_oi"]), "net income above operating income"),
                           (p["mc_gap"], "market cap sources disagree"),
                           (b(p["capex_suspect"]), "capex looks low"),
                           (p["basis"].eq("FY"), "fiscal-year figures"),
                           (undated & bool(price_date), "price from listing file, undated"),
                           (older, "close older than the rest")):
            fl = fl.where(~cond, fl + text + "; ")
        p["flags"] = fl.str.rstrip("; ")
        return p, fun

    def finish(p):
        p = p.sort_values("score", ascending=False).reset_index(drop=True)
        p["rank"] = p.index + 1
        return p

    # ---- value list
    growthy = d["rev_g"] >= CFG["growth_cagr"]
    core = (d["pe"] <= CFG["pe_max"]) & (d["pfcf"] <= CFG["pfcf_max"])
    adj = growthy & (d["pe"] <= CFG["pe_max_growth"]) & (d["pfcf"] <= CFG["pfcf_max_growth"])
    v, v_fun = screen({
        "Profitable, positive free cash flow, and net income not above operating income (no one-off gains)":
            (d["ni"] > 0) & (d["fcf"] > 0) & ~b(d["fail_ni_over_oi"]),
        f"Valuation: P/E and P/FCF <= {CFG['pe_max']} (or <= {CFG['pe_max_growth']} if revenue CAGR >= {CFG['growth_cagr']:.0%})": core | adj,
        f"Revenue CAGR >= {CFG['rev_cagr_min']:.0%} over 3 years, and over 5 where there is history": d["rev_g"] >= CFG["rev_cagr_min"],
        "Net income and free cash flow per share above 3 years ago, and 5 where there is history": d["ni_up"] & d["fcf_up"].astype(bool),
        f"ROIC >= {CFG['roic_min']:.0%}": d["roic"] >= CFG["roic_min"],
        f"FCF conversion (FCF / net income) >= {CFG['fcf_conv_min']:.0%}": d["fcf_conv"] >= CFG["fcf_conv_min"],
        f"Leverage: interest burden <= {CFG['int_burden_max']:.0%} of EBIT, and net debt / EBITDA <= {CFG['nd_ebitda_max']:.0f}x":
            (d["nd_ebitda"] <= CFG["nd_ebitda_max"]) & ((d["int_burden"] <= CFG["int_burden_max"])
                                                        | (d["int_burden"].isna() & d["debt_known"] & (d["oi"] > 0))),
        f"Share count growth <= {CFG['share_cagr_max']:.0%} a year and stock comp <= {CFG['sbc_rev_max']:.0%} of revenue":
            dil_ok(CFG["share_cagr_max"]) & (d["sbc_rev"] <= CFG["sbc_rev_max"]),
    })
    v["tier"] = np.where(core.reindex(v.index), "Core", "Growth-adjusted")
    v["own_g"] = v["rev_g"]                                     # the growth the value gate itself relies on
    v["roic_s"] = v["roic"].clip(upper=CFG["roic_score_cap"])
    rk = lambda p, c, hi=True: p[c].rank(pct=True, ascending=hi).fillna(0.5)  # noqa: E731
    v["score"] = 100 * (0.30 * (2 * rk(v, "roic_s") + rk(v, "operating_margin_delta") + rk(v, "fcf_conv")) / 4
                        + 0.30 * (2 * rk(v, "rev_g") + 2 * rk(v, "rev_accel") + rk(v, "fcf_ps_cagr") + rk(v, "ni_cagr")) / 6
                        + 0.25 * (4 * rk(v, "pfcf", False) + 3 * rk(v, "pe", False) + 3 * rk(v, "fcf_yield_sbc")) / 10
                        + 0.15 * (rk(v, "int_burden", False) + rk(v, "share_cagr", False) + rk(v, "sbc_rev", False)) / 3)
    v = finish(v)

    # ---- early-growth list
    gr, g_fun = screen({
        f"Market cap at most ${CFG['g_max_mktcap'] / 1e9:.0f}B (early-stage proxy)": d["mktcap"] <= CFG["g_max_mktcap"],
        f"Revenue growth >= {CFG['g_rev_min']:.0%} over the last four quarters, and over 3 years where there is history":
            d["g_growth"] >= CFG["g_rev_min"],
        "Not a commodity producer (mining, oil and gas, refining, basic chemicals, primary metals), where growth follows "
        "commodity prices": ~d["commodity"],
        "Operating margin positive and higher than two years ago": (d["op_margin"] > 0) & (d["margin_gain"] > 0),
        "Positive net income and positive free cash flow after counting stock comp as a cost": d["ep"] > 0,
        f"Net cash, or net debt / EBITDA <= {CFG['nd_ebitda_max']:.0f}x":
            ((d["debt_"] - d["cash_"]) <= 0) | (d["nd_ebitda"] <= CFG["nd_ebitda_max"]),
        f"Share count growth <= {CFG['g_share_cagr_max']:.0%} a year and stock comp <= {CFG['g_sbc_rev_max']:.0%} of revenue":
            dil_ok(CFG["g_share_cagr_max"]) & (d["sbc_rev"] <= CFG["g_sbc_rev_max"]),
    })
    gr["own_g"] = gr["g_growth"]                                # the growth the early-growth gate itself relies on
    gr["roic_s"] = gr["roic"].clip(upper=CFG["roic_score_cap"])
    gr["score"] = 100 * (0.40 * (2 * rk(gr, "rev_recent") + rk(gr, "revenue_cagr_3y") + rk(gr, "g_accel")) / 4
                         + 0.30 * (2 * rk(gr, "margin_gain") + rk(gr, "ep_margin") + rk(gr, "roic_s")) / 4
                         + 0.20 * rk(gr, "p_ep_growth", False)
                         + 0.10 * (rk(gr, "share_cagr", False) + rk(gr, "sbc_rev", False)) / 2)
    gr = finish(gr)

    if a.tickers_out:
        pd.concat([v.assign(list="value"), gr.assign(list="growth")])[["ticker", "list"]].to_csv(a.tickers_out, index=False)

    # ---- optional extra data per ticker (information only, not part of the gates or the score)
    extra_cols = []
    if a.enrich:
        try:
            e = pd.read_csv(a.enrich)
            if e.empty or "ticker" not in e:
                raise ValueError("file has no rows")
            num = ["analysts", "target_consensus", "insider_buys_6m", "insider_sells_6m", "inst_shares_listed",
                   "short_position", "days_to_cover"]
            for c in num:
                e[c] = pd.to_numeric(e[c], errors="coerce") if c in e else np.nan
            e = e.drop_duplicates("ticker")[["ticker"] + num]
            for name in ("v", "gr"):
                p = (v if name == "v" else gr).merge(e, on="ticker", how="left")
                shares = p["mktcap"] / p["price"]
                p["inst_pct"] = (p["inst_shares_listed"] / shares).clip(upper=1.5)
                p["short_pct"] = p["short_position"] / shares
                if name == "v": v = p
                else: gr = p
            extra_cols = [("Analysts", "analysts", "0", 8), ("Analyst target ($)", "target_consensus", "#,##0.00", 10),
                          ("Insider buys 6m", "insider_buys_6m", "0", 8), ("Insider sells 6m", "insider_sells_6m", "0", 8),
                          ("Inst. ownership (listed holders)", "inst_pct", "0.0%", 11), ("Short % of shares", "short_pct", "0.0%", 9),
                          ("Days to cover", "days_to_cover", "0.0", 8)]
            passing = pd.concat([v["ticker"], gr["ticker"]]).drop_duplicates()
            got = int(passing.isin(e.loc[e[num].notna().any(axis=1), "ticker"]).sum())
            if got < len(passing):
                warn.append(f"Extra data (analysts, insiders, holders, short interest) was collected for {got} of {len(passing)} "
                            "passing stocks; the rest are blank.")
        except Exception as ex:  # noqa: BLE001
            warn.append(f"Extra data (analysts, insiders, holders, short interest) unavailable this run ({ex}).")

    # ---- column layouts: (header, field, number format, width); TARGET, UPSIDE and IMPLIED are live formulas
    lead = [("Rank", "rank", "0", 6), ("Ticker", "ticker", "@", 8), ("Company", "company_name", "@", 30),
            ("Industry (SEC)", "sic_description", "@", 30), ("Score", "score", "0.0", 7)]
    px_cols = [("Price ($)", "price", "#,##0.00", 10), ("Price date", "price_date", "@", 11),
               ("Price target ($)", "TARGET", "#,##0.00", 11), ("Upside to target", "UPSIDE", "0%", 9),
               ("Growth priced in", "IMPLIED", "0.0%", 9), ("Own revenue growth", "own_g", "0.0%", 9),
               ("Earnings power/share ($)", "ep_ps", "#,##0.00", 11), ("Mkt cap ($M)", "mktcap", "#,##0", 12)]
    end = [("vs 52-wk high", "off_high", "0.0%", 9), ("Revenue ($M)", "rev", "#,##0", 12), ("Net income ($M)", "ni", "#,##0", 12),
           ("FCF ($M)", "fcf", "#,##0", 12), ("Basis", "basis", "@", 6), ("Financials as of", "as_of", "@", 12), ("Flags", "flags", "@", 44)]
    v_cols = lead + [("Tier", "tier", "@", 14)] + px_cols + [
        ("P/E", "pe", "0.0x", 7), ("P/FCF", "pfcf", "0.0x", 7), ("EV/EBIT", "ev_ebit", "0.0x", 8),
        ("FCF yield after SBC", "fcf_yield_sbc", "0.0%", 10), ("ROIC", "roic", "0.0%", 8), ("Op margin", "op_margin", "0.0%", 9),
        ("Op margin chg 5y", "operating_margin_delta", "0.0%", 10), ("FCF / net income", "fcf_conv", "0.00", 9),
        ("Rev CAGR 3y", "revenue_cagr_3y", "0.0%", 9), ("Rev CAGR 5y", "revenue_cagr_5y", "0.0%", 9),
        ("Rev growth recent", "rev_recent", "0.0%", 9), ("Rev acceleration", "rev_accel", "0.0%", 10),
        ("NI CAGR", "ni_cagr", "0.0%", 9), ("FCF/share CAGR", "fcf_ps_cagr", "0.0%", 10), ("History", "hist", "@", 7),
        ("Share count CAGR", "share_cagr", "0.0%", 9), ("Share count chg 1y", "share_chg_1y", "0.0%", 9),
        ("SBC % revenue", "sbc_rev", "0.0%", 9),
        ("Net debt / EBITDA", "nd_ebitda", "0.0x", 9), ("Interest burden", "int_burden", "0.0%", 9)] + extra_cols + end
    g_cols = lead + [("History", "hist", "@", 7)] + px_cols + [
        ("Rev growth recent", "rev_recent", "0.0%", 9), ("Rev CAGR 3y", "revenue_cagr_3y", "0.0%", 9),
        ("Op margin", "op_margin", "0.0%", 9), ("Op margin gain 2y", "margin_gain", "0.0%", 10),
        ("Earnings-power margin", "ep_margin", "0.0%", 10), ("ROIC", "roic", "0.0%", 8),
        ("P/FCF", "pfcf", "0.0x", 7), ("P/E", "pe", "0.0x", 7), ("Price / earnings power per pt of growth", "p_ep_growth", "0.00", 12),
        ("SBC % revenue", "sbc_rev", "0.0%", 9), ("Share count CAGR", "share_cagr", "0.0%", 9),
        ("Share count chg 1y", "share_chg_1y", "0.0%", 9),
        ("Net debt / EBITDA", "nd_ebitda", "0.0x", 9)] + extra_cols + end
    for p in (v, gr):
        for c in ("mktcap", "rev", "ni", "fcf"):
            p[c] = p[c] / 1e6
        p["as_of"] = pd.to_datetime(p["as_of"]).dt.strftime("%Y-%m-%d")
        p["price_date"] = p["price_date"].astype(object).where(p["price_date"].notna(), None)
    for label, p in (("value", v), ("growth", gr)):                 # say which passers are priced off older data
        stale = p[p["flags"].str.contains("price from listing file|close older than the rest")]
        if len(stale):
            warn.append(f"{len(stale)} of {len(p)} {label} passers carry an older or undated price: "
                        + ", ".join(stale["ticker"].head(12)) + (" ..." if len(stale) > 12 else "") + ".")

    # ---- changes vs previous run
    changes = {}
    if a.prev:
        try:
            old = pd.read_excel(a.prev, sheet_name=None)
            for label, key, cur in (("value", "Value passers", v), ("growth", "Growth passers", gr)):
                o = old.get(key, old.get("All passers") if label == "value" else None)
                if o is None:
                    changes[label] = "no earlier list to compare with"
                    continue
                o, n2 = list(o["Ticker"]), list(cur["ticker"])
                changes[label] = dict(added=sorted(set(n2) - set(o)), dropped=sorted(set(o) - set(n2)),
                                      new_in_top10=sorted(set(n2[:10]) - set(o[:10])), left_top10=sorted(set(o[:10]) - set(n2[:10])))
        except Exception as e:  # noqa: BLE001
            warn.append(f"Could not read previous run for comparison ({e}).")

    # ---- workbook (formulas are written with their computed values so any viewer shows them)
    path = f"{a.out}/stock_screen_{today.isoformat()}.xlsx"
    wb = xlsxwriter.Workbook(path)
    F = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 10, **k})  # noqa: E731
    f_txt, f_bold, f_wrap = F(), F(bold=True), F(text_wrap=True, valign="top")
    f_head = F(bold=True, font_color="#FFFFFF", bg_color="#1F3864", text_wrap=True, align="center", valign="vcenter")
    f_in = lambda nf: F(font_color="#0000FF", bg_color="#FFFF00", num_format=nf, border=1)  # noqa: E731
    GREEN, RED = dict(bg_color="#C6EFCE", font_color="#006100"), dict(bg_color="#FFC7CE", font_color="#9C0006")
    cf_green, cf_red = wb.add_format(GREEN), wb.add_format(RED)
    fmts = {}
    def fmt(nf, color=None):
        if (nf, color) not in fmts:
            fmts[(nf, color)] = F(num_format=nf, **({} if color is None else GREEN if color == "g" else RED))
        return fmts[(nf, color)]
    val = lambda x: None if (isinstance(x, float) and not np.isfinite(x)) else x  # noqa: E731
    tone = lambda price, target: "g" if price < target else "r"                   # noqa: E731

    top = wb.add_worksheet("Top 10")
    KCELL, NCELL, RCELL, MCELL = "'Top 10'!$D$9", "'Top 10'!$D$6", "'Top 10'!$D$7", "'Top 10'!$D$8"
    num = lambda x: isinstance(x, (int, float, np.integer, np.floating)) and np.isfinite(x)  # noqa: E731
    g_tone = lambda row: None if not (num(row["implied_g"]) and num(row["own_g"])) else "g" if row["implied_g"] < row["own_g"] else "r"  # noqa: E731

    def passers_sheet(name, p, cols):
        ws = wb.add_worksheet(name)
        idx = {f: j for j, (_, f, _, _) in enumerate(cols)}
        cp, ct, cf_, ci, co = (xl_col_to_name(idx[k]) for k in ("price", "TARGET", "ep_ps", "IMPLIED", "own_g"))
        for j, (h, _, _, w) in enumerate(cols):
            ws.write(0, j, h, f_head)
            ws.set_column(j, j, w + 2)
        for i, r in enumerate(p.itertuples(index=False), 1):
            row = r._asdict()
            for j, (_, f, nf, _) in enumerate(cols):
                if f == "TARGET":
                    ws.write_formula(i, j, f"=MAX(0,{cf_}{i + 1}*{KCELL})", fmt(nf, tone(row["price"], row["target"])), row["target"])
                elif f == "UPSIDE":
                    ws.write_formula(i, j, f"={ct}{i + 1}/{cp}{i + 1}-1", fmt(nf), row["upside"])
                elif f == "IMPLIED":
                    if not num(row["implied_g"]):
                        ws.write_blank(i, j, None, fmt(nf))
                        continue
                    # RATE finds the discount rate at which the earnings-power stream is worth today's price;
                    # dividing the model's discount rate by it gives the growth the price assumes
                    guess = (1 + r_) / (1 + row["implied_g"]) - 1
                    ws.write_formula(i, j, f'=IFERROR((1+{RCELL})/(1+RATE({NCELL},{cf_}{i + 1},-{cp}{i + 1},'
                                           f'{MCELL}*{cf_}{i + 1},0,{guess:.4f}))-1,"")', fmt(nf, g_tone(row)), row["implied_g"])
                elif val(row[f]) is None:
                    ws.write_blank(i, j, None, fmt(nf))
                else:
                    ws.write(i, j, val(row[f]), fmt(nf))
        n = len(p)
        if n:
            rng = dict(first_row=1, first_col=idx["TARGET"], last_row=n, last_col=idx["TARGET"])
            ws.conditional_format(*rng.values(), {"type": "formula", "criteria": f"=${cp}2<${ct}2", "format": cf_green})
            ws.conditional_format(*rng.values(), {"type": "formula", "criteria": f"=${cp}2>=${ct}2", "format": cf_red})
            rng = dict(first_row=1, first_col=idx["IMPLIED"], last_row=n, last_col=idx["IMPLIED"])
            both = f'AND(ISNUMBER(${ci}2),ISNUMBER(${co}2)'
            ws.conditional_format(*rng.values(), {"type": "formula", "criteria": f"={both},${ci}2<${co}2)", "format": cf_green})
            ws.conditional_format(*rng.values(), {"type": "formula", "criteria": f"={both},${ci}2>=${co}2)", "format": cf_red})
        ws.set_row(0, 32)
        ws.freeze_panes(1, 3)
        ws.autofilter(0, 0, max(n, 1), len(cols) - 1)
        return xl_col_to_name(idx["TARGET"]), xl_col_to_name(idx["IMPLIED"])

    v_tcol, v_icol = passers_sheet("Value passers", v, v_cols)
    g_tcol, g_icol = passers_sheet("Growth passers", gr, g_cols)

    # Top 10 sheet: assumptions, then the two lists side by side
    top.set_column("A:A", 6); top.set_column("B:B", 9); top.set_column("C:C", 30); top.set_column("D:H", 12)
    top.set_column("I:I", 3); top.set_column("J:J", 9); top.set_column("K:K", 30); top.set_column("L:P", 12)
    top.write("A1", f"Stock screen {today.isoformat()}", F(bold=True, font_size=14))
    top.write("A2", "Top scorers against each set of criteria, not recommendations.", f_txt)
    top.write("A3", f"Closes dated {price_date or 'n/a'}; fundamentals built {store_date}.", f_txt)
    top.write("A4", "Price target assumptions (edit the yellow cells; targets and colours update)", f_bold)
    for xr, (label, value, nf) in enumerate((("Growth per year", g_, "0%"), ("Years of growth", n_, "0"),
                                             ("Discount rate", r_, "0%"), ("Exit multiple", m_, "0.0x")), 5):
        top.write(f"A{xr}", label, f_txt)
        top.write(f"D{xr}", value, f_in(nf))
    top.write("A9", "Price target = earnings power per share x", f_txt)
    top.write_formula("D9", "=IF(D5=D7,D6+D8,((1+D5)/(1+D7))*(1-((1+D5)/(1+D7))^D6)/(1-((1+D5)/(1+D7)))+D8*((1+D5)/(1+D7))^D6)",
                      F(num_format="0.0x", bold=True, border=1), K)
    top.write("A10", "Target: green = price below target, red = above (same growth rate for every company). "
                     "Earnings power = lower of free cash flow after stock comp and net income.", f_txt)
    top.write("A11", "Growth priced in = the growth today's price already assumes. "
                     "Green = below the company's own revenue growth, red = above.", f_txt)
    top.merge_range("A12:H12", "TOP 10 VALUE", f_head)
    top.merge_range("J12:P12", "TOP 10 EARLY GROWTH", f_head)
    heads = ("Ticker", "Company", "Price ($)", "Price target ($)", "Upside", "Growth priced in", "Own revenue growth")
    for j, h in enumerate(("Rank",) + heads):
        top.write(12, j, h, f_head)
    for j, h in enumerate(heads, 9):
        top.write(12, j, h, f_head)
    for i in range(10):
        r0 = 13 + i                       # zero-based row; Excel row is r0 + 1
        top.write(r0, 0, i + 1, F(num_format="0", align="center"))
        for p, c0, sheet, tcol, icol in ((v, 1, "Value passers", v_tcol, v_icol), (gr, 9, "Growth passers", g_tcol, g_icol)):
            if i >= len(p):
                continue
            row = p.iloc[i]
            top.write(r0, c0, row["ticker"], f_txt)
            top.write(r0, c0 + 1, row["company_name"], f_txt)
            top.write(r0, c0 + 2, row["price"], fmt("#,##0.00"))
            top.write_formula(r0, c0 + 3, f"='{sheet}'!{tcol}{i + 2}", fmt("#,##0.00", tone(row["price"], row["target"])), row["target"])
            pc, tc = xl_rowcol_to_cell(r0, c0 + 2), xl_rowcol_to_cell(r0, c0 + 3)
            top.write_formula(r0, c0 + 4, f"={tc}/{pc}-1", fmt("0%"), row["upside"])
            if num(row["implied_g"]):
                top.write_formula(r0, c0 + 5, f"='{sheet}'!{icol}{i + 2}", fmt("0.0%", g_tone(row)), row["implied_g"])
            if num(row["own_g"]):
                top.write(r0, c0 + 6, row["own_g"], fmt("0.0%"))
    for c0 in (1, 9):
        pc, tc, ic, oc = (xl_col_to_name(c0 + k) for k in (2, 3, 5, 6))
        top.conditional_format(13, c0 + 3, 22, c0 + 3, {"type": "formula", "criteria": f"=AND(${tc}14<>\"\",${pc}14<${tc}14)", "format": cf_green})
        top.conditional_format(13, c0 + 3, 22, c0 + 3, {"type": "formula", "criteria": f"=AND(${tc}14<>\"\",${pc}14>=${tc}14)", "format": cf_red})
        both = f"AND(ISNUMBER(${ic}14),ISNUMBER(${oc}14)"
        top.conditional_format(13, c0 + 5, 22, c0 + 5, {"type": "formula", "criteria": f"={both},${ic}14<${oc}14)", "format": cf_green})
        top.conditional_format(13, c0 + 5, 22, c0 + 5, {"type": "formula", "criteria": f"={both},${ic}14>=${oc}14)", "format": cf_red})
    top.set_row(12, 30)

    ws = wb.add_worksheet("Criteria and sources")
    ws.set_column("A:A", 78); ws.set_column("B:B", 95)
    rows = [("WHAT THIS IS", "Stocks passing every gate of each list, ranked by score. A research shortlist, not a recommendation."), ("", ""),
            ("STARTING UNIVERSE: companies remaining after each step", "Count")] + funnel
    rows += [("", ""), ("VALUE LIST: companies remaining after each gate", "Count")] + v_fun
    rows += [("", ""), ("EARLY-GROWTH LIST: companies remaining after each gate", "Count")] + g_fun
    rows += [("", ""), ("VALUE SCORE (percentile rank within the passing set)", "Weight"),
             (f"Quality: ROIC (double weight, counted up to {CFG['roic_score_cap']:.0%}), 5y operating-margin change, FCF conversion", "30%"),
             ("Growth: revenue CAGR (lower of 3y and 5y) and revenue acceleration (double weight), FCF/share and net income CAGR", "30%"),
             ("Value: P/FCF, P/E, FCF yield after stock comp", "25%"),
             ("Health: interest burden, share count growth, stock comp as % of revenue", "15%"),
             ("", ""), ("EARLY-GROWTH SCORE (percentile rank within the passing set)", "Weight"),
             ("Growth: recent revenue growth (double weight), 3y revenue CAGR, acceleration", "40%"),
             (f"Margins: operating-margin gain over two years (double weight), earnings-power margin, ROIC (counted up to {CFG['roic_score_cap']:.0%})", "30%"),
             ("Price for growth: price / earnings power per point of revenue growth (lower is better)", "20%"),
             ("Health: share count growth, stock comp as % of revenue", "10%"),
             ("", ""), ("PRICE TARGET", ""),
             ("Method", f"Earnings power per share grows {g_:.0%} a year for {n_} years, is valued at {m_}x in the final year, and everything "
                        f"is discounted at {r_:.0%}. That equals {K:.1f}x today's earnings power per share. Assumptions are editable on the Top 10 sheet"),
             ("Earnings power", "The lower of free cash flow after stock comp and net income, so one-off working-capital inflows or non-cash gains do not inflate the target"),
             ("Caution", "The same growth rate is applied to every company whatever its own growth, so the target is a yardstick, not a forecast"),
             ("Growth priced in", "The same formula solved backwards: the yearly growth in earnings power that today's price already assumes, "
                                  "for the same years, exit multiple and discount rate. It does not use the growth assumption above"),
             ("Own revenue growth", "Value list: the lower of the 3-year and 5-year revenue CAGR. Early-growth list: the lower of recent growth and "
                                    "the 3-year CAGR. Growth priced in is green when it is below this and red when above. Revenue growth is not "
                                    "earnings growth, so read the pair as a yardstick too"),
             ("", ""), ("DEFINITIONS", ""),
             ("Basis", "TTM = trailing twelve months from the latest 10-Q; FY = latest fiscal year where a sound TTM could not be built"),
             ("FCF", "Operating cash flow minus capital expenditure"),
             ("ROIC", "Operating income x (1 - tax rate, capped 0-35%) / (equity + debt). Cash is not netted off, which is conservative"),
             ("Interest burden", "(Operating income - pretax income) / operating income; 20% is roughly 5x interest coverage. Where pretax income is not tagged, the leverage gate rests on reported net debt / EBITDA alone"),
             ("Debt", f"As reported in SEC filings. Where a filer does not tag total debt, it is estimated as (operating income - pretax income) / {CFG['assumed_debt_cost']:.0%} and the row is flagged. "
                      "Where that estimate is zero as well (interest income hides the interest paid), the row is flagged 'debt not tagged, counted as none': its leverage is unknown, not clean"),
             ("Share count CAGR", "5-year, or the source's 3-year figure. Where a split or a year filed in thousands breaks the series, the clean year-on-year "
                                  f"changes are chained instead (at least {CFG['share_chain_min_years']} needed) and the row is flagged. Companies that turn profitable show a one-off jump, "
                                  "because diluted share counts leave options out in loss years. "
                                  + ("If it still cannot be measured the row passes the gate with a flag" if CFG["unmeasured_dilution_passes"]
                                     else "If it still cannot be measured the row fails the gate")),
             ("Price date", "The date of each stock's own close. Blank = priced from the listing file, which carries no date"),
             ("History", "5y, 3y or <3y of fiscal-year filings. The value list needs 3 years; 5-year tests also apply where the history exists"),
             ("Revenue CAGR gate (value)", "Uses the lower of the 3-year and 5-year CAGR, so a rebound from a weak 2020-21 base does not count as growth"),
             ("NI CAGR, FCF/share CAGR", "5-year where available, otherwise 3-year (see History). FCF/share is after stock comp"),
             ("Rev growth recent", "Average year-over-year revenue growth of the last four quarters"),
             ("Rev acceleration", "Recent revenue growth minus the lower of the 3y and 5y revenue CAGR"),
             ("Mkt cap", "Larger of the exchange-reported market cap and price x diluted shares"),
             ("Tier", "Core = P/E and P/FCF both within the core limit; Growth-adjusted = passed on the higher limit for fast growers"),
             ("", ""), ("SOURCES (all free, read from GitHub)", ""),
             ("Fundamentals", f"{fund_src}, dated {store_date}"),
             ("Prices and market cap", "Nasdaq listing data via github.com/rreichel3/US-Stock-Symbols (no date in the file)"),
             ("Latest close, 52-week range", f"github.com/vickarzz/stock-screener, closes dated {price_date or 'unavailable'}"),
             ("Analysts, insiders, holders, short interest", "Nasdaq, read through OpenBB for the passing stocks only. Information only: not used in the gates or the score. "
              "Institutional ownership counts only the holders Nasdaq lists" if extra_cols else "Not collected this run"),
             ("", ""), ("NOT COVERED", "Gross margin, banks, insurers, REITs, OTC stocks, foreign issuers"),
             ("", ""), ("WARNINGS THIS RUN", "; ".join(warn) or "None")]
    ws.write(0, 0, f"Stock screen {today.isoformat()}", F(bold=True, font_size=14))
    for i, (x, y) in enumerate(rows, 2):
        head_row = isinstance(x, str) and x[:4].isupper() and len(x) > 3
        ws.write(i, 0, x, F(bold=True, text_wrap=True, valign="top") if head_row else f_wrap)
        ws.write(i, 1, int(y) if isinstance(y, (int, np.integer)) else y, f_wrap)
    wb.close()

    if a.summary:
        mark = lambda r: "\U0001F7E2" if r["price"] < r["target"] else "\U0001F534"  # noqa: E731
        pct = lambda x: f"{x:.0%}" if num(x) else "n/a"                               # noqa: E731
        gmark = lambda r: {"g": " \U0001F7E2", "r": " \U0001F534", None: ""}[g_tone(r)]  # noqa: E731
        L = [f"# Stock screen {today.isoformat()}", "",
             f"Closes dated {price_date or 'n/a'}. Fundamentals dated {store_date}. "
             f"{len(v)} stocks pass the value list and {len(gr)} pass the early-growth list.", "",
             f"Price target = {K:.1f}x earnings power per share ({g_:.0%} growth for {n_} years, {m_}x exit multiple, "
             f"{r_:.0%} discount rate). Green = price below target, red = price above.", "",
             "Growth priced in = the yearly growth today's price already assumes under the same formula. "
             "Green = below the company's own revenue growth, red = above.", ""]
        if warn:
            L += ["**Warnings:** " + " ".join(warn), ""]
        for title, p in (("Top 10 value", v), ("Top 10 early growth", gr)):
            L += [f"## {title}", "", "| # | Ticker | Company | Price | Target | | Growth priced in | Own growth | Flags |",
                  "|---|---|---|---:|---:|---|---:|---:|---|"]
            L += [f"| {r['rank']} | {r['ticker']} | {r['company_name']} | {r['price']:,.2f} | {r['target']:,.2f} | {mark(r)} "
                  f"| {pct(r['implied_g'])}{gmark(r)} | {pct(r['own_g'])} | {r['flags']} |"
                  for _, r in p.head(10).iterrows()]
            L.append("")
        L += ["## Changes since the previous run", ""]
        for label in ("value", "growth"):
            c = changes.get(label)
            if isinstance(c, dict):
                parts = [f"{k.replace('_', ' ')}: {', '.join(x) or 'none'}" for k, x in c.items()]
                L.append(f"- **{label.capitalize()}** - " + "; ".join(parts))
            else:
                L.append(f"- **{label.capitalize()}** - {c or 'no earlier run to compare with'}")
        L += ["", "These are the highest scorers against fixed criteria and a fixed price-target formula. "
                  "They are not recommendations or forecasts.", ""]
        with open(a.summary, "w", encoding="utf-8") as fh:
            fh.write("\n".join(L))

    # ---- console summary
    print(f"SCREEN DATE {today}  |  fundamentals built {store_date}  |  closes dated {price_date}")
    print(f"VALUE PASSERS {len(v)}  |  GROWTH PASSERS {len(gr)}  ->  {path}")
    print(f"PRICE TARGET = {K:.2f} x earnings power per share (lower of FCF after stock comp and net income) "
          f"({g_:.0%} growth for {n_} years, {m_}x exit multiple, {r_:.0%} discount rate)")
    for title, p, fun, extra in (("VALUE", v, v_fun, ["pe", "pfcf", "roic", "revenue_cagr_3y"]),
                                 ("EARLY GROWTH", gr, g_fun, ["rev_recent", "margin_gain", "pfcf", "mktcap"])):
        print(f"\n{title} FUNNEL")
        for n, c in fun:
            print(f"  {c:>6}  {n}")
        t = p.head(10)[["rank", "ticker", "company_name", "score", "price", "target", "upside", "implied_g", "own_g"] + extra
                       + ["off_high", "flags"]].copy()
        t.insert(7, "vs_target", np.where(t["price"] < t["target"], "BELOW (green)", "ABOVE (red)"))
        print(f"\nTOP 10 {title}\n" + t.to_string(index=False, float_format=lambda x: f"{x:,.2f}"))
    if changes:
        print("\nCHANGES VS PREVIOUS RUN\n" + json.dumps(changes, indent=1))
    print("\nWARNINGS\n" + ("\n".join("  - " + w for w in warn) or "  none"))


if __name__ == "__main__":
    main()
