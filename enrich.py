#!/usr/bin/env python3
"""Extra per-ticker data for the stock screen, read through OpenBB's Nasdaq provider:
analyst coverage and consensus target, insider buys and sells, institutional holders, short interest.

Usage:  python enrich.py tickers.csv enrich.csv

It needs open internet access (GitHub Actions has it). Every lookup is optional: a failure is
recorded in the "errors" column and the run carries on, so the screen never depends on this step.
"""
import datetime as dt
import sys
import time

import pandas as pd

PAUSE = 0.4            # seconds between requests, to stay polite
INSIDER_DAYS = 183     # look-back window for insider trades
COLUMNS = ["ticker", "analysts", "target_consensus", "consensus_rating", "insider_buys_6m", "insider_sells_6m",
           "inst_shares_listed", "inst_holders_listed", "short_position", "days_to_cover", "short_settlement_date", "errors"]


def frame(result):
    """Turn an OpenBB answer into a DataFrame, whatever shape its results take."""
    rows = getattr(result, "results", result)
    if rows is None:
        return pd.DataFrame()
    if not isinstance(rows, (list, tuple)):
        rows = [rows]
    return pd.DataFrame([r.model_dump() if hasattr(r, "model_dump") else dict(r) for r in rows])


def collect(ticker, api, today=None, pause=PAUSE):
    """One row of extra data for one ticker. `api` is obb.nasdaq.equity."""
    today = today or dt.date.today()
    out, errors = {"ticker": ticker}, []

    def ask(name, fn):
        try:
            return frame(fn())
        except Exception as e:  # noqa: BLE001  (no coverage, blocked request, changed format)
            errors.append(f"{name}: {' '.join(str(e).split())[:90]}")
            return pd.DataFrame()
        finally:
            time.sleep(pause)

    c = ask("analysts", lambda: api.estimates.consensus(symbol=ticker))
    if not c.empty:
        row = c.iloc[0]
        counts = [row.get(k) for k in ("buy_ratings", "hold_ratings", "sell_ratings")]
        if any(pd.notna(x) for x in counts):
            out["analysts"] = int(sum(x for x in counts if pd.notna(x)))
        out["target_consensus"] = row.get("target_consensus")
        out["consensus_rating"] = row.get("consensus_rating")

    i = ask("insiders", lambda: api.ownership.insider_trading(symbol=ticker, limit=200))
    if not i.empty and "transaction_date" in i and "transaction_type" in i:
        when = pd.to_datetime(i["transaction_date"], errors="coerce")
        kind = i["transaction_type"].astype(str).str.lower()
        recent = when >= pd.Timestamp(today - dt.timedelta(days=INSIDER_DAYS))
        out["insider_buys_6m"] = int((recent & kind.str.contains("buy")).sum())      # Buy, Automatic Buy
        out["insider_sells_6m"] = int((recent & kind.str.contains("sell")).sum())    # Sell, Automatic Sell

    h = ask("holders", lambda: api.ownership.institutional(symbol=ticker, limit=200))
    if not h.empty and "shares_held" in h:
        shares = pd.to_numeric(h["shares_held"], errors="coerce")
        out["inst_shares_listed"] = float(shares.sum())
        out["inst_holders_listed"] = int(shares.notna().sum())

    s = ask("short interest", lambda: api.ownership.short_interest(symbol=ticker))
    if not s.empty and "current_short_position" in s:
        if "settlement_date" in s:
            s = s.assign(_d=pd.to_datetime(s["settlement_date"], errors="coerce")).sort_values("_d")
        last = s.iloc[-1]
        out["short_position"] = last.get("current_short_position")
        out["days_to_cover"] = last.get("days_to_cover")
        out["short_settlement_date"] = str(last.get("settlement_date"))

    out["errors"] = "; ".join(errors)
    return out


def main():
    src, dst = sys.argv[1], sys.argv[2]
    tickers = list(dict.fromkeys(pd.read_csv(src)["ticker"].dropna().astype(str)))
    pd.DataFrame(columns=COLUMNS).to_csv(dst, index=False)        # an empty file means "nothing collected"
    from openbb import obb                                         # slow first import: it builds its command list
    api = obb.nasdaq.equity
    rows = []
    for n, t in enumerate(tickers, 1):
        rows.append(collect(t, api))
        pd.DataFrame(rows).reindex(columns=COLUMNS).to_csv(dst, index=False)   # save as we go
        print(f"{n}/{len(tickers)} {t}: {rows[-1]['errors'] or 'ok'}", flush=True)
    got = sum(1 for r in rows if len(r) > 2)
    print(f"Extra data collected for {got} of {len(tickers)} tickers -> {dst}")


if __name__ == "__main__":
    main()
