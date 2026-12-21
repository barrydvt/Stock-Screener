#!/usr/bin/env python3
"""Extra per-ticker data for the stock screen, read through OpenBB's Nasdaq provider:
analyst coverage and consensus target, insider buys and sells, institutional holders, short interest.

Usage:  python enrich.py tickers.csv enrich.csv [--workers 6] [--minutes 18] [--call-seconds 20]

It needs open internet access (GitHub Actions has it). Every lookup is optional: a failure is
recorded in the "errors" column and the run carries on, so the screen never depends on this step.
The tickers are split across several worker processes, the highest-ranked stocks of both lists go
first, and each worker stops starting new tickers once the time budget is used up. Each worker
holds about 0.8 GB of memory once OpenBB is loaded, so --workers 6 needs roughly 5 GB.

Three things keep one bad connection from costing the whole run:
- every lookup is abandoned after --call-seconds (OpenBB's Nasdaq requests set no time limit of their
  own, so a stalled one otherwise waits out aiohttp's 5-minute default);
- a worker gives up after GIVE_UP_AFTER tickers in a row with no answer at all;
- the time budget runs from the start of this script, and when it ends the workers still running are
  stopped and whatever they saved is merged, so the output file is always written.
"""
import argparse
import datetime as dt
import os
import signal
import subprocess
import sys
import threading
import time

import pandas as pd

PAUSE = 0.4            # seconds between requests, to stay polite
CALL_SECONDS = 20      # longest wait for one lookup; a normal answer takes a second or two
GIVE_UP_AFTER = 3      # a worker stops after this many tickers in a row where no lookup answered
GRACE_SECONDS = 15     # slack on top of one ticker's four lookups before a worker still running is stopped
NO_ANSWER = "no answer in"
INSIDER_DAYS = 183     # look-back window for insider trades
COLUMNS = ["ticker", "analysts", "target_consensus", "consensus_rating", "insider_buys_6m", "insider_sells_6m",
           "inst_shares_listed", "inst_holders_listed", "short_position", "days_to_cover", "short_settlement_date",
           "seconds", "errors"]


def frame(result):
    """Turn an OpenBB answer into a DataFrame, whatever shape its results take."""
    rows = getattr(result, "results", result)
    if rows is None:
        return pd.DataFrame()
    if not isinstance(rows, (list, tuple)):
        rows = [rows]
    return pd.DataFrame([r.model_dump() if hasattr(r, "model_dump") else dict(r) for r in rows])


def within(seconds, fn):
    """fn(), but stop waiting after `seconds`. The abandoned request is left to end by itself in the background."""
    box = {}

    def work():
        try:
            box["value"] = fn()
        except BaseException as e:  # noqa: BLE001  (handed back to the caller below)
            box["error"] = e

    t = threading.Thread(target=work, daemon=True)
    t.start()
    t.join(seconds)
    if t.is_alive():
        raise TimeoutError(f"{NO_ANSWER} {seconds:.0f}s")
    if "error" in box:
        raise box["error"]
    return box["value"]


def collect(ticker, api, today=None, pause=PAUSE, call_seconds=CALL_SECONDS):
    """One row of extra data for one ticker. `api` is obb.nasdaq.equity."""
    today = today or dt.date.today()
    out, errors, timing = {"ticker": ticker}, [], []

    def ask(name, fn):
        started = time.time()
        try:
            return frame(within(call_seconds, fn))
        except Exception as e:  # noqa: BLE001  (no coverage, blocked request, changed format)
            errors.append(f"{name}: {' '.join(str(e).split())[:90]}")
            return pd.DataFrame()
        finally:
            timing.append(f"{name} {time.time() - started:.0f}s")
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

    out["seconds"] = ", ".join(timing)
    out["errors"] = "; ".join(errors)
    return out


def priority(src):
    """Tickers with the top-ranked stock of each list first, then the second of each, and so on."""
    t = pd.read_csv(src).dropna(subset=["ticker"])
    t["ticker"] = t["ticker"].astype(str)
    if "list" in t:
        t["_rank"] = t.groupby("list").cumcount()
        t = t.sort_values(["_rank", "list"], kind="stable")
    return list(dict.fromkeys(t["ticker"]))


def run_shard(tickers, dst, deadline, call_seconds=CALL_SECONDS):
    """Work through one worker's share of the tickers, saving after each one."""
    pd.DataFrame(columns=COLUMNS).to_csv(dst, index=False)
    from openbb import obb
    api = obb.nasdaq.equity
    rows, silent = [], 0
    for n, t in enumerate(tickers, 1):
        if time.time() > deadline:
            print(f"time budget used up: stopped before {t} ({len(tickers) - n + 1} tickers left)", flush=True)
            break
        rows.append(collect(t, api, call_seconds=call_seconds))
        pd.DataFrame(rows).reindex(columns=COLUMNS).to_csv(dst, index=False)
        print(f"{n}/{len(tickers)} {t}: {rows[-1]['errors'] or 'ok'} [{rows[-1]['seconds']}]", flush=True)
        # every lookup for this ticker went unanswered: after a few in a row the source is not responding, so stop
        silent = silent + 1 if rows[-1]["errors"].count(NO_ANSWER) >= 4 else 0
        if silent >= GIVE_UP_AFTER:
            print(f"no answer for {silent} tickers in a row: stopped after {t} ({len(tickers) - n} tickers left)", flush=True)
            break


def merge(parts, tickers, dst):
    """Join whatever the workers saved, in priority order, and say how far the run got."""
    frames = []
    for p in parts:
        try:
            if os.path.getsize(p) > 0:
                frames.append(pd.read_csv(p))
        except (OSError, ValueError):       # a worker never started, or was stopped part-way through a write
            pass
        try:
            os.remove(p)
        except OSError:
            pass
    frames = [f for f in frames if len(f)]
    done = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=COLUMNS)
    done = done.drop_duplicates("ticker").set_index("ticker")
    done = done.reindex([t for t in tickers if t in done.index]).reset_index()
    done.reindex(columns=COLUMNS).to_csv(dst, index=False)
    data_cols = [c for c in COLUMNS if c not in ("ticker", "seconds", "errors")]
    got = int(done[data_cols].notna().any(axis=1).sum()) if len(done) else 0
    print(f"Extra data collected for {got} of {len(tickers)} tickers "
          f"({len(done)} attempted, {len(tickers) - len(done)} not reached) -> {dst}", flush=True)


def main():
    started = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--minutes", type=float, default=18, help="time budget for the whole script, from its start")
    ap.add_argument("--call-seconds", type=float, default=CALL_SECONDS, help="longest wait for one lookup")
    ap.add_argument("--shard", default=None, help=argparse.SUPPRESS)      # internal: "i/n/deadline"
    a = ap.parse_args()
    tickers = priority(a.src)

    if a.shard:                                                            # a worker process
        i, n, deadline = a.shard.split("/")
        run_shard(tickers[int(i)::int(n)], a.dst, float(deadline), a.call_seconds)
        sys.stdout.flush()
        os._exit(0)                 # leave at once: an abandoned request must not hold the worker open

    pd.DataFrame(columns=COLUMNS).to_csv(a.dst, index=False)               # an empty file means "nothing collected"
    deadline = started + a.minutes * 60
    workers = max(1, min(a.workers, len(tickers)))
    parts = [f"{a.dst}.part{i}" for i in range(workers)]
    procs = []

    def stop(*_):                   # the job was cancelled or timed out: fall through to the merge below
        raise SystemExit(1)

    signal.signal(signal.SIGTERM, stop)
    try:
        # The first import builds OpenBB's command list. Do it once, in a throwaway process, before the workers
        # start: they then do not all build it together, and this process stays small (OpenBB holds about 0.8 GB).
        try:
            subprocess.run([sys.executable, "-c", "from openbb import obb"], timeout=max(1.0, deadline - time.time()), check=False)
        except subprocess.TimeoutExpired:
            print("OpenBB took the whole time budget to start", flush=True)
        procs = [subprocess.Popen([sys.executable, os.path.abspath(__file__), a.src, parts[i], "--call-seconds",
                                   str(a.call_seconds), "--shard", f"{i}/{workers}/{deadline}"]) for i in range(workers)]
        last_call = deadline + 4 * (a.call_seconds + PAUSE) + GRACE_SECONDS   # a ticker begun just before the deadline may finish
        for p in procs:
            try:
                p.wait(timeout=max(0.0, last_call - time.time()))
            except subprocess.TimeoutExpired:
                pass
    finally:
        for p in procs:
            if p.poll() is None:
                print(f"worker {procs.index(p)} was still running: stopped", flush=True)
                p.kill()
                p.wait()
        merge(parts, tickers, a.dst)


if __name__ == "__main__":
    main()
