"""Live track record: every rating the app issues is logged when it is made, then scored automatically against what the
stock actually did (total return, dividends included) versus the S&P 500, at 3, 6 and 12 months and to date.

Unlike the backtest, nothing here can use information from after the call: the ledger row is written at run time with the
price, target and rating the user saw. The ledger lives in track_record/ledger.json (one entry per company per day).
"""
import datetime as dt
import json
from pathlib import Path

import szyller_config as cfg

LEDGER = cfg.ROOT / "track_record" / "ledger.json"
HORIZONS = [("3m", 91), ("6m", 182), ("12m", 365)]


def _load():
    try:
        return json.loads(LEDGER.read_text(encoding="utf-8"))
    except Exception:
        return []


def _save(rows):
    LEDGER.parent.mkdir(parents=True, exist_ok=True)
    LEDGER.write_text(json.dumps(rows, indent=1, default=str), encoding="utf-8")


def record(result):
    """Add (or replace today's) entry for a finished live run."""
    s = (result or {}).get("summary") or {}
    if result.get("status") != "done" or not s.get("pt") or not s.get("price"):
        return
    day = Path(result.get("folder", "")).name.split("_")[-1] or dt.date.today().isoformat()
    row = {"date": day, "ticker": result["ticker"], "rating": s.get("rating"), "price": s.get("price"), "target": s.get("pt"),
           "predicted_total_return": s.get("total_return"), "consensus_target": s.get("consensus_pt"),
           "model_version": s.get("model_version"), "ai": bool(result.get("ai"))}
    rows = [r for r in _load() if not (r["ticker"] == row["ticker"] and r["date"] == row["date"])]
    rows.append(row)
    rows.sort(key=lambda r: (r["date"], r["ticker"]))
    _save(rows)


def seed_from_outputs():
    """Start the ledger from the live analyses already in outputs/ (each one is a real call made on its date)."""
    if LEDGER.exists():
        return
    for p in sorted(cfg.OUTPUTS.glob("Szyller_*_*/Szyller_*_Run_Summary_*.json")):
        try:
            record(json.loads(p.read_text(encoding="utf-8")))
        except Exception:
            pass


def _total_return(sym, start, end):
    import yfinance as yf
    h = yf.Ticker(sym).history(start=(start - dt.timedelta(days=6)).isoformat(), end=(end + dt.timedelta(days=1)).isoformat(), auto_adjust=True)["Close"]
    pts = sorted((ix.date(), float(v)) for ix, v in h.items() if v == v)
    a = [v for d, v in pts if d <= start]
    b = [v for d, v in pts if d <= end]
    return (b[-1] / a[-1] - 1) if a and b else None


def score(today=None):
    """Score every ledger entry: return to date and at each horizon that has passed, vs. SPY. Cached for the day."""
    today = today or dt.date.today()
    cache = LEDGER.parent / f"scores_{today.isoformat()}.json"
    rows = _load()
    if cache.exists():
        try:
            c = json.loads(cache.read_text(encoding="utf-8"))
            if c.get("n") == len(rows):
                return c["rows"]
        except Exception:
            pass
    out = []
    for r in rows:
        d0 = dt.date.fromisoformat(r["date"])
        e = {**r, "days": (today - d0).days}
        try:
            e["return_to_date"] = _total_return(r["ticker"], d0, today)
            e["spy_to_date"] = _total_return("SPY", d0, today)
            for name, days in HORIZONS:
                if (today - d0).days >= days:
                    end = d0 + dt.timedelta(days=days)
                    e[f"return_{name}"] = _total_return(r["ticker"], d0, end)
                    e[f"spy_{name}"] = _total_return("SPY", d0, end)
        except Exception as ex:
            e["error"] = str(ex)[:120]
        rt, sp = e.get("return_to_date"), e.get("spy_to_date")
        e["excess_to_date"] = (rt - sp) if rt is not None and sp is not None else None
        e["on_track"] = _right(r["rating"], e["excess_to_date"])
        out.append(e)
    if all(e.get("return_to_date") is None for e in out):
        return out  # offline: don't cache a day of empty scores
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_text(json.dumps({"n": len(rows), "rows": out}, default=str), encoding="utf-8")
    return out


def _right(rating, excess):
    if rating is None or excess is None:
        return None
    return (rating == "BUY" and excess > 0) or (rating == "SELL" and excess < 0) or (rating == "HOLD" and abs(excess) <= 0.10)


def summary(scored):
    done = [s for s in scored if s.get("excess_to_date") is not None]
    by = lambda rt: [s["excess_to_date"] for s in done if s["rating"] == rt]
    avg = lambda v: sum(v) / len(v) if v else None
    return {"calls": len(scored), "scored": len(done), "on_track": sum(1 for s in done if s["on_track"]),
            "buy_excess": avg(by("BUY")), "hold_excess": avg(by("HOLD")), "sell_excess": avg(by("SELL")),
            "first": min((s["date"] for s in scored), default=None)}


def scored_today():
    p = LEDGER.parent / f"scores_{dt.date.today().isoformat()}.json"
    try:
        return json.loads(p.read_text(encoding="utf-8"))["n"] == len(_load())
    except Exception:
        return False
