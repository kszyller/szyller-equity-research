"""Backtest: value each company as of a past date using only what was public then, and compare the call with what the
stock actually did afterwards. Writes Szyller_Backtest_<as-of date>.xlsx in outputs/.

Usage:  python szyller_backtest.py                         (30 companies, as of 12 and 24 months ago)
        python szyller_backtest.py 2025-06-02 2024-06-03 CAT KO  (your own dates and/or companies)

Point in time:
  * SEC financial statements: only facts from filings dated on or before the as-of date (10-K and 10-Q).
  * Share prices, 52-week range, price history and own-history multiples: Yahoo closes up to the as-of date.
  * Risk-free rate: FRED 10-year Treasury yield on the as-of date. Equity risk premium: Damodaran's implied ERP at the
    start of that year (his historical table).
  * Analyst consensus estimates and price targets are NOT used, because free sources only give today's numbers (using
    them would leak the future). The backtest therefore runs the model's no-consensus path: growth from reported history,
    trailing-twelve-month (LTM) comparables.
  * Not point in time (small effect): the peer list and betas are today's.
Outcome: total return (price change plus dividends, Yahoo adjusted closes) from the as-of date to one year later
(or to today if sooner), compared with the S&P 500 (SPY).
"""
import contextlib
import datetime as dt
import json
import math
import re
import statistics
import sys

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

import szyller_config as cfg
import szyller_market as M
import szyller_pipeline as PL
import szyller_sec as S
import szyller_yahoo as Y

NAVY = "1B2A47"


# ------------------------------------------------------------------ point-in-time patches
@contextlib.contextmanager
def as_of(day: dt.date):
    cut = day.isoformat()
    saved = {}

    def patch(obj, name, fn):
        saved[(obj, name)] = getattr(obj, name)
        setattr(obj, name, fn)

    # SEC facts: drop everything filed after the as-of date
    orig_facts_init = S.Facts.__init__

    def facts_init(self, facts, cik):
        orig_facts_init(self, facts, cik)
        self.f = {tax: {name: {**c, "units": {u: [x for x in rows if (x.get("filed") or "9999") <= cut]
                                               for u, rows in c.get("units", {}).items()}}
                        for name, c in concepts.items()} for tax, concepts in self.f.items()}
    patch(S.Facts, "__init__", facts_init)

    # prices: Yahoo closes up to the as-of date
    orig_long = Y.Yahoo.history_long
    memo = {}

    def split_factor(sym):
        """Yahoo prices are adjusted for every split up to today, but the filings of the time count shares before any
        later split: multiply by the splits after the as-of date to get the price as it was quoted then."""
        try:
            import yfinance as yf
            h = yf.Ticker(sym.replace(".", "-")).history(period="8y", interval="1d", auto_adjust=False)
            f = 1.0
            for ix, v in h["Stock Splits"].items():
                if v and v == v and v > 0 and ix.date() > day:
                    f *= float(v)
            return f
        except Exception:
            return 1.0

    adj_memo = {}

    def adj_hist(self, sym):  # split-adjusted to today (for ratios such as market-cap scaling)
        if sym not in adj_memo:
            adj_memo[sym] = orig_long(self, sym, years=8) or []
        return adj_memo[sym]

    def full_hist(self, sym):  # as quoted at the time
        if sym not in memo:
            f = split_factor(sym)
            memo[sym] = [(d, v * f) for d, v in adj_hist(self, sym)]
        return memo[sym]

    def long_cut(self, sym, years=6):
        rows = [r for r in full_hist(self, sym) if r[0] <= day]
        return rows or None

    def hist_cut(self, sym, days=372):
        rows = [r for r in full_hist(self, sym) if day - dt.timedelta(days=days) <= r[0] <= day]
        return rows or None

    def px_at(self, sym):
        rows = [r for r in full_hist(self, sym) if r[0] <= day]
        return rows[-1][1] if rows else None

    orig_yprof = Y.Yahoo.profile

    def yprofile(self, sym):
        p = orig_yprof(self, sym)
        if not p:
            return p
        px = px_at(self, sym)
        if not px:
            return None
        yr = [v for d, v in full_hist(self, sym) if day - dt.timedelta(days=365) <= d <= day]
        adj_px = next((v for d, v in reversed(adj_hist(self, sym)) if d <= day), None)
        if p.get("market_cap") and p.get("price") and adj_px:
            p["market_cap"] = p["market_cap"] * adj_px / p["price"]  # split-adjusted ratio: share-count changes cancel
        p.update(price=px, low52=min(yr) if yr else None, high52=max(yr) if yr else None, as_of=cut,
                 source=f"Yahoo Finance close on {cut} ({sym})")
        return p
    orig_splits = Y.Yahoo.splits

    def splits_cut(self, sym):  # only the splits known on the as-of date
        rows = orig_splits(self, sym)
        return [r for r in rows if r[0] <= day] if rows is not None else None
    patch(Y.Yahoo, "splits", splits_cut)
    patch(Y.Yahoo, "history_long", long_cut)
    patch(Y.Yahoo, "history", hist_cut)
    patch(Y.Yahoo, "profile", yprofile)
    # no point-in-time consensus or price targets on free data; FMP profiles are today's, so use Yahoo
    for name in ("estimates", "price_targets", "recommendation"):
        patch(Y.Yahoo, name, lambda self, *a, **k: None)
    for name in ("estimates", "price_targets", "profile"):
        patch(M.Fmp, name, lambda self, *a, **k: None)
    patch(M.Fmp, "history", lambda self, *a, **k: (None, None))

    # risk-free rate and equity risk premium on the date
    def rf_at(fred_key, log, cache=None):
        r = requests.get(M.FRED, params={"series_id": "DGS10", "api_key": fred_key, "file_type": "json",
                                         "observation_start": (day - dt.timedelta(days=14)).isoformat(),
                                         "observation_end": cut}, timeout=30)
        r.raise_for_status()
        obs = [(o["date"], M._num(o["value"])) for o in r.json().get("observations", []) if M._num(o.get("value")) is not None]
        d, v = obs[-1]
        return {"value": v / 100, "date": d, "source": f"FRED, series DGS10 on {d}", "link": "https://fred.stlouisfed.org/series/DGS10"}

    def erp_at(log, cache=None):
        h = requests.get(M.DAMODARAN_HIST, timeout=30, headers={"User-Agent": "Mozilla/5.0"}).text
        rows = {}
        for r in re.findall(r"<tr[^>]*>(.*?)</tr>", h, flags=re.S | re.I):
            cells = [re.sub(r"<[^>]+>|&nbsp;", "", c).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", r, flags=re.S | re.I)]
            if cells and re.fullmatch(r"(19|20)\d\d", cells[0] or "") and cells[-1].endswith("%"):
                rows[int(cells[0])] = float(cells[-1].rstrip("%")) / 100
        y = max(k for k in rows if k <= day.year - 1)
        return {"value": rows[y], "date": f"January 1, {y + 1}", "link": M.DAMODARAN_HIST,
                "source": f"Damodaran implied ERP at the start of {y + 1} (historical table)"}
    patch(M, "treasury_10y", rf_at)
    patch(M, "damodaran_erp", erp_at)
    try:
        yield
    finally:
        for (obj, name), fn in saved.items():
            setattr(obj, name, fn)


# ------------------------------------------------------------------ outcome
_TR_MEMO = {}


def total_return(sym, start, end):
    """Total return from adjusted closes (dividends reinvested); end date = last trading day on or before `end`.
    One price download per company (from 2015), sliced for each date."""
    import yfinance as yf
    if sym not in _TR_MEMO:
        h = yf.Ticker(sym).history(start="2015-01-01", auto_adjust=True)["Close"]
        _TR_MEMO[sym] = sorted((ix.date(), float(v)) for ix, v in h.items() if v == v)
    rows = _TR_MEMO[sym]
    a = [v for d, v in rows if start - dt.timedelta(days=7) <= d <= start]
    b = [(d, v) for d, v in rows if d <= end]
    if not a or not b or b[-1][0] <= start:
        return None, None
    return b[-1][1] / a[-1] - 1, b[-1][0]


def spearman(xs, ys):
    def ranks(v):
        order = sorted(range(len(v)), key=lambda i: v[i])
        r = [0.0] * len(v)
        for k, i in enumerate(order):
            r[i] = k + 1
        return r
    if len(xs) < 3:
        return None
    rx, ry = ranks(xs), ranks(ys)
    mx, my = statistics.mean(rx), statistics.mean(ry)
    num = sum((a - mx) * (b - my) for a, b in zip(rx, ry))
    den = math.sqrt(sum((a - mx) ** 2 for a in rx) * sum((b - my) ** 2 for b in ry))
    return num / den if den else None


# ------------------------------------------------------------------ run
UNIVERSE = ["AAPL", "MSFT", "NVDA", "ADSK", "ORCL", "CSCO", "TXN", "HD", "LOW", "COST", "WMT", "MCD", "NKE", "KO", "PEP",
            "PG", "JNJ", "MRK", "ABT", "TMO", "CAT", "DE", "UNP", "ODFL", "HON", "LMT", "UPS", "CVX", "VZ", "DIS"]
METHODS = [("12-month target (blend)", "pt"), ("DCF: perpetuity growth", "dcf_pgm"), ("DCF: exit multiple", "dcf_exit"),
           ("Relative valuation (comps)", "comps")]


def value_one(t, day, root, settings):
    cached = root / f"{t}.json"
    r = json.loads(cached.read_text()) if cached.exists() else None
    if r and r.get("status") == "done" and r.get("summary", {}).get("model_version") == PL.MODEL_VERSION:
        return r, True
    try:
        with as_of(day):
            r = PL.run(t, settings=settings, valuation_date=day, output_root=root)
    except Exception as e:
        r = {"status": "error", "ticker": t, "message": str(e)}
    cached.write_text(json.dumps({k: r.get(k) for k in ("status", "ticker", "message", "summary")}, default=str))
    return r, False


def main(days, tickers):
    rows = []
    for day in days:
        # model runs are kept outside outputs/ so the Power BI dashboard (which reads every run in outputs/) stays live-only
        root = cfg.ROOT / "backtest_runs" / day.isoformat()
        root.mkdir(parents=True, exist_ok=True)
        end = min(day + dt.timedelta(days=365), dt.date.today() - dt.timedelta(days=1))
        spy, _ = total_return("SPY", day, end)
        settings = {"author": "Kacper Szyller", "purpose": f"Backtest as of {day.isoformat()}", "fast": True}
        print(f"\nAs of {day} (outcome to {end}; S&P 500 {fmt(spy)})", flush=True)
        for i, t in enumerate(tickers, 1):
            t = t.upper()
            r, reused = value_one(t, day, root, settings)
            s = r.get("summary") or {}
            real, real_end = total_return(t, day, end) if s else (None, None)
            pred = s.get("total_return")
            row = {"As of": day.isoformat(), "Ticker": t, "Status": r.get("status"), "Rating then": s.get("rating"),
                   "Price then": s.get("price"), "12m target": s.get("pt"), "Predicted total return": pred,
                   "Actual total return": real, "S&P 500 (SPY)": spy,
                   "Actual vs S&P 500": (real - spy) if real is not None and spy is not None else None,
                   "Direction right?": (None if pred is None or real is None else ("yes" if (pred >= 0) == (real >= 0) else "no")),
                   "Rating right?": rating_right(s.get("rating"), real, spy),
                   "DCF perpetuity": s.get("dcf_pgm"), "DCF exit": s.get("dcf_exit"), "Comps": s.get("comps"),
                   "WACC": s.get("wacc"), "Peers": s.get("n_peers"), "Measured to": str(real_end or ""),
                   "Note": (r.get("message") or "")[:200]}
            for _, k in METHODS:
                v = s.get(k)
                row[f"_up_{k}"] = (v / s["price"] - 1) if isinstance(v, (int, float)) and s.get("price") else None
            rows.append(row)
            print(f"  [{i}/{len(tickers)}] {t}: {s.get('rating') or r.get('status')} predicted {fmt(pred)}, actual {fmt(real)}"
                  + (" (reused)" if reused else ""), flush=True)
    out = write(days, rows)
    print(f"\nBacktest saved: {out}")
    return out


def rating_right(rating, real, spy):
    """Buy = should beat the S&P 500; Sell = should lag it; Hold = within 10 points of it."""
    if rating is None or real is None or spy is None:
        return None
    x = real - spy
    return "yes" if (rating == "BUY" and x > 0) or (rating == "SELL" and x < 0) or (rating == "HOLD" and abs(x) <= 0.10) else "no"


def fmt(x):
    return f"{x:+.1%}" if isinstance(x, (int, float)) else "n/a"


def method_stats(rows, key):
    """Rank correlation (within each date, averaged), top-third minus bottom-third excess return, direction hits, median bias."""
    rhos, spreads, n = [], [], 0
    hits = tot = 0
    bias = []
    for day in sorted({r["As of"] for r in rows}):
        sub = [r for r in rows if r["As of"] == day and r.get(key) is not None and r["Actual vs S&P 500"] is not None]
        n += len(sub)
        if len(sub) >= 5:
            rho = spearman([r[key] for r in sub], [r["Actual vs S&P 500"] for r in sub])
            if rho is not None:
                rhos.append(rho)
            sub.sort(key=lambda r: r[key])
            k = max(1, len(sub) // 3)
            spreads.append(statistics.mean(r["Actual vs S&P 500"] for r in sub[-k:]) - statistics.mean(r["Actual vs S&P 500"] for r in sub[:k]))
        for r in sub:
            tot += 1
            hits += (r[key] >= 0) == (r["Actual total return"] >= 0)
            bias.append(r[key] - r["Actual total return"])
    return {"n": n, "rho": statistics.mean(rhos) if rhos else None, "spread": statistics.mean(spreads) if spreads else None,
            "hit": hits / tot if tot else None, "bias": statistics.median(bias) if bias else None}


def _hdr(ws, r, cols, widths=None):
    for j, h in enumerate(cols):
        c = ws.cell(row=r, column=2 + j, value=h)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 42


def write(days, rows):
    ok = [x for x in rows if x["Predicted total return"] is not None and x["Actual total return"] is not None]
    by = lambda rt: [x["Actual vs S&P 500"] for x in ok if x["Rating then"] == rt]
    avg = lambda v: statistics.mean(v) if v else None
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 62
    for c in "CDEFG":
        ws.column_dimensions[c].width = 16
    ws["B2"] = "Szyller Equity Research: backtest"
    ws["B2"].font = Font(name="Calibri", size=16, bold=True, color=NAVY)
    ws["B3"] = ("Each company valued as of " + ", ".join(d.isoformat() for d in days) + " with only the filings and prices public "
                "then (no analyst estimates: free sources only have today's), then compared with its actual total return over the "
                "following 12 months. Excess return = the stock's total return minus the S&P 500 (SPY) over the same period.")
    ws["B3"].font = Font(name="Calibri", size=9, italic=True, color="595959")
    ws["B3"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[3].height = 40
    summary = [
        ("Valuations scored", f"{len(ok)} of {len(rows)} ({len({r['Ticker'] for r in ok})} companies, {len(days)} dates)"),
        ("Direction right (predicted up/down = actual up/down)", f"{sum(x['Direction right?'] == 'yes' for x in ok)} of {len(ok)}"),
        ("Rating right (Buy beat the S&P 500, Sell lagged it, Hold within 10 pts)", f"{sum(x['Rating right?'] == 'yes' for x in ok)} of {len(ok)}"),
        ("Average excess return of BUY ratings", avg(by("BUY"))), ("Average excess return of HOLD ratings", avg(by("HOLD"))),
        ("Average excess return of SELL ratings", avg(by("SELL"))),
        ("Number of BUY / HOLD / SELL ratings", f"{len(by('BUY'))} / {len(by('HOLD'))} / {len(by('SELL'))}"),
    ]
    for d in days:
        spy = next((r["S&P 500 (SPY)"] for r in rows if r["As of"] == d.isoformat() and r["S&P 500 (SPY)"] is not None), None)
        summary.append((f"S&P 500 (SPY) total return, 12 months from {d.isoformat()}", spy))
    r = 5
    for k, v in summary:
        ws.cell(row=r, column=2, value=k).font = Font(name="Calibri", size=10, bold=True)
        c = ws.cell(row=r, column=3, value=v)
        c.font = Font(name="Calibri", size=10)
        if isinstance(v, float):
            c.number_format = "+0.0%;-0.0%;0.0%"
        r += 1
    r += 1
    ws.cell(row=r, column=2, value="Which method predicts best?").font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    r += 1
    _hdr(ws, r, ["Method (implied value vs price then)", "Valuations", "Rank correlation with excess return",
                 "Top third minus bottom third (excess return)", "Direction right", "Median bias (predicted minus actual)"])
    for name, k in METHODS:
        st_ = method_stats(ok, f"_up_{k}")
        r += 1
        vals = [name, st_["n"], st_["rho"], st_["spread"], st_["hit"], st_["bias"]]
        for j, v in enumerate(vals):
            c = ws.cell(row=r, column=2 + j, value=v)
            c.font = Font(name="Calibri", size=10, bold=(j == 0))
            if j == 2 and isinstance(v, float):
                c.number_format = "+0.00;-0.00"
                c.fill = PatternFill("solid", fgColor="E2EFDA" if v > 0.1 else ("FCE4E4" if v < 0 else "FFF2CC"))
            elif j in (3, 5) and isinstance(v, float):
                c.number_format = "+0.0%;-0.0%"
            elif j == 4 and isinstance(v, float):
                c.number_format = "0%"
    r += 2
    notes = ["How to read it: rank correlation runs from -1 to +1; above about +0.15 means the method usefully orders stocks from "
             "best to worst. 'Top third minus bottom third' is the extra return you would have earned buying the third of stocks the "
             "method liked most instead of the third it liked least. Bias below zero means the method's values sit below prices on "
             "average (too cautious).",
             "Ranking ability and bias are different things: a method can be too cautious on average and still order stocks well. "
             "Small samples are noisy: treat differences under about 0.15 in rank correlation as not meaningful."]
    for n_ in notes:
        c = ws.cell(row=r, column=2, value=n_)
        c.font = Font(name="Calibri", size=9, italic=True, color="595959")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        ws.row_dimensions[r].height = 48
        r += 1

    dt_ = wb.create_sheet("Detail")
    dt_.sheet_view.showGridLines = False
    cols = [k for k in (rows[0].keys() if rows else []) if not k.startswith("_")]
    _hdr(dt_, 2, cols)
    pct = {"Predicted total return", "Actual total return", "S&P 500 (SPY)", "Actual vs S&P 500"}
    money = {"Price then", "12m target", "DCF perpetuity", "DCF exit", "Comps"}
    for i, row in enumerate(rows):
        for j, h in enumerate(cols):
            c = dt_.cell(row=3 + i, column=2 + j, value=row[h])
            c.font = Font(name="Calibri", size=10)
            if h in pct:
                c.number_format = "+0.0%;-0.0%;0.0%"
            elif h == "WACC":
                c.number_format = "0.00%"
            elif h in money:
                c.number_format = "$#,##0.00"
            if h in ("Direction right?", "Rating right?") and row[h]:
                c.fill = PatternFill("solid", fgColor="E2EFDA" if row[h] == "yes" else "FCE4E4")
    dt_.column_dimensions["A"].width = 2
    for j in range(len(cols)):
        dt_.column_dimensions[chr(ord("B") + j)].width = 12
    dt_.column_dimensions[chr(ord("B") + len(cols) - 1)].width = 50
    dt_.freeze_panes = "D3"
    out = cfg.OUTPUTS / f"{cfg.AUTHOR_PREFIX}_Backtest_{dt.date.today().isoformat()}.xlsx"
    wb.save(out)
    return out


def _trading_day(d):
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


if __name__ == "__main__":
    args = sys.argv[1:]
    days = [a for a in args if re.fullmatch(r"\d{4}-\d{2}-\d{2}", a)]
    tickers = [a for a in args if a not in days]
    today = dt.date.today()
    days = [_trading_day(dt.date.fromisoformat(d)) for d in days] or [_trading_day(today - dt.timedelta(days=365)),
                                                                      _trading_day(today - dt.timedelta(days=730))]
    tickers = tickers or UNIVERSE
    print(f"Szyller backtest (model v{PL.MODEL_VERSION}): {len(tickers)} companies x {len(days)} dates "
          f"= {len(tickers) * len(days)} valuations, roughly {len(tickers) * len(days) * 35 // 60} minutes")
    main(days, tickers)
