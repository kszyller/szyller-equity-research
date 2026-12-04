"""Yahoo Finance fallback (through the open-source yfinance library).

Used only where the free Financial Modeling Prep plan has no data: consensus revenue/EPS estimates,
analyst price targets, one-year price history, and (if FMP fails) the basic quote.
Yahoo's data is unofficial: every value taken from it is labelled "Yahoo Finance" in the sources,
and any failure simply returns None so the run carries on with the other sources."""
import datetime as dt
import gzip
import json
from pathlib import Path

try:
    import yfinance as yf
except Exception:  # library missing: the fallback is switched off, nothing else breaks
    yf = None


def _f(x):
    try:
        x = float(x)
        return None if x != x else x  # NaN -> None
    except (TypeError, ValueError):
        return None


class Yahoo:
    PROVIDER = "Yahoo Finance (via yfinance)"

    def __init__(self, log, cache_dir=None):
        self.log = log
        self.cache = Path(cache_dir) if cache_dir else None
        self.used = set()      # which kinds of data actually came from Yahoo (for the sources list)
        self._tickers = {}

    @property
    def available(self):
        return yf is not None or self.cache is not None

    # ---------- plumbing ----------
    def _cached(self, symbol, kind):
        if self.cache:
            p = self.cache / symbol / f"yahoo_{kind}.json.gz"
            if p.exists():
                return json.load(gzip.open(p, "rt", encoding="utf-8"))
        return None

    def _t(self, symbol):
        if yf is None:
            return None
        if symbol not in self._tickers:
            self._tickers[symbol] = yf.Ticker(symbol.replace(".", "-"))
        return self._tickers[symbol]

    def _trend(self, symbol):
        """Raw earningsTrend rows (period, endDate, revenueEstimate, earningsEstimate)."""
        c = self._cached(symbol, "trend")
        if c is not None:
            return c
        t = self._t(symbol)
        if t is None:
            return None
        rows = []
        try:  # private call that keeps the fiscal period end dates, which the public tables drop
            tr = t._analysis._fetch_earnings_trend(None)
            for it in tr.get("trend", []):
                rows.append({"period": it.get("period"), "endDate": it.get("endDate"),
                             "revenue": {k: (v or {}).get("raw") for k, v in (it.get("revenueEstimate") or {}).items() if isinstance(v, dict)},
                             "eps": {k: (v or {}).get("raw") for k, v in (it.get("earningsEstimate") or {}).items() if isinstance(v, dict)}})
        except Exception:
            rows = []
        if not rows:
            try:
                rv, ep = t.revenue_estimate, t.earnings_estimate
                for per in ("0y", "+1y"):
                    rows.append({"period": per, "endDate": None,
                                 "revenue": {k: _f(v) for k, v in (rv.loc[per].to_dict() if per in rv.index else {}).items()},
                                 "eps": {k: _f(v) for k, v in (ep.loc[per].to_dict() if per in ep.index else {}).items()}})
            except Exception as e:
                self.log.warning(f"Yahoo estimates {symbol}: {e}")
                return None
        return rows

    # ---------- public ----------
    def estimates(self, symbol, fy0_end, fy0_revenue_mm=None, ebitda_margin=None):
        """Annual consensus in the same shape as FMP's analyst-estimates reply:
        [{date, revenueAvg, epsAvg, ebitdaAvg, analysts}], amounts in dollars.
        Yahoo has no EBITDA consensus: when ebitda_margin is given, EBITDA = consensus revenue x LTM EBITDA margin
        (flagged by 'ebitda_derived'). The fiscal year is checked against the last 10-K by matching
        Yahoo's 'year-ago revenue' to reported revenue, so a mislabelled year is never used."""
        try:
            rows = self._trend(symbol)
        except Exception as e:
            self.log.warning(f"Yahoo estimates {symbol}: {e}")
            return None
        if not rows:
            return None
        fy0 = dt.date.fromisoformat(fy0_end) if isinstance(fy0_end, str) else fy0_end
        years = {r["period"]: r for r in rows if r.get("period") in ("0y", "+1y")}
        if "0y" not in years or "+1y" not in years:
            return None
        r0 = years["0y"]["revenue"]
        if all(years[p].get("endDate") for p in ("0y", "+1y")):  # Yahoo's own fiscal-year end dates: use them directly
            out = []
            for per in ("0y", "+1y"):
                r = years[per]
                end = r["endDate"]["fmt"] if isinstance(r["endDate"], dict) else r["endDate"]
                rev, eps = _f(r["revenue"].get("avg")), _f(r["eps"].get("avg"))
                if rev and fy0_revenue_mm and not 0.5 <= rev / 1e6 / fy0_revenue_mm <= 4:
                    self.log.warning(f"Yahoo estimates {symbol}: revenue {rev/1e6:,.0f} implausible vs 10-K {fy0_revenue_mm:,.0f}; not used")
                    return None
                out.append({"date": str(end)[:10], "revenueAvg": rev, "epsAvg": eps,
                            "ebitdaAvg": rev * ebitda_margin if (rev and ebitda_margin) else None,
                            "ebitda_derived": bool(rev and ebitda_margin),
                            "analysts": _f(r["revenue"].get("numberOfAnalysts")) or _f(r["eps"].get("numberOfAnalysts")),
                            "source": self.PROVIDER})
            if all(o["revenueAvg"] is None and o["epsAvg"] is None for o in out):
                return None
            self.used.add("estimates")
            return out
        # no end dates: work out which fiscal year is Yahoo's "current year" from its year-ago revenue
        offset = 1
        ya = _f(r0.get("yearAgoRevenue"))
        if ya and fy0_revenue_mm:
            ratio = ya / 1e6 / fy0_revenue_mm
            if not 0.96 <= ratio <= 1.04:
                avg = _f(r0.get("avg"))
                if avg and 0.96 <= avg / 1e6 / fy0_revenue_mm <= 1.04:
                    offset = 0      # Yahoo already rolled past a year whose 10-K is out: shift by one
                else:
                    self.log.warning(f"Yahoo estimates {symbol}: year-ago revenue {ya/1e6:,.0f} does not match 10-K revenue "
                                     f"{fy0_revenue_mm:,.0f}; estimates not used")
                    return None
        out = []
        for i, per in enumerate(("0y", "+1y")):
            r = years[per]
            if offset == 0 and per == "0y":
                continue
            end = r.get("endDate")
            if isinstance(end, dict):
                end = end.get("fmt")
            d =dt.date.fromisoformat(end[:10]) if end else _add_years(fy0, i + offset)
            rev, eps = _f(r["revenue"].get("avg")), _f(r["eps"].get("avg"))
            if rev is None and eps is None:
                continue
            out.append({"date": d.isoformat(), "revenueAvg": rev, "epsAvg": eps,
                        "ebitdaAvg": rev * ebitda_margin if (rev and ebitda_margin) else None,
                        "ebitda_derived": bool(rev and ebitda_margin),
                        "analysts": _f(r["revenue"].get("numberOfAnalysts")) or _f(r["eps"].get("numberOfAnalysts")),
                        "source": self.PROVIDER})
        if offset == 0 and out:   # only one forward year left after the shift
            return None if len(out) < 2 else out
        if out:
            self.used.add("estimates")
        return out or None

    def price_targets(self, symbol):
        try:
            d = self._cached(symbol, "targets")
            if d is None:
                t = self._t(symbol)
                if t is None:
                    return None
                d = t.analyst_price_targets or {}
                try:
                    d["n"] = (t.info or {}).get("numberOfAnalystOpinions")
                except Exception:
                    pass
            lo, hi = _f(d.get("low")), _f(d.get("high"))
            if lo is None or hi is None:
                return None
            self.used.add("targets")
            return {"low": lo, "high": hi, "consensus": _f(d.get("mean")), "median": _f(d.get("median")),
                    "analysts": _f(d.get("n")), "as_of": dt.date.today().isoformat(),
                    "source": f"{self.PROVIDER}, analyst price targets ({symbol})", "provider": self.PROVIDER}
        except Exception as e:
            self.log.warning(f"Yahoo price targets {symbol}: {e}")
            return None

    def recommendation(self, symbol):
        """Consensus rating: {key: 'strong_buy'|'buy'|'hold'|'underperform'|'sell', mean: 1-5, n}."""
        try:
            i = self._cached(symbol, "info")
            if i is None:
                t = self._t(symbol)
                if t is None:
                    return None
                i = t.info or {}
            if not i.get("recommendationKey"):
                return None
            return {"key": i.get("recommendationKey"), "mean": _f(i.get("recommendationMean")),
                    "n": _f(i.get("numberOfAnalystOpinions")), "target_mean": _f(i.get("targetMeanPrice"))}
        except Exception as e:
            self.log.warning(f"Yahoo recommendation {symbol}: {e}")
            return None

    def history_long(self, symbol, years=6):
        """Daily closes for several years (own-history multiples)."""
        try:
            c = self._cached(symbol, "history_long")
            if c is not None:
                return sorted((dt.date.fromisoformat(d), float(v)) for d, v in c)
            t = self._t(symbol)
            if t is None:
                return None
            h = t.history(period=f"{years}y", interval="1d", auto_adjust=False)
            rows = sorted((ix.date(), float(v)) for ix, v in h["Close"].items() if v == v)
            if rows:
                self.used.add("history")
            return rows or None
        except Exception as e:
            self.log.warning(f"Yahoo long price history {symbol}: {e}")
            return None

    def splits(self, symbol):
        """[(date, ratio)] stock splits; Yahoo prices are split-adjusted, SEC share counts are not."""
        try:
            c = self._cached(symbol, "splits")
            if c is not None:
                return [(dt.date.fromisoformat(d), float(v)) for d, v in c]
            t = self._t(symbol)
            if t is None:
                return None
            return [(ix.date(), float(v)) for ix, v in t.splits.items() if v and v == v]
        except Exception as e:
            self.log.warning(f"Yahoo splits {symbol}: {e}")
            return None

    def history(self, symbol, days=372):
        try:
            c = self._cached(symbol, "history")
            if c is not None:
                rows = [(dt.date.fromisoformat(d), float(v)) for d, v in c]
            else:
                t = self._t(symbol)
                if t is None:
                    return None
                h = t.history(period="1y", interval="1d", auto_adjust=False)
                rows = [(ix.date(), float(v)) for ix, v in h["Close"].items() if v == v]
            start = dt.date.today() - dt.timedelta(days=days)
            rows = sorted(r for r in rows if r[0] >= start)
            if rows:
                self.used.add("history")
            return rows or None
        except Exception as e:
            self.log.warning(f"Yahoo price history {symbol}: {e}")
            return None

    def fundamentals(self, symbol):
        """Independent trailing figures for cross-checking our SEC numbers ($mm; shares in mm)."""
        try:
            i = self._cached(symbol, "info")
            if i is None:
                t = self._t(symbol)
                if t is None:
                    return None
                i = t.info or {}
            mm = lambda x: _f(x) / 1e6 if _f(x) else None
            out = {"revenue": mm(i.get("totalRevenue")), "ebitda": mm(i.get("ebitda")), "market_cap": mm(i.get("marketCap")),
                   "shares": mm(i.get("sharesOutstanding")), "source": f"Yahoo Finance key statistics ({symbol})"}
            return out if any(v for k, v in out.items() if k != "source") else None
        except Exception as e:
            self.log.warning(f"Yahoo fundamentals for {symbol}: {e}")
            return None

    def profile(self, symbol):
        """Quote fallback in the same shape as Fmp.profile."""
        try:
            i = self._cached(symbol, "info")
            if i is None:
                t = self._t(symbol)
                if t is None:
                    return None
                i = t.info or {}
            price = _f(i.get("currentPrice") or i.get("regularMarketPrice"))
            if price is None:
                return None
            self.used.add("profile")
            exch = {"NYQ": "NYSE", "NMS": "NASDAQ", "NGM": "NASDAQ", "NCM": "NASDAQ", "NAS": "NASDAQ", "ASE": "NYSE American",
                    "PCX": "NYSE Arca", "BTS": "Cboe BZX"}.get(i.get("exchange"), i.get("exchange"))
            return {"symbol": symbol, "name": i.get("longName") or i.get("shortName"), "exchange": exch,
                    "sector": i.get("sector"), "industry": i.get("industry"), "currency": i.get("currency"),
                    "price": price, "beta": _f(i.get("beta")), "market_cap": _f(i.get("marketCap")),
                    "low52": _f(i.get("fiftyTwoWeekLow")), "high52": _f(i.get("fiftyTwoWeekHigh")),
                    "avg_volume": _f(i.get("averageVolume")),
                    "last_dividend": _f(i.get("dividendRate")) / 4 if _f(i.get("dividendRate")) else None,
                    "description": i.get("longBusinessSummary"), "ceo": None, "employees": i.get("fullTimeEmployees"),
                    "city": i.get("city"), "state": i.get("state"), "ipo_date": None, "website": i.get("website"),
                    "as_of": dt.date.today().isoformat(), "source": f"{self.PROVIDER} quote ({symbol})", "provider": self.PROVIDER}
        except Exception as e:
            self.log.warning(f"Yahoo quote {symbol}: {e}")
            return None


def _add_years(d, n):
    try:
        return d.replace(year=d.year + n)
    except ValueError:  # 29 February
        return d.replace(year=d.year + n, day=28)
