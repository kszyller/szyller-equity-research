"""Market and macro data (v2).
FMP: company profile (works for all US symbols on the free plan), peers, estimates/targets/history when the plan allows.
Stooq: price-history fallback. FRED: 10-year Treasury (DGS10) and S&P 500 (SP500). Damodaran: implied equity risk premium.
Every value carries its source and as-of date; anything a plan blocks is reported, never invented."""
import csv
import datetime as dt
import gzip
import io
import json
import re
from pathlib import Path
import requests

FMP = "https://financialmodelingprep.com/stable/{ep}"
FRED = "https://api.stlouisfed.org/fred/series/observations"
DAMODARAN_HOME = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/home.htm"
DAMODARAN_HIST = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/histimpl.html"
STOOQ = "https://stooq.com/q/d/l/?s={sym}.us&i=d"


def _num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


class Fmp:
    def __init__(self, key, log, cache_dir=None, day_cache=None):
        if not key:
            raise ValueError("FMP_API_KEY is blank in Szyller_API_Keys.env")
        self.key, self.log = key, log
        self.cache = Path(cache_dir) if cache_dir else None
        # same-day disk cache: the free plan allows ~250 calls a day, so repeat runs reuse today's answers
        self.day_cache = Path(day_cache) / dt.date.today().isoformat() if day_cache else None
        self.blocked = []  # endpoints the plan refused, for the data-quality report
        self.refused = {}  # endpoint -> number of symbols refused (HTTP 402: not on the plan)
        self.rate_limited = False

    def _day_file(self, ep, symbol, params):
        if not self.day_cache:
            return None
        extra = "_".join(f"{k}{v}" for k, v in sorted(params.items()) if k not in ("symbol", "apikey"))
        return self.day_cache / f"{symbol}_{ep.replace('/', '_')}_{extra}.json"

    def get(self, ep, symbol, **params):
        import szyller_record as _rec
        if _rec.active() and not self.cache:
            return _rec.memo("fmp", [ep, symbol, sorted(params.items())], lambda: self._get(ep, symbol, **params))
        return self._get(ep, symbol, **params)

    def _get(self, ep, symbol, **params):
        if self.cache:
            p = self.cache / symbol / f"fmp_{ep.replace('/', '_')}.json.gz"
            if p.exists():
                d = json.load(gzip.open(p, "rt", encoding="utf-8"))
                return d.get("body") if d.get("status") == 200 and isinstance(d.get("body"), (list, dict)) else None
        f = self._day_file(ep, symbol, params)
        if f and f.exists():
            try:
                d = json.loads(f.read_text(encoding="utf-8"))
                return d.get("body") if d.get("status") == 200 else None
            except Exception:
                pass
        if self.rate_limited or (self.refused.get(ep, 0) >= 2 and ep not in ("profile", "stock-peers")):
            return None  # daily limit hit, or this endpoint is not on the plan: don't waste calls
        params.update(symbol=symbol, apikey=self.key)
        try:
            r = requests.get(FMP.format(ep=ep), params=params, timeout=30)
        except requests.RequestException as e:
            self.log.warning(f"FMP {ep} {symbol}: {e}")
            return None
        if r.status_code != 200:
            self.blocked.append(f"{ep} ({symbol}): HTTP {r.status_code}")
            if r.status_code == 429:
                self.rate_limited = True
            elif r.status_code in (401, 402, 403):
                self.refused[ep] = self.refused.get(ep, 0) + 1
                if f:
                    f.parent.mkdir(parents=True, exist_ok=True)
                    f.write_text(json.dumps({"status": r.status_code}), encoding="utf-8")
            return None
        try:
            data = r.json()
        except ValueError:
            self.blocked.append(f"{ep} ({symbol}): non-JSON reply")
            return None
        if isinstance(data, dict) and ("Error Message" in data or "error" in data):
            self.blocked.append(f"{ep} ({symbol}): {str(data)[:80]}")
            if "limit" in str(data).lower():
                self.rate_limited = True
            return None
        if f:
            try:
                f.parent.mkdir(parents=True, exist_ok=True)
                f.write_text(json.dumps({"status": 200, "body": data}), encoding="utf-8")
            except OSError:
                pass
        return data

    def profile(self, symbol):
        d = self.get("profile", symbol)
        if not d:
            return None
        p = d[0] if isinstance(d, list) else d
        lo = hi = None
        m = re.match(r"\s*([\d.]+)\s*-\s*([\d.]+)", p.get("range") or "")
        if m:
            lo, hi = float(m.group(1)), float(m.group(2))
        return {"symbol": symbol, "name": p.get("companyName"), "exchange": p.get("exchange") or p.get("exchangeShortName"),
                "sector": p.get("sector"), "industry": p.get("industry"), "currency": p.get("currency"),
                "price": _num(p.get("price")), "beta": _num(p.get("beta")), "market_cap": _num(p.get("marketCap")),
                "low52": lo, "high52": hi, "avg_volume": _num(p.get("averageVolume") or p.get("volAvg")),
                "last_dividend": _num(p.get("lastDividend") or p.get("lastDiv")), "description": p.get("description"),
                "ceo": p.get("ceo"), "employees": p.get("fullTimeEmployees"), "city": p.get("city"), "state": p.get("state"),
                "ipo_date": p.get("ipoDate"), "website": p.get("website"),
                "as_of": dt.date.today().isoformat(), "source": f"Financial Modeling Prep company profile ({symbol})"}

    def peers(self, symbol):
        import szyller_record as _rec
        return _rec.memo("fmp_peers", symbol, lambda: self._peers(symbol), default=[])

    def _peers(self, symbol):
        """Provider peer list. Kept on disk for 45 days (peer lists rarely change), so a day when the
        free plan's limit is used up still has good peers."""
        store = self.day_cache.parent.parent / "peers" / f"{symbol}.json" if self.day_cache else None
        if store and store.exists():
            try:
                d = json.loads(store.read_text(encoding="utf-8"))
                if (dt.date.today() - dt.date.fromisoformat(d["date"])).days <= 45 and d.get("peers"):
                    return d["peers"]
            except Exception:
                pass
        d = self.get("stock-peers", symbol) or []
        out = [x.get("symbol") for x in d if x.get("symbol") and x.get("symbol") != symbol]
        if store and out:
            try:
                store.parent.mkdir(parents=True, exist_ok=True)
                store.write_text(json.dumps({"date": dt.date.today().isoformat(), "peers": out}), encoding="utf-8")
            except OSError:
                pass
        if not out and store and store.exists():  # stale list beats none
            try:
                return json.loads(store.read_text(encoding="utf-8")).get("peers") or []
            except Exception:
                pass
        return out

    def estimates(self, symbol):
        """Annual consensus estimates (sorted by fiscal date). None if the plan blocks it."""
        d = self.get("analyst-estimates", symbol, period="annual", limit=5)
        if not d:
            return None
        if not self.cache:  # the plan caps a reply at 5 years (furthest first): page 1 adds the nearer years
            d2 = self.get("analyst-estimates", symbol, period="annual", limit=5, page=1)
            if isinstance(d2, list):
                seen = {x.get("date") for x in d}
                d = d + [x for x in d2 if x.get("date") not in seen]
        return sorted(d, key=lambda x: x.get("date", ""))

    def price_targets(self, symbol):
        d = self.get("price-target-consensus", symbol)
        if not d:
            return None
        p = d[0] if isinstance(d, list) else d
        lo, hi = _num(p.get("targetLow")), _num(p.get("targetHigh"))
        if lo is None or hi is None:
            return None
        return {"low": lo, "high": hi, "consensus": _num(p.get("targetConsensus")), "as_of": dt.date.today().isoformat(),
                "source": f"Financial Modeling Prep price target consensus ({symbol})"}

    def history(self, symbol, days=372):
        start = (dt.date.today() - dt.timedelta(days=days)).isoformat()
        d = self.get("historical-price-eod/light", symbol, **{"from": start})
        if d:
            rows = [(dt.date.fromisoformat(x["date"]), float(x.get("price") or x.get("close"))) for x in d if x.get("date")]
            return sorted(rows), "Financial Modeling Prep"
        return None, None


def stooq_history(symbol, log, days=372):
    try:
        r = requests.get(STOOQ.format(sym=symbol.lower().replace(".", "-")), timeout=30, headers={"User-Agent": "Mozilla/5.0"})
        if r.status_code != 200 or "Date" not in r.text[:50]:
            return None
        start = dt.date.today() - dt.timedelta(days=days)
        rows = []
        for row in csv.DictReader(io.StringIO(r.text)):
            d = dt.date.fromisoformat(row["Date"])
            if d >= start and row.get("Close"):
                rows.append((d, float(row["Close"])))
        return rows or None
    except Exception as e:
        log.warning(f"Stooq price history failed for {symbol}: {e}")
        return None


def fred_series(key, series, log, limit=400, cache=None):
    if cache and (Path(cache) / f"_fred_{series.lower()}.json.gz").exists():
        data = json.load(gzip.open(Path(cache) / f"_fred_{series.lower()}.json.gz", "rt"))
    else:
        r = requests.get(FRED, params={"series_id": series, "api_key": key, "file_type": "json", "sort_order": "desc", "limit": limit}, timeout=30)
        r.raise_for_status()
        data = r.json()
    out = []
    for o in data.get("observations", []):
        v = _num(o.get("value"))
        if v is not None:
            out.append((dt.date.fromisoformat(o["date"]), v))
    return sorted(out)


def treasury_10y(fred_key, log, cache=None):
    if not fred_key:
        raise ValueError("FRED_API_KEY is blank in Szyller_API_Keys.env")
    obs = fred_series(fred_key, "DGS10", log, 30, cache)
    if not obs:
        raise ValueError("FRED returned no recent DGS10 observation")
    d, v = obs[-1]
    return {"value": v / 100, "date": d.isoformat(), "source": "FRED, Federal Reserve Bank of St. Louis, series DGS10",
            "link": "https://fred.stlouisfed.org/series/DGS10"}


def damodaran_erp(log, cache=None):
    """Current implied ERP from Damodaran's home page; fallback: start-of-year value from his historical table."""
    def fetch(url, cached_name):
        if cache and (Path(cache) / f"{cached_name}.json.gz").exists():
            return json.load(gzip.open(Path(cache) / f"{cached_name}.json.gz", "rt")).get("html", "")
        return requests.get(url, timeout=30, headers={"User-Agent": "Mozilla/5.0"}).text
    try:
        text = re.sub(r"\s+", " ", re.sub(r"<[^>]+>|&nbsp;", " ", fetch(DAMODARAN_HOME, "_damodaran_home_htm")))
        m = re.search(r"Implied (?:ERP|Equity Risk Premium|premium)[^%]{0,80}?(?:on|as of)\s+([A-Za-z]+\.?\s+\d{1,2},?\s+\d{4})[^%]{0,40}?([\d.]+)\s*%", text, re.I)
        if m:
            return {"value": float(m.group(2)) / 100, "date": m.group(1), "link": DAMODARAN_HOME,
                    "source": f"Damodaran implied equity risk premium, {m.group(1)}"}
    except Exception as e:
        log.warning(f"Damodaran home page fetch failed: {e}")
    try:
        h = fetch(DAMODARAN_HIST, "_damodaran_histimpl")
        rows = []
        for r in re.findall(r"<tr[^>]*>(.*?)</tr>", h, flags=re.S | re.I):
            cells = [re.sub(r"<[^>]+>|&nbsp;", "", c).strip() for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", r, flags=re.S | re.I)]
            if cells and re.fullmatch(r"(19|20)\d\d", cells[0] or "") and cells[-1].endswith("%"):
                rows.append(cells)
        if rows:
            year, val = int(rows[-1][0]), float(rows[-1][-1].rstrip("%")) / 100
            return {"value": val, "date": f"January 1, {year + 1}", "link": DAMODARAN_HIST,
                    "source": f"Damodaran implied equity risk premium at the start of {year + 1} (historical implied ERP table)"}
    except Exception as e:
        log.warning(f"Damodaran historical table fetch failed: {e}")
    log.warning("Equity risk premium: live fetch failed; using stored 4.20% (Damodaran, Oct 1, 2026)")
    return {"value": 0.042, "date": "October 1, 2026", "link": DAMODARAN_HOME, "fallback": True,
            "source": "Damodaran implied ERP of 4.20% on Oct 1, 2026 (stored fallback; live fetch failed)"}
