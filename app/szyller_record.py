"""Record / replay of every network reply, for research and testing.

SZYLLER_RECORD=<folder>  every reply (SEC, FMP, FRED, Damodaran through `requests`; Yahoo through yfinance) is saved,
                         and a reply already saved is reused (so a long research run fetches each thing once).
SZYLLER_REPLAY=<folder>  nothing goes to the network: replies come from the folder; a missing one is logged and fails.

Installed by szyller_config on import, so it applies to the app, the backtest and the scorecard alike.
API keys are never stored: they are dropped from the request key, and replies never contain them.
"""
import gzip
import hashlib
import json
import os
import threading
from pathlib import Path

_SECRET_PARAMS = {"apikey", "api_key", "key", "token"}
_lock = threading.Lock()
_installed = False
_dir = None
_mode = None
MISSES = []


def _key(kind, url, params=None, extra=None):
    p = {k: v for k, v in sorted((params or {}).items()) if k.lower() not in _SECRET_PARAMS}
    raw = json.dumps([kind, url.split("?")[0] if "apikey=" in url else url, p, extra], sort_keys=True, default=str)
    return hashlib.sha1(raw.encode()).hexdigest()


def _path(h):
    return _dir / h[:2] / f"{h}.json.gz"


def _load(h):
    p = _path(h)
    if p.exists():
        try:
            with gzip.open(p, "rt", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None
    return None


def _save(h, obj):
    p = _path(h)
    with _lock:
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_suffix(".tmp")
        with gzip.open(tmp, "wt", encoding="utf-8") as f:
            json.dump(obj, f, default=str)
        os.replace(tmp, p)


class _Resp:
    def __init__(self, d):
        self.status_code = d.get("status", 200)
        self.text = d.get("text", "")
        self.content = self.text.encode("utf-8")
        self.url = d.get("url", "")
        self.headers = {}
        self.ok = 200 <= self.status_code < 400

    def json(self):
        return json.loads(self.text)

    def raise_for_status(self):
        if not self.ok:
            import requests
            raise requests.HTTPError(f"{self.status_code} (replayed) for {self.url}")


def _wrap_get(orig, bound):
    def get(*args, **kw):
        a = list(args)
        if bound:
            a = a[1:]
        url = a[0] if a else kw.get("url")
        params = kw.get("params")
        h = _key("http", url, params)
        d = _load(h)
        if d is not None:
            return _Resp(d)
        if _mode == "replay":
            MISSES.append(url)
            return _Resp({"status": 599, "text": "", "url": url})
        r = orig(*args, **kw)
        if r.status_code in (200, 404):  # never store a refusal or throttle reply (403/429): a later run should retry
            _save(h, {"status": r.status_code, "text": r.text, "url": r.url.split("apikey=")[0].split("api_key=")[0]})
        return r
    return get


# ------------------------------------------------------------------ yfinance
def _df_to(df):
    return {"index": [ix.isoformat() for ix in df.index], "columns": [str(c) for c in df.columns],
            "data": [[None if v != v else (float(v) if isinstance(v, (int, float)) else v) for v in row] for row in df.itertuples(index=False)]}


def _df_from(d):
    import pandas as pd
    idx = pd.to_datetime(d["index"], utc=True)
    try:
        idx = idx.tz_convert("America/New_York")
    except Exception:
        pass
    return pd.DataFrame(d["data"], index=idx, columns=d["columns"])


def _series_to(s):
    return [[ix.isoformat(), float(v)] for ix, v in s.items() if v == v]


def _series_from(rows):
    import pandas as pd
    if not rows:
        return pd.Series(dtype=float)
    idx = pd.to_datetime([r[0] for r in rows], utc=True)
    try:
        idx = idx.tz_convert("America/New_York")
    except Exception:
        pass
    return pd.Series([r[1] for r in rows], index=idx)


class _Ticker:
    """Stand-in for yfinance.Ticker that records or replays history, splits, info and analyst data."""

    def __init__(self, symbol, *a, **k):
        self.symbol = symbol
        self._real = None
        self._a, self._k = a, k

    def _r(self):
        if self._real is None:
            self._real = _ORIG_TICKER(self.symbol, *self._a, **self._k)
        return self._real

    def _cached(self, what, extra, fetch, enc, dec):
        h = _key("yf", self.symbol, None, [what, extra])
        d = _load(h)
        if d is not None:
            if d.get("error"):
                raise RuntimeError(d["error"])
            return dec(d["v"])
        if _mode == "replay":
            MISSES.append(f"yahoo {self.symbol} {what} {extra}")
            raise RuntimeError(f"not recorded: yahoo {self.symbol} {what}")
        v = fetch()   # errors (often a passing rate limit) are not stored, so a later run tries again
        try:
            empty = len(v) == 0
        except TypeError:
            empty = not v
        if not empty:
            _save(h, {"v": enc(v)})
        return v

    def history(self, *a, **k):
        return self._cached("history", [a, sorted(k.items())], lambda: self._r().history(*a, **k), _df_to, _df_from)

    @property
    def splits(self):
        return self._cached("splits", None, lambda: self._r().splits, _series_to, _series_from)

    @property
    def dividends(self):
        return self._cached("dividends", None, lambda: self._r().dividends, _series_to, _series_from)

    @property
    def info(self):
        return self._cached("info", None, lambda: self._r().info or {}, lambda v: v, lambda v: v)

    @property
    def analyst_price_targets(self):
        return self._cached("targets", None, lambda: self._r().analyst_price_targets or {}, lambda v: v, lambda v: v)

    def __getattr__(self, name):  # anything else (estimates tables): live only
        if _mode == "replay":
            raise RuntimeError(f"not recorded: yahoo {self.symbol} {name}")
        return getattr(self._r(), name)


_ORIG_TICKER = None


def active():
    return _mode is not None


def memo(kind, key, fn, default=None):
    """Function-level record/replay for answers that may come from the app's own disk caches (so no network call
    would otherwise be seen). Outside research runs it just calls fn()."""
    if _mode is None:
        return fn()
    h = _key("memo", kind, None, key)
    d = _load(h)
    if d is not None:
        return d.get("v")
    if _mode == "replay":
        MISSES.append(f"{kind} {key}")
        return default
    v = fn()
    _save(h, {"v": v})
    return v


def install(folder, mode):
    """mode: 'record' or 'replay'."""
    global _installed, _dir, _mode, _ORIG_TICKER
    if _installed:
        return
    _dir, _mode = Path(folder), mode
    _dir.mkdir(parents=True, exist_ok=True)
    import requests
    requests.get = _wrap_get(requests.get, False)
    requests.Session.get = _wrap_get(requests.Session.get, True)
    try:
        import yfinance as yf
        _ORIG_TICKER = yf.Ticker
        yf.Ticker = _Ticker
    except ImportError:
        pass
    _installed = True


def install_from_env():
    if os.environ.get("SZYLLER_REPLAY"):
        install(os.environ["SZYLLER_REPLAY"], "replay")
    elif os.environ.get("SZYLLER_RECORD"):
        install(os.environ["SZYLLER_RECORD"], "record")
