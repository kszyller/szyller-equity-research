"""One-time collector: caches raw SEC, FMP, FRED and Damodaran responses for a set of test companies,
so the data layer can be developed and tested against real filings. Saves to cache/raw/<TICKER>/."""
import datetime as dt
import gzip
import json
import sys
import time
import traceback
import requests
from szyller_config import ROOT, load_keys

TICKERS = ["CAT", "AAPL", "MSFT", "KO", "JNJ", "HD", "NVDA", "XOM", "DE", "UNP", "ODFL", "RIVN", "JPM"]
CACHE = ROOT / "cache" / "raw"
FMP = "https://financialmodelingprep.com/stable/"
year_ago = (dt.date.today() - dt.timedelta(days=372)).isoformat()
FMP_ENDPOINTS = [
    ("profile", {}), ("quote", {}),
    ("income-statement", {"period": "annual", "limit": 6}),
    ("balance-sheet-statement", {"period": "annual", "limit": 6}),
    ("cash-flow-statement", {"period": "annual", "limit": 6}),
    ("balance-sheet-statement_quarter", {"period": "quarter", "limit": 2}),
    ("key-metrics", {"period": "annual", "limit": 5}),
    ("enterprise-values", {"period": "annual", "limit": 5}),
    ("stock-peers", {}), ("analyst-estimates", {"period": "annual", "limit": 4}),
    ("price-target-consensus", {}), ("grades-consensus", {}),
    ("historical-price-eod/light", {"from": year_ago}), ("shares-float", {}),
]


def save(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    with gzip.open(str(path) + ".gz", "wt", encoding="utf-8") as f:
        json.dump(obj, f)


def main():
    keys = load_keys()
    ua = keys.get("SEC_USER_AGENT", "")
    sec = requests.Session(); sec.headers.update({"User-Agent": ua, "Accept-Encoding": "gzip, deflate"})
    status = []
    tick = sec.get("https://www.sec.gov/files/company_tickers.json", timeout=30).json()
    save(CACHE / "_sec_company_tickers.json", tick)
    lookup = {v["ticker"].upper(): int(v["cik_str"]) for v in tick.values()}
    for i, t in enumerate(TICKERS, 1):
        print(f"[{i}/{len(TICKERS)}] {t}")
        d = CACHE / t
        cik = lookup.get(t)
        if not cik:
            status.append((t, "sec", "no CIK")); continue
        for name, url in [("sec_submissions", f"https://data.sec.gov/submissions/CIK{cik:010d}.json"),
                          ("sec_companyfacts", f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json")]:
            r = sec.get(url, timeout=60); time.sleep(0.2)
            status.append((t, name, r.status_code))
            if r.status_code == 200:
                save(d / f"{name}.json", r.json())
        for ep, params in FMP_ENDPOINTS:
            real_ep = ep.split("_")[0]
            p = dict(params, symbol=t, apikey=keys.get("FMP_API_KEY", ""))
            try:
                r = requests.get(FMP + real_ep, params=p, timeout=30)
                body = r.json() if r.headers.get("content-type", "").startswith("application/json") else r.text[:500]
            except Exception as e:
                status.append((t, "fmp_" + ep, f"exception {e}")); continue
            status.append((t, "fmp_" + ep, r.status_code if r.status_code != 200 else f"200 ({len(body) if isinstance(body, list) else 'obj'})"))
            save(d / f"fmp_{ep.replace('/', '_')}.json", {"status": r.status_code, "body": body})
            time.sleep(0.25)
    # macro
    for name, url, params in [
        ("fred_dgs10", "https://api.stlouisfed.org/fred/series/observations",
         {"series_id": "DGS10", "api_key": keys.get("FRED_API_KEY", ""), "file_type": "json", "sort_order": "desc", "limit": 30}),
    ]:
        r = requests.get(url, params=params, timeout=30); status.append(("_macro", name, r.status_code))
        save(CACHE / f"_{name}.json", r.json() if r.status_code == 200 else {"status": r.status_code, "text": r.text[:500]})
    for name, url in [("damodaran_home", "https://pages.stern.nyu.edu/~adamodar/"),
                      ("damodaran_implpr", "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/implpr.html"),
                      ("damodaran_histimpl", "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/histimpl.html")]:
        try:
            r = requests.get(url, timeout=30, headers={"User-Agent": "Mozilla/5.0"})
            status.append(("_macro", name, r.status_code))
            save(CACHE / f"_{name}.json", {"status": r.status_code, "html": r.text})
        except Exception as e:
            status.append(("_macro", name, f"exception {e}"))
    with open(ROOT / "cache" / "collect_status.txt", "w", encoding="utf-8") as f:
        for row in status:
            f.write("\t".join(str(x) for x in row) + "\n")
    print("\nDONE. Tell Claude the collection finished.")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print("FAILED:", e); traceback.print_exc()
        (ROOT / "cache").mkdir(exist_ok=True)
        (ROOT / "cache" / "collect_error.txt").write_text(traceback.format_exc(), encoding="utf-8")
