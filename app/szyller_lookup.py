"""Company search over the SEC's list of every U.S.-listed company (company_tickers.json).
search() ranks matches for a typed ticker or company name; nothing outside that list can be analysed."""
import difflib
import re

_SUFFIX = re.compile(r"\b(INC|INCORPORATED|CORP|CORPORATION|CO|COMPANY|COMPANIES|LTD|LIMITED|PLC|HOLDINGS?|GROUP|SA|NV|AG|LP|LLC|"
                     r"THE|CLASS [A-Z]|COM|NEW|DE|/DE/|/MD/)\b")


def norm(s):
    s = (s or "").upper().replace("&", " AND ")
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = _SUFFIX.sub(" ", s)
    return re.sub(r"\s+", " ", s).strip()


def search(tickers, query, n=6):
    """tickers: the SEC dict {"0": {"cik_str", "ticker", "title"}, ...}, ordered roughly by company size.
    Returns up to n dicts {ticker, title, cik, score}; score 100 = exact ticker."""
    q = (query or "").strip()
    if not q:
        return []
    Q, nq = q.upper(), norm(q)
    rows = list(tickers.values())
    best = {}

    def put(rank, row, score):
        cik = int(row["cik_str"])
        cur = best.get(cik)
        if cur is None or score > cur["score"] or (score == cur["score"] and len(row["ticker"]) < len(cur["ticker"])):
            best[cik] = {"ticker": row["ticker"].upper(), "title": row["title"], "cik": cik, "score": score, "rank": rank}

    for i, r in enumerate(rows):
        t = r["ticker"].upper()
        if t in (Q, Q.replace(".", "-"), Q.replace("-", "."), Q.replace(" ", "")):
            put(i, r, 100)
            continue
        if not nq:
            continue
        nt = norm(r["title"])
        if nt == nq:
            put(i, r, 95)
        elif nt.startswith(nq + " ") or (len(nq) >= 3 and nt.startswith(nq)):
            put(i, r, 88)
        elif f" {nq} " in f" {nt} ":
            put(i, r, 80)
        elif len(nq) >= 4 and nq in nt:
            put(i, r, 65)
        elif len(nq) >= 4 and nt.replace(" ", "").startswith(nq.replace(" ", "")):
            put(i, r, 85)   # "JP Morgan" -> "JPMORGAN CHASE"
    if not best:  # typo: fuzzy match on names and tickers
        names = {}
        for i, r in enumerate(rows):
            names.setdefault(norm(r["title"]), (i, r))
        for nm in difflib.get_close_matches(nq, list(names), n=n, cutoff=0.72):
            i, r = names[nm]
            put(i, r, int(50 + 30 * difflib.SequenceMatcher(None, nq, nm).ratio()) - 10)
        tick = {r["ticker"].upper(): (i, r) for i, r in enumerate(rows)}
        for tk in difflib.get_close_matches(Q, list(tick), n=3, cutoff=0.75):
            i, r = tick[tk]
            put(i, r, 45)
    out = sorted(best.values(), key=lambda x: (-x["score"], x["rank"]))
    return out[:n]


def is_exact(results):
    return bool(results) and results[0]["score"] == 100
