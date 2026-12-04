"""Reasonableness checks and a confidence grade for every valuation.

Two kinds of test:
- data checks: our SEC-based figures against an independent source (Yahoo Finance). A failure means a data problem,
  which caps confidence at Low, because every number downstream inherits it.
- valuation checks: is the answer internally consistent and plausible against the market (do the methods agree, is the
  target outside every analyst's range, does the terminal value assume a re-rating, is the expected return extreme).

Confidence: High = everything passes; Medium = one or two valuation warnings; Low = a data failure, three or more
warnings, or methods that disagree by more than 2.5x. The grade is shown next to the rating everywhere.
"""


def _ok(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def _chk(out, kind, name, status, detail):
    out.append({"kind": kind, "name": name, "status": status, "detail": detail})


def evaluate(m, summary, indep=None, ltm=None, n_peers=0, live=True, hist_margins=None):
    """m: read_model output; summary: run summary (rating, pt, price, total_return, consensus_*);
    indep: independent figures {revenue, ebitda, market_cap, shares} (Yahoo, $mm / mm) or None;
    ltm: our LTM {revenue, ebitda}; live: False in backtests (no independent data as of a past date)."""
    out = []
    price, pt, tr = summary.get("price"), summary.get("pt"), summary.get("total_return")

    # ---------------- data checks (live runs only)
    if live and indep:
        shares = (m.get("market") or {}).get("basic_shares")
        if _ok(indep.get("market_cap")) and _ok(shares) and _ok(price) and shares > 0:
            ours = price * shares
            r = ours / indep["market_cap"]
            _chk(out, "data", "Share count", "pass" if 0.85 <= r <= 1.15 else "fail",
                 f"price x our SEC share count = ${ours / 1000:,.1f}bn vs ${indep['market_cap'] / 1000:,.1f}bn market cap "
                 f"from Yahoo Finance ({r - 1:+.0%})")
        if _ok(indep.get("revenue")) and _ok((ltm or {}).get("revenue")) and indep["revenue"] > 0:
            r = ltm["revenue"] / indep["revenue"]
            _chk(out, "data", "Revenue", "pass" if 0.9 <= r <= 1.1 else "fail",
                 f"our last-twelve-months revenue ${ltm['revenue']:,.0f}mm vs ${indep['revenue']:,.0f}mm from Yahoo Finance ({r - 1:+.0%})")
        if _ok(indep.get("ebitda")) and _ok((ltm or {}).get("ebitda")) and indep["ebitda"] > 0 and ltm["ebitda"] > 0:
            r = ltm["ebitda"] / indep["ebitda"]
            _chk(out, "data", "EBITDA", "pass" if 0.75 <= r <= 1.33 else "warn",
                 f"our LTM EBITDA ${ltm['ebitda']:,.0f}mm vs ${indep['ebitda']:,.0f}mm from Yahoo Finance ({r - 1:+.0%}; "
                 "definitions differ, e.g. stock-based pay and one-offs)")

    # ---------------- valuation checks
    dcf = m.get("dcf") or {}
    vals = {"perpetuity DCF": (dcf.get("pgm") or {}).get("price"), "exit-multiple DCF": (dcf.get("exit") or {}).get("price"),
            "comparables": summary.get("comps")}
    good = {k: v for k, v in vals.items() if _ok(v) and v > 0}
    if len(good) >= 2:
        hi_k, lo_k = max(good, key=good.get), min(good, key=good.get)
        spread = good[hi_k] / good[lo_k]
        _chk(out, "valuation", "Methods agree", "pass" if spread <= 1.6 else "warn",
             f"{hi_k} ${good[hi_k]:,.0f} vs {lo_k} ${good[lo_k]:,.0f} ({spread:.1f}x apart)")
    else:
        spread = None
    lo, hi, n = summary.get("consensus_low"), summary.get("consensus_high"), summary.get("consensus_n")
    if _ok(pt) and _ok(lo) and _ok(hi) and hi > 0:
        inside = lo * 0.95 <= pt <= hi * 1.05
        _chk(out, "valuation", "Within analysts' range", "pass" if inside else "warn",
             f"our ${pt:,.2f} vs analyst targets ${lo:,.0f}-${hi:,.0f}" + (f" ({int(n)} analysts)" if _ok(n) else "")
             + ("" if inside else ("; above every analyst" if pt > hi else "; below every analyst")))
    if _ok(tr):
        _chk(out, "valuation", "Plausible return", "pass" if abs(tr) <= 0.5 else "warn",
             f"expected 12-month total return {tr:+.0%}" + ("" if abs(tr) <= 0.5 else "; returns this large are rare, so review the inputs"))
    exitm = (dcf.get("exit") or {}).get("g_or_mult")
    cur = None
    mk = m.get("market") or {}
    if _ok(mk.get("ev")) and _ok((ltm or {}).get("ebitda")) and ltm["ebitda"] > 0:
        cur = (mk["ev"] / 1e6 if mk["ev"] > 1e7 else mk["ev"]) / ltm["ebitda"]
    if _ok(exitm) and _ok(cur) and cur > 0:
        r = exitm / cur
        _chk(out, "valuation", "No re-rating assumed", "pass" if r <= 1.35 else "warn",
             f"year-5 exit multiple {exitm:.1f}x vs {cur:.1f}x EV/EBITDA today"
             + ("" if r <= 1.35 else "; the exit-multiple DCF assumes the market pays a much higher multiple than today"))
    tvs = (dcf.get("pgm") or {}).get("tv_share")
    if _ok(tvs):
        _chk(out, "valuation", "Terminal value share", "pass" if tvs <= 0.85 else "warn",
             f"terminal value is {tvs:.0%} of the perpetuity DCF" + ("" if tvs <= 0.85 else "; the value rests mostly on the distant future"))
    hm = [x for x in (hist_margins or []) if _ok(x)]
    if len(hm) >= 4:
        med = sorted(hm[:-1])[len(hm[:-1]) // 2]
        last = hm[-1]
        peak = med > 0 and last > med * 1.4 and last - med > 0.05
        trough = med > 0 and last < med * 0.6 and med - last > 0.05
        _chk(out, "valuation", "Normal point in the cycle", "warn" if (peak or trough) else "pass",
             f"latest EBITDA margin {last:.0%} vs {med:.0%} median of the prior years"
             + ("; profits look cyclically high, and forecasts built on them may overstate value" if peak else
                "; profits look cyclically depressed, and forecasts built on them may understate value" if trough else ""))
    _chk(out, "valuation", "Enough peers", "pass" if n_peers >= 4 else "warn",
         f"{n_peers} comparable companies" + ("" if n_peers >= 4 else "; comparables are thin"))
    chk = ((m.get("checks") or {}).get("status") or "")
    if chk:
        _chk(out, "valuation", "Model integrity", "pass" if chk.startswith(("ALL OK", "OK")) else "fail",
             f"Excel integrity checks: {chk}")

    data_fail = [c for c in out if c["kind"] == "data" and c["status"] == "fail"]
    fails = [c for c in out if c["status"] == "fail"]
    warns = [c for c in out if c["status"] == "warn"]
    if data_fail or fails or len(warns) >= 3 or (spread and spread > 2.5):
        grade = "Low"
    elif warns:
        grade = "Medium"
    else:
        grade = "High"
    reasons = [c["name"].lower() + ": " + c["detail"] for c in fails + warns]
    return {"grade": grade, "checks": out, "passed": sum(c["status"] == "pass" for c in out), "total": len(out),
            "reasons": reasons}
