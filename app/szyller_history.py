"""Own-history valuation: the company's average multiples at its last five fiscal year-ends.
Used as a reference bar on the football field (how the market has valued this company before),
which matters most for companies that consistently trade at a premium or discount to peers."""
import bisect
import datetime as dt
import statistics


def price_on(hist, day):
    """Last close on or before `day` (within 10 days), from a sorted list of (date, close)."""
    dates = [d for d, _ in hist]
    i = bisect.bisect_right(dates, day) - 1
    if i < 0 or (day - dates[i]).days > 10:
        return None
    return hist[i][1]


def own_multiples(fin, hist, splits, max_ev_ebitda=60, max_pe=80):
    """Returns {"ev_ebitda": avg, "pe": avg, "years": [...]} or None when fewer than 3 usable years."""
    if not hist or splits is None:
        return None
    hist = sorted(hist)
    years = []
    for end in fin["period_ends"][-5:]:
        r = fin["rows"][end]
        d = dt.date.fromisoformat(end)
        px = price_on(hist, d)
        sh = r.get("dil_shares")
        if not px or not sh:
            continue
        for sd, ratio in splits or []:  # restate SEC share counts to today's split basis, like the prices
            if sd > d and ratio > 0:
                sh *= ratio
        ebitda = (r["ebit"] + r["da"]) if r.get("ebit") is not None and r.get("da") is not None else None
        ev = px * sh + (r.get("debt") or 0) - (r.get("cash_sti") or 0)
        eps = r["net_income"] / sh if r.get("net_income") is not None else None
        evm = ev / ebitda if ebitda and ebitda > 0 else None
        pe = px / eps if eps and eps > 0 else None
        years.append({"fy_end": end, "price": px, "ev_ebitda": evm if evm and evm <= max_ev_ebitda else None,
                      "pe": pe if pe and pe <= max_pe else None})
    evs = [y["ev_ebitda"] for y in years if y["ev_ebitda"]]
    pes = [y["pe"] for y in years if y["pe"]]
    if len(evs) < 3 and len(pes) < 3:
        return None
    return {"ev_ebitda": statistics.median(evs) if len(evs) >= 3 else None,
            "pe": statistics.median(pes) if len(pes) >= 3 else None, "years": years}


def roic_history(fin, captive_debt=0.0, years=3):
    """Return on invested capital per fiscal year from 10-K figures.

    NOPAT = EBIT x (1 - effective tax rate, clipped to 10-35%); invested capital = equity + debt - cash & ST investments
    - captive-finance debt (which funds customer loans, not operations), averaged over the opening and closing balance.
    Returns {"median": x, "years": [{"fy_end", "roic", "ic"}]} or None when fewer than 2 years are measurable.
    """
    ends = sorted(fin["period_ends"])
    rows = fin["rows"]

    def ic(end):
        r = rows[end]
        if r.get("_equity") is None or r.get("debt") is None:
            return None
        return r["_equity"] + (r.get("debt") or 0) - (r.get("cash_sti") or 0) - (captive_debt or 0)

    out = []
    for prev, end in zip(ends, ends[1:]):
        r = rows[end]
        ebit, pt, tax = r.get("ebit"), r.get("pretax"), r.get("tax")
        a, b = ic(prev), ic(end)
        if ebit is None or a is None or b is None:
            continue
        avg = (a + b) / 2
        t = tax / pt if pt and tax is not None and pt > 0 else 0.21
        t = min(0.35, max(0.10, t))
        if avg <= 0:
            out.append({"fy_end": end, "roic": None, "ic": avg, "note": "invested capital <= 0 (buybacks exceed book equity)"})
            continue
        out.append({"fy_end": end, "roic": ebit * (1 - t) / avg, "ic": avg})
    vals = [y["roic"] for y in out[-years:] if y.get("roic") is not None]
    neg_ic = [y for y in out[-years:] if y.get("roic") is None]
    if neg_ic and len(vals) < 2:
        # book equity wiped out by buybacks: returns on capital are very high but unmeasurable; use the cap
        return {"median": 9.99, "years": out, "note": "invested capital negative or near zero; RONIC set to the cap"}
    if len(vals) < 2:
        return None
    vals.sort()
    med = vals[len(vals) // 2] if len(vals) % 2 else (vals[len(vals) // 2 - 1] + vals[len(vals) // 2]) / 2
    return {"median": med, "years": out}
