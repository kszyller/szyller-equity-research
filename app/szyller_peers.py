"""Comparable companies: candidate list from FMP, fundamentals from SEC filings (LTM), price/beta from FMP,
forward (NTM) figures from consensus estimates when the data plan provides them."""
import datetime as dt
import szyller_sec as S

# SEC SIC codes (sec.gov SIC code list), used to widen a thin industry to its sibling codes
SIC_CODES = [100, 200, 700, 800, 900, 1000, 1040, 1090, 1220, 1221, 1311, 1381, 1382, 1389, 1400, 1520, 1531, 1540, 1600, 1623, 1700, 1731, 2000, 2011, 2013, 2015, 2020, 2024, 2030, 2033, 2040, 2050, 2052, 2060, 2070, 2080, 2082, 2086, 2090, 2092, 2100, 2111, 2200, 2211, 2221, 2250, 2253, 2273, 2300, 2320, 2330, 2340, 2390, 2400, 2421, 2430, 2451, 2452, 2510, 2511, 2520, 2522, 2531, 2540, 2590, 2600, 2611, 2621, 2631, 2650, 2670, 2673, 2711, 2721, 2731, 2732, 2741, 2750, 2761, 2771, 2780, 2790, 2800, 2810, 2820, 2821, 2833, 2834, 2835, 2836, 2840, 2842, 2844, 2851, 2860, 2870, 2890, 2891, 2911, 2950, 2990, 3011, 3021, 3050, 3060, 3080, 3081, 3086, 3089, 3100, 3140, 3211, 3220, 3221, 3231, 3241, 3250, 3260, 3270, 3272, 3281, 3290, 3310, 3312, 3317, 3320, 3330, 3334, 3341, 3350, 3357, 3360, 3390, 3411, 3412, 3420, 3430, 3433, 3440, 3442, 3443, 3444, 3448, 3451, 3452, 3460, 3470, 3480, 3490, 3510, 3523, 3524, 3530, 3531, 3532, 3533, 3537, 3540, 3541, 3550, 3555, 3559, 3560, 3561, 3562, 3564, 3567, 3569, 3570, 3571, 3572, 3575, 3576, 3577, 3578, 3579, 3580, 3585, 3590, 3600, 3612, 3613, 3620, 3621, 3630, 3634, 3640, 3651, 3652, 3661, 3663, 3669, 3670, 3672, 3674, 3677, 3678, 3679, 3690, 3695, 3711, 3713, 3714, 3715, 3716, 3720, 3721, 3724, 3728, 3730, 3743, 3751, 3760, 3790, 3812, 3821, 3822, 3823, 3824, 3825, 3826, 3827, 3829, 3841, 3842, 3843, 3844, 3845, 3851, 3861, 3873, 3910, 3911, 3931, 3942, 3944, 3949, 3950, 3960, 3990, 4011, 4013, 4100, 4210, 4213, 4220, 4231, 4400, 4412, 4512, 4513, 4522, 4581, 4610, 4700, 4731, 4812, 4813, 4822, 4832, 4833, 4841, 4899, 4900, 4911, 4922, 4923, 4924, 4931, 4932, 4941, 4950, 4953, 4955, 4961, 4991, 5000, 5010, 5013, 5020, 5030, 5031, 5040, 5045, 5047, 5050, 5051, 5063, 5064, 5065, 5070, 5072, 5080, 5082, 5084, 5090, 5094, 5099, 5110, 5122, 5130, 5140, 5141, 5150, 5160, 5171, 5172, 5180, 5190, 5200, 5211, 5271, 5311, 5331, 5399, 5400, 5411, 5412, 5500, 5531, 5600, 5621, 5651, 5661, 5700, 5712, 5731, 5734, 5735, 5810, 5812, 5900, 5912, 5940, 5944, 5945, 5960, 5961, 5990, 6021, 6022, 6029, 6035, 6036, 6099, 6111, 6141, 6153, 6159, 6162, 6163, 6172, 6189, 6199, 6200, 6211, 6221, 6282, 6311, 6321, 6324, 6331, 6351, 6361, 6399, 6411, 6500, 6510, 6512, 6513, 6519, 6531, 6532, 6552, 6770, 6792, 6794, 6795, 6798, 6799, 7000, 7011, 7200, 7310, 7311, 7320, 7330, 7331, 7340, 7350, 7359, 7361, 7363, 7370, 7371, 7372, 7373, 7374, 7377, 7380, 7381, 7384, 7385, 7389, 7500, 7510, 7600, 7812, 7819, 7822, 7829, 7830, 7841, 7900, 7948, 7990, 7997, 8000, 8011, 8050, 8051, 8060, 8062, 8071, 8082, 8090, 8093, 8111, 8200, 8300, 8351, 8600, 8700, 8711, 8731, 8734, 8741, 8742, 8744, 8880, 8888, 8900, 9721, 9995]


def related_sics(sic):
    """The SIC code itself, then codes sharing its first three digits, then its first two digits."""
    same3 = [c for c in SIC_CODES if c // 10 == sic // 10 and c != sic]
    same2 = [c for c in SIC_CODES if c // 100 == sic // 100 and c != sic and c not in same3]
    return [sic] + same3 + same2


def ntm_from_estimates(est, fy0_end, valuation_date):
    """Next twelve months from the valuation date: time-weighted blend of the first two fiscal years that end
    after the valuation date (a year that has ended but whose 10-K is not filed yet is correctly skipped)."""
    if not est:
        return None
    vd = valuation_date
    rows = sorted((e for e in est if e.get("date")), key=lambda e: e["date"])
    fut = [e for e in rows if dt.date.fromisoformat(e["date"][:10]) > vd]
    if len(fut) < 2:
        return None
    e1, e2 = fut[0], fut[1]
    d1, d2 = dt.date.fromisoformat(e1["date"][:10]), dt.date.fromisoformat(e2["date"][:10])
    if not 300 <= (d2 - d1).days <= 430 or (d1 - vd).days > 400:  # years missing from the reply
        return None
    w = max(0.0, min(1.0, (d1 - vd).days / 365.0))
    blend = lambda k: (w * e1[k] + (1 - w) * e2[k]) if e1.get(k) is not None and e2.get(k) is not None else None
    rev, ebitda, eps = blend("revenueAvg"), blend("ebitdaAvg"), blend("epsAvg")
    return {"revenue": rev / 1e6 if rev else None, "ebitda": ebitda / 1e6 if ebitda else None, "eps": eps,
            "weight_fy1": w, "fy1": e1["date"][:10], "fy2": e2["date"][:10]}


def build_peers(target, sec, fmp, log, valuation_date, max_peers=8, extra=None, est_fn=None, profile_fn=None,
                target_mcap=None, target_sic=None, target_industry=None, target_sector=None):
    """Returns (peers, notes). Each peer: name, ticker, price, shares, debt, cash, other_claims, LTM/NTM figures, beta.
    est_fn(ticker, fy0_end, ltm_dict, fy0_revenue) and profile_fn(ticker) let the caller add fallback providers (Yahoo).
    Candidate ranking (before the AI research step chooses peers by business model):
      provider's direct peers > peers of those peers; same 4-digit / 2-digit SIC industry code; similar size.
    Companies under 2% of the target's market value are dropped (scale changes margins and multiples)."""
    import math
    est_fn = est_fn or (lambda t, fy0, lt, rev0: fmp.estimates(t))
    profile_fn = profile_fn or fmp.profile
    tickers = {v["ticker"].upper(): (int(v["cik_str"]), v["title"]) for v in sec.tickers().values()}
    extra = [x.upper() for x in (extra or [])]
    notes = []
    direct = [x.upper() for x in fmp.peers(target)]
    second = []
    foreign = set()

    def files_10k(t):  # ADRs of foreign companies (BP, Shell, Toyota) are SEC registrants but file 20-F/40-F, not 10-K
        try:
            forms = set((sec.submissions(tickers[t][0], t).get("filings") or {}).get("recent", {}).get("form", []))
        except Exception:
            return True
        if forms & {"20-F", "40-F", "20-F/A", "40-F/A"} and not forms & {"10-K", "10-K/A"}:
            foreign.add(t)
            return False
        return True
    # foreign listings (Shenzhen, Seoul, OTC) and 20-F filers cannot be built from SEC 10-K data
    us_direct = [t for t in direct if t in tickers and files_10k(t)]
    if foreign:
        notes.append(f"Foreign filers (20-F/40-F, IFRS) left out of the peer set: {', '.join(sorted(foreign))}")
    if len(us_direct) < 4 and target_sic:  # provider peer list missing (daily limit) or thin: same-industry SEC filers, largest first
        try:
            by_cik = {}
            for i, v in enumerate(sec.tickers().values()):
                by_cik.setdefault(int(v["cik_str"]), (i, v["ticker"].upper()))
            ciks = []
            for n, code in enumerate(related_sics(int(target_sic))[:30]):  # exact code in full, then related codes
                ciks += [c for c in sec.same_industry(code, pages=6 if n == 0 else 2) if c not in ciks]
                if sum(1 for c in ciks if c in by_cik) >= 60:
                    break
            ranked = sorted((by_cik[c] for c in ciks if c in by_cik), key=lambda x: x[0])  # SEC list is ordered by size
            second += [t for _, t in ranked if t != target.upper()][:30]
            if second:
                notes.append(f"Peer candidates added from SEC filers in the same or related industry codes (SIC {target_sic}): {', '.join(second[:10])}")
        except Exception as e:
            notes.append(f"Same-industry SEC list unavailable ({e})")
    for p in direct[:5]:
        try:
            second += [x.upper() for x in fmp.peers(p)]
        except Exception:
            pass
    scored = []
    seen = {target.upper()}
    for t in extra + direct + second:
        if t in seen:
            continue
        seen.add(t)
        if t not in tickers or t in foreign:
            if (t in extra or t in direct) and t not in foreign:
                notes.append(f"{t}: not an SEC registrant (foreign or OTC); skipped")
            continue
        if len(scored) >= 24 or len(seen) > 60:
            break
        prof = profile_fn(t)
        if not prof or not prof.get("price") or not prof.get("market_cap"):
            if t in extra or t in direct:
                notes.append(f"{t}: no price from data provider; skipped")
            continue
        try:
            sic = int(sec.submissions(tickers[t][0], t).get("sic") or 0)
        except Exception:
            sic = 0
        ratio = prof["market_cap"] / 1e6 / target_mcap if target_mcap else 1.0
        if t not in extra and t not in direct and ratio > 20:
            continue  # not a provider peer and 20x larger: a different kind of company
        if t not in extra and ratio < 0.02:
            notes.append(f"{t}: market value {ratio:.1%} of the company's; too small to compare, skipped")
            continue
        score = (5 if t in extra else 3 if t in direct else 0)
        ind, sect = prof.get("industry"), prof.get("sector")
        if t not in extra and t not in direct and target_sector and sect and prof.get("provider", "").startswith("Yahoo"):
            if sect != target_sector:
                continue  # industry-code neighbours from another sector (e.g. oilfield equipment next to construction machinery)
            score += 3 if (target_industry and ind == target_industry) else 0
        if target_sic and sic:
            score += 2 if sic == target_sic else (1 if sic // 100 == target_sic // 100 else 0)
        score -= abs(math.log10(max(ratio, 1e-6)))
        scored.append((score, t, prof))
    scored.sort(key=lambda x: -x[0])
    peers = []
    for score, t, prof in scored:
        if len(peers) >= max_peers:
            break
        cik, title = tickers[t.upper()]
        try:
            fj = sec.company_facts(cik, t)
            F = S.Facts(fj, cik)
            if not F.annual_period_ends():  # new holding company (e.g. ExxonMobil 2026): use the predecessor's history
                pred = sec.predecessor(cik, sec.submissions(cik, t))
                if pred:
                    F = S.Facts(S.merge_facts(sec.company_facts(pred[0]), fj), cik)
            fin = S.build_financials(F, log, years=2)
            fy0 = fin["period_ends"][-1]
            sub = sec.submissions(cik, t)
            cls = S.classify(F, sub, fin)
            if not cls["supported"]:
                notes.append(f"{t}: {cls['type']}; not comparable on EV multiples, skipped")
                continue
            if dt.date.fromisoformat(fy0) < valuation_date - dt.timedelta(days=550):
                notes.append(f"{t}: latest 10-K is too old ({fy0}); skipped")
                continue
            bs = S.latest_balance_sheet(F, fy0)
            lt = S.ltm(F, fin)
            if not lt.get("revenue"):
                notes.append(f"{t}: no revenue data; skipped")
                continue
            r0 = fin["rows"][fy0]
            shares = prof["market_cap"] / prof["price"] / 1e6
            ltm_ebitda = (lt["ebit"] + lt["da"]) if lt.get("ebit") is not None and lt.get("da") is not None else None
            dil = r0.get("dil_shares")
            if dil and shares and not 0.55 <= shares / dil <= 1.8:  # a stock split since the 10-K: use today's share basis
                dil = shares
            ltm_eps = lt["net_income"] / dil if lt.get("net_income") is not None and dil else None
            ntm = ntm_from_estimates(est_fn(t, fy0, lt, r0.get("revenue")), fy0, valuation_date)
            peers.append({
                "name": prof.get("name") or title, "ticker": t, "price": prof["price"], "shares": shares,
                "debt": bs["debt"], "cash": (bs["cash"] or 0) + (bs["sti"] or 0), "other_claims": (bs["preferred"] or 0) + (bs["nci"] or 0),
                "ltm_revenue": lt["revenue"], "ltm_ebitda": ltm_ebitda, "ltm_eps": ltm_eps,
                "ntm_revenue": ntm and ntm["revenue"], "ntm_ebitda": ntm and ntm["ebitda"], "ntm_eps": ntm and ntm["eps"],
                "beta": prof.get("beta"), "type": cls["type"], "fy0": fy0, "bs_date": bs["date"], "cik": cik,
                "source": f"SEC 10-K/10-Q (CIK {cik}); price and beta: {prof.get('provider') or 'Financial Modeling Prep'}",
            })
        except Exception as e:
            notes.append(f"{t}: could not build ({e}); skipped")
    return peers, notes
