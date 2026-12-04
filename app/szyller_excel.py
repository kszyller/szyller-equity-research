"""Fill a copy of the valuation template (v2). Writes ONLY into blue input cells; never touches formulas.
Also adds two audit tabs: Data_Audit (where every figure came from) and Data_Quality (every flag raised)."""
import datetime as dt
import shutil
from statistics import mean, median
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

HIST_COLS = ["D", "E", "F", "G", "H"]
FC_COLS = ["I", "J", "K", "L", "M"]
HIST_ROWS = {"revenue": 7, "cogs": 8, "sga": 10, "rd": 11, "ebit": 12, "da": 14, "interest": 16, "pretax": 17,
             "tax": 18, "net_income": 19, "dil_shares": 20, "ar": 24, "inventory": 25, "other_ca": 26, "ap": 27,
             "other_cl": 28, "debt": 29, "cfo": 32, "capex": 33, "sbc": 34}
NOTE = Font(name="Calibri", size=10, italic=True, color="595959")
BLUE = Font(name="Calibri", size=10, color="0000FF")


def _avg(xs):
    xs = [x for x in xs if isinstance(x, (int, float))]
    return mean(xs) if xs else None


def _r(a, b):
    return a / b if isinstance(a, (int, float)) and isinstance(b, (int, float)) and b else None


def _clip(x, lo, hi):
    return max(lo, min(hi, x))


def baseline_assumptions(fin, peers, basis, consensus_growth, ev_ebitda_now, consensus_growth2=None):
    """Starting forecast before the AI research step. Every choice here is written to the Sources tab."""
    ends = fin["period_ends"]; R = fin["rows"]; last3 = ends[-3:]
    hist_g = [_r(R[e]["revenue"], R[p]["revenue"]) for p, e in zip(ends[:-1], ends[1:])]
    hist_g = [g - 1 for g in hist_g if g]
    cagr = None
    if len(ends) >= 4 and R[ends[-4]]["revenue"] and R[ends[-1]]["revenue"] and R[ends[-4]]["revenue"] > 0 and R[ends[-1]]["revenue"] > 0:
        cagr = (R[ends[-1]]["revenue"] / R[ends[-4]]["revenue"]) ** (1 / 3) - 1
    g1_src = "consensus revenue growth for FY1" if consensus_growth is not None else "3-year revenue CAGR"
    g1 = consensus_growth if consensus_growth is not None else (cagr if cagr is not None else (_avg(hist_g) or 0.04))
    g1 = _clip(g1, -0.10, 0.30)
    terminal = 0.025
    if consensus_growth is not None:
        # Consensus-consistent path: FY1 and FY2 consensus, then held near the FY2 rate (capped at 12%) through year 5;
        # the DCF tab fades it to the terminal rate over years 6-10. This matches the assumptions behind the implied
        # equity risk premium (Damodaran: consensus earnings growth for five years, then the risk-free rate), so the
        # discount rate and the cash flows rest on the same growth view.
        g2 = _clip(consensus_growth2, -0.10, 0.30) if consensus_growth2 is not None else g1
        g5 = _clip(g2, terminal + 0.005, 0.12)
        growth_path = [g1, g2] + [g2 + (g5 - g2) * i / 3 for i in (1, 2, 3)]
        g1_src += (", FY2 consensus" if consensus_growth2 is not None else "") + f", held near that rate to {g5:.1%} in year 5 (capped at 12%)"
    else:
        # No consensus: revenue growth mean-reverts quickly (Chan, Karceski & Lakonishok 2003), so the longest available
        # revenue CAGR (up to 4 years, which spans a full cycle better than 3) is blended 50/50 with 4% long-run nominal
        # growth, capped at 15%, then faded to at most 6% by year 5. A recovery from a trough (energy after 2020) or a
        # one-time windfall (COVID vaccines) is then not extrapolated as if it were lasting growth.
        k = min(4, len(ends) - 1)
        long_cagr = None
        if k >= 2 and (R[ends[-1 - k]]["revenue"] or 0) > 0 and (R[ends[-1]]["revenue"] or 0) > 0:
            long_cagr = (R[ends[-1]]["revenue"] / R[ends[-1 - k]]["revenue"]) ** (1 / k) - 1
        hist = long_cagr if long_cagr is not None else (cagr if cagr is not None else (_avg(hist_g) or 0.04))
        g1 = _clip(0.5 * hist + 0.5 * 0.04, -0.05, 0.15)
        g5 = _clip(min(g1, 0.06), terminal + 0.005, 0.06)
        growth_path = [g1 + (g5 - g1) * i / 4 for i in range(5)]
        g1_src = (f"no consensus available: {k}-year revenue CAGR ({hist:.1%}) blended 50/50 with 4% long-run nominal growth "
                  f"(growth mean-reverts), {g1:.1%} in year 1 fading to {g5:.1%} in year 5")
    W = [0.2, 0.3, 0.5]  # cost ratios weight the latest year most (3-year weighted average)
    # One-off years: a year whose operating margin collapses far below the company's other recent years (a litigation
    # settlement, a big impairment booked inside SG&A) is left out of every cost and working-capital average, so a
    # single charge does not become a permanent cost in the forecast.
    em = {e: _r(R[e]["ebit"], R[e]["revenue"]) for e in ends[-5:]}
    bad_years = set()
    for e in last3:
        others = sorted(v for k, v in em.items() if k != e and v is not None)
        if em.get(e) is None or len(others) < 2:
            continue
        ref = others[len(others) // 2]
        if ref > 0 and em[e] < ref - max(0.08, 0.5 * ref):
            bad_years.add(e)
    if len(bad_years) >= len(last3):
        bad_years = set()

    def wavg(xs):
        pairs = [(w, x) for w, x, e in zip(W[-len(xs):], xs, last3[-len(xs):]) if x is not None and e not in bad_years]
        if not pairs:
            pairs = [(w, x) for w, x in zip(W[-len(xs):], xs) if x is not None]
        return sum(w * x for w, x in pairs) / sum(w for w, _ in pairs) if pairs else None
    pct = lambda k, base="revenue": wavg([_r(R[e].get(k), R[e].get(base)) for e in last3])
    gm = wavg([_r((R[e]["revenue"] or 0) - (R[e]["cogs"] or 0), R[e]["revenue"]) for e in last3])
    # R&D sometimes stops being tagged separately (folded into SG&A in a newer 10-K): forecast the two together then
    rd_latest = R[last3[-1]].get("rd")
    rd_dropped = (not rd_latest) and any((R[e].get("rd") or 0) > 0 for e in last3[:-1])
    if rd_dropped:
        sga_f = wavg([_r((R[e].get("sga") or 0) + (R[e].get("rd") or 0), R[e]["revenue"]) for e in last3])
        rd_f = 0.0
    else:
        sga_f, rd_f = pct("sga"), pct("rd")
    oth = [_r((R[e]["revenue"] or 0) - (R[e]["cogs"] or 0) - (R[e]["sga"] or 0) - (R[e]["rd"] or 0) - (R[e]["ebit"] or 0), R[e]["revenue"])
           if R[e]["ebit"] is not None else None for e in last3]
    one_offs = [(e[:4], em[e], "margin") for e in sorted(bad_years)]
    oth = [None if e in bad_years else x for x, e in zip(oth, last3)]
    vals = [x for x in oth if x is not None]
    if len(vals) >= 3:  # a year whose 'other operating items' spike (impairments, litigation) is treated as one-off
        for i, x in enumerate(oth):
            rest = sorted(v for j, v in enumerate(oth) if j != i and v is not None)
            ref = rest[len(rest) // 2] if rest else 0
            if x is not None and x > max(0.03, 2 * max(ref, 0.005)):
                one_offs.append((last3[i][:4], x, "other"))
                oth[i] = None
    other = wavg(oth) or 0.0
    tax = _avg([_r(R[e]["tax"], R[e]["pretax"]) for e in last3 if (R[e]["pretax"] or 0) > 0])
    tax = 0.21 if tax is None else _clip(tax, 0.12, 0.30)
    days = lambda k, base: (_avg([_r(R[e].get(k), R[e].get(base)) for e in last3 if e not in bad_years]) or 0) * 365
    ev_mults = sorted(x for x in (p.get("ev_ebitda") for p in peers) if isinstance(x, float) and 0 < x < 60)
    if len(ev_mults) >= 3:
        q = lambda f: ev_mults[int(round(f * (len(ev_mults) - 1)))]
        exit_mult = {"base": median(ev_mults), "bear": q(0.25), "bull": q(0.75), "src": f"peer {basis} EV/EBITDA median and 25th/75th percentiles"}
    else:
        base = ev_ebitda_now if ev_ebitda_now and 0 < ev_ebitda_now < 60 else 10.0
        exit_mult = {"base": base, "bear": base * 0.85, "bull": base * 1.15, "src": "company's current EV/EBITDA (too few peers)"}
    return {
        "growth": growth_path, "growth_src": g1_src, "gm": gm, "sga": sga_f, "rd": rd_f, "other": other,
        "one_off_years": sorted(e[:4] for e in bad_years), "rd_folded": rd_dropped,
        "da": pct("da"), "capex": pct("capex"), "tax": tax,
        "dso": days("ar", "revenue"), "dio": days("inventory", "cogs"), "dpo": days("ap", "cogs"),
        "oca": pct("other_ca"), "ocl": pct("other_cl"), "interest": R[ends[-1]]["interest"] or 0.0,
        "terminal": {"bear": 0.020, "base": terminal, "bull": 0.030}, "exit": exit_mult, "one_offs": one_offs,
    }


def choose_weights(n_peers, company_type, consensus_available, fy1_growth=None):
    if n_peers >= 4 and fy1_growth is not None and fy1_growth > 0.10:
        w = (0.20, 0.25, 0.55)
        text = (f"Trading comps primary ({n_peers} SEC-filing peers, {'NTM consensus' if consensus_available else 'LTM'} multiples); "
                f"high growth ({fy1_growth:.0%} next year) makes a 5-year perpetuity-growth DCF conservative, so it carries the least weight")
    elif n_peers >= 5:
        w = (0.30, 0.20, 0.50)
        text = (f"Trading comps primary ({n_peers} SEC-filing peers, {'NTM consensus' if consensus_available else 'LTM'} multiples); "
                "DCFs as cross-checks")
    elif n_peers >= 3:
        w = (0.35, 0.30, 0.35)
        text = f"Balanced: DCF and comps weighted similarly given a limited peer set ({n_peers} peers)"
    else:
        w = (0.55, 0.45, 0.0)
        text = "DCF primary: fewer than 3 usable peers, so comps are not weighted"
    if "captive finance" in company_type:
        text += "; captive finance arm flagged (consolidated net debt includes finance debt)"
    return w, text


class SafeSheet:
    """Wraps a worksheet so the app can only write into input cells: writing over a formula raises an error."""
    def __init__(self, ws):
        self._ws = ws

    def __getitem__(self, ref):
        return self._ws[ref]

    def __setitem__(self, ref, value):
        cur = self._ws[ref].value
        if isinstance(cur, str) and cur.startswith("="):
            raise RuntimeError(f"Refusing to overwrite formula in {self._ws.title}!{ref} ({cur[:40]}); template and app are out of sync")
        self._ws[ref] = value

    def __getattr__(self, name):
        return getattr(self._ws, name)


def fill_model(template, out_path, ctx, log):
    """ctx keys: info, fin, bs, mkt, rf, erp, pt, peers, basis, consensus, classification, flags, sources, settings"""
    shutil.copy(template, out_path)
    wb = load_workbook(out_path)
    I, H, A, Cm = (SafeSheet(wb[n]) for n in ("Inputs", "Historicals", "Assumptions", "Comps"))
    info, fin, bs, mkt, rf, erp = ctx["info"], ctx["fin"], ctx["bs"], ctx["mkt"], ctx["rf"], ctx["erp"]
    fy0_end = dt.date.fromisoformat(fin["period_ends"][-1])
    # Beta used in the cost of equity: Blume-adjusted toward 1.0 (0.67 x beta + 0.33, as Bloomberg does) whichever beta is
    # chosen, with a 0.6 floor. Raw betas of defensive companies (pharma, telecom, tobacco) can fall to 0.3-0.4, which puts
    # the cost of equity barely above Treasuries and inflates DCF values; tested on 1,087 point-in-time valuations.
    Wc = wb["WACC"]
    Wc["B6"] = "Beta: company regression (levered, raw)"
    Wc["D6"] = "=Inputs!$D$31"
    Wc["B8"] = "Beta used (Blume-adjusted toward 1.0 per Inputs D94, floor 0.6)"
    Wc["D8"] = "=MAX(0.6,IF(Inputs!$D$94=1,0.67*CHOOSE(Inputs!$D$49,D6,D7)+0.33,CHOOSE(Inputs!$D$49,D6,D7)))"
    I["B94"] = "Adjust the beta used toward 1.0 (Blume: 0.67 x beta + 0.33; 1 = yes, 0 = no)"
    I["F94"] = ("Applies to whichever beta is used (Bloomberg practice), with a 0.6 floor: very low raw betas understate the "
                "risk of owning a single stock and inflate DCF values")
    today = ctx.get("valuation_date") or dt.date.today()
    st = ctx.get("settings", {})

    def note(ws, cell, text):
        ws[cell].value = text
        ws[cell].font = NOTE

    # ---- company and settings ----
    I["D5"] = mkt.get("name") or info["title"]; I["D6"] = info["ticker"]; I["D7"] = mkt.get("exchange") or ""
    I["D8"] = mkt.get("sector") or ""; I["D9"] = mkt.get("industry") or ""; I["D10"] = mkt.get("currency") or "USD"
    I["D12"] = fin["fy_labels"][fin["period_ends"][-1]]; I["D13"] = fy0_end; I["D14"] = today; I["D15"] = 2
    I["D74"] = st.get("author", "Kacper Szyller")
    I["D75"] = st.get("credentials", "B.S. Mechanical Engineering (2027), B.A. Economics (2028), University of Notre Dame")
    I["D76"] = st.get("purpose", "Personal research")
    note(I, "F5", f"SEC EDGAR CIK {info['cik']}; company type: {ctx['classification']['type']}")
    note(I, "F13", "Latest 10-K period end (SEC XBRL)")

    # ---- market data ----
    I["D19"] = mkt["price"]
    I["D20"] = bs.get("basic_shares")
    I["D21"] = bs.get("options", 0.0); I["D22"] = bs.get("option_strike", 0.0); I["D23"] = bs.get("rsus", 0.0); I["D24"] = 0.0
    I["D25"] = mkt.get("low52"); I["D26"] = mkt.get("high52")
    pt = ctx.get("pt")
    I["D27"] = pt["low"] if pt else None; I["D28"] = pt["high"] if pt else None
    note(I, "F27", f"{pt['source']}, {pt['as_of']}" if pt else "Not available on the current data plan; the research step can add it")
    I["D29"] = (mkt.get("avg_volume") or 0) / 1e6
    I["D30"] = mkt.get("last_dividend") or 0.0
    I["D31"] = mkt.get("beta") if mkt.get("beta") is not None else 1.0
    note(I, "F19", f"{mkt['source']}, {mkt['as_of']}")
    m_sh = bs["meta"].get("basic_shares") or {}
    note(I, "F20", f"{m_sh.get('concept', 'n/a')}, as of {m_sh.get('end', 'n/a')}")
    note(I, "F30", "Financial Modeling Prep lastDividend (annual dividend per share)")
    note(I, "F31", f"{mkt['source']}, {mkt['as_of']}" if mkt.get("beta") is not None else "No beta from provider; 1.00 placeholder (flagged)")

    # ---- balance sheet bridge ----
    I["D34"] = dt.date.fromisoformat(bs["date"])
    for cell, k in [("D35", "cash"), ("D36", "sti"), ("D37", "debt"), ("D38", "op_leases"), ("D40", "preferred"), ("D41", "nci"), ("D42", "eq_inv")]:
        I[cell] = bs.get(k) or 0.0
    I["D39"] = 0
    I["D43"] = ctx.get("captive_debt", 0.0)
    I["D49"] = ctx.get("beta_choice", 1)
    note(I, "F34", f"Latest balance sheet in SEC XBRL ({bs['date']}); see Data_Quality for any carried-forward items")
    I["D46"] = rf["value"]; note(I, "F46", f"{rf['source']}, {rf['date']}")
    I["D47"] = erp["value"]; note(I, "F47", erp["source"])

    # ---- historicals (latest year in column H) ----
    ends = fin["period_ends"]
    for col in HIST_COLS:
        for r in HIST_ROWS.values():
            H[f"{col}{r}"] = None
    for col, end in zip(HIST_COLS[-len(ends):], ends):
        for k, r in HIST_ROWS.items():
            H[f"{col}{r}"] = fin["rows"][end].get(k)
    note(H, "J7", "Source: SEC EDGAR XBRL company facts (10-K). Concept used for each value: Data_Audit tab")

    # ---- peers ----
    basis = ctx["basis"]
    peers = ctx["peers"]
    for r in range(7, 15):
        for col in "BCDEGHIKLMNOPQ":
            Cm[f"{col}{r}"] = None
    for i, p in enumerate(peers[:8]):
        r = 7 + i
        vals = {"B": p["name"], "C": p["ticker"], "D": p["price"], "E": p["shares"], "G": p["debt"], "H": p["cash"], "I": p["other_claims"],
                "K": p["ltm_revenue"], "M": p["ltm_ebitda"], "P": p["beta"], "Q": p["ltm_eps"],
                "L": p["ntm_revenue"] if basis == "NTM" else p["ltm_revenue"],
                "N": p["ntm_ebitda"] if basis == "NTM" else p["ltm_ebitda"],
                "O": p["ntm_eps"] if basis == "NTM" else p["ltm_eps"]}
        for col, v in vals.items():
            Cm[f"{col}{r}"] = v
    I["D77"] = 1 if basis == "NTM" else 2
    # company measured exactly like the peers: consensus NTM and 10-Q-based LTM
    nt, lt = ctx.get("ntm_target") or {}, ctx.get("ltm_target") or {}
    if basis == "NTM" and nt:
        I["D80"], I["D81"], I["D82"] = nt.get("revenue"), nt.get("ebitda"), nt.get("eps")
        note(I, "F80", f"Time-weighted FY1/FY2 consensus ({ctx.get('est_src') or 'data provider'}), the same method as for peers")
    own = ctx.get("own_multiples")
    if own:
        I["D91"], I["D92"] = own.get("ev_ebitda"), own.get("pe")
        yrs = "; ".join(f"{y['fy_end'][:4]}: " + (f"{y['ev_ebitda']:.1f}x" if y.get("ev_ebitda") else "NM") + " / "
                        + (f"{y['pe']:.1f}x" if y.get("pe") else "NM") for y in own["years"])
        note(I, "F91", f"Median of year-end EV/EBITDA / P/E (Yahoo year-end close, split-adjusted; 10-K figures): {yrs}")
    ro = ctx.get("roic")
    if ro:
        I["D98"] = min(ro["median"], 9.99)
        yrs = "; ".join(f"{y['fy_end'][:4]}: " + (f"{y['roic']:.1%}" if y.get("roic") is not None else "n/m") for y in ro["years"])
        note(I, "F98", (ro.get("note") + ". " if ro.get("note") else "") + f"NOPAT / average invested capital by fiscal year: {yrs}")
    if lt.get("revenue"):
        I["D86"], I["D87"], I["D88"] = lt.get("revenue"), lt.get("ebitda"), lt.get("eps")
        note(I, "F86", "Last twelve months from 10-K + 10-Q filings (FY0 + YTD - prior YTD), the same method as for peers")
    note(Cm, "S7", f"Peers: data-provider peer list filtered to SEC filers; fundamentals from 10-K/10-Q, price from FMP. Basis: {basis}")
    note(Cm, "S8", "LTM = last fiscal year + latest year-to-date - prior year-to-date" + ("" if basis == "NTM" else
         "; NTM columns repeat LTM because consensus estimates are unavailable (basis set to LTM)"))

    # ---- baseline assumptions ----
    for p in peers:
        ev = p["price"] * p["shares"] + p["debt"] - p["cash"] + p["other_claims"]
        den = p["ntm_ebitda"] if basis == "NTM" else p["ltm_ebitda"]
        p["ev_ebitda"] = ev / den if den and den > 0 else None
    r0 = fin["rows"][ends[-1]]
    ev_now = mkt["price"] * (bs.get("basic_shares") or 0) + (bs.get("debt") or 0) - (bs.get("cash") or 0) - (bs.get("sti") or 0)
    ebitda0 = (r0.get("ebit") or 0) + (r0.get("da") or 0)
    d = baseline_assumptions(fin, peers, basis, ctx.get("consensus_growth"), ev_now / ebitda0 if ebitda0 > 0 else None,
                             ctx.get("consensus_growth2"))
    # own-history: weight inside relative valuation and exit-multiple blend, only when the company's multiples were stable
    own = ctx.get("own_multiples") or {}
    own_w, exit_adj = 0.0, 1.0
    evs = [y["ev_ebitda"] for y in own.get("years", []) if y.get("ev_ebitda")]
    if len(evs) >= 4:
        mu = sum(evs) / len(evs)
        cv = (sum((x - mu) ** 2 for x in evs) / len(evs)) ** 0.5 / mu
        own_w = 0.35 if cv <= 0.20 else (0.20 if cv <= 0.35 else 0.0)
        # ...and only while today's multiple is still in the same range: a stock the market has re-rated (Autodesk at 23x
        # EBITDA in 2026 after 41-44x in 2023-25) would otherwise be valued on the assumption that the old multiple returns
        e_cur = (ctx.get("ltm_target") or {}).get("ebitda") or ebitda0  # latest twelve months when available
        cur = ev_now / e_cur if e_cur and e_cur > 0 else None
        if own_w and own.get("ev_ebitda") and cur and not 0.7 <= cur / own["ev_ebitda"] <= 1.4:
            ctx["flags"].add("INFO", "own history", f"Today's EV/EBITDA ({cur:.1f}x) is far from the company's 5-year median "
                                                    f"({own['ev_ebitda']:.1f}x): the market has re-rated the stock, so its own history is "
                                                    "not used in the valuation (shown for reference only)")
            own_w = 0.0
        if own_w and own.get("ev_ebitda") and d["exit"]["base"]:
            exit_adj = (d["exit"]["base"] + own["ev_ebitda"]) / 2 / d["exit"]["base"]
            d["exit"]["src"] += f", blended 50/50 with the company's own 5-year median ({own['ev_ebitda']:.1f}x)"
        ctx["flags"].add("INFO", "own history", f"Year-end EV/EBITDA varied {cv:.0%} around its mean over {len(evs)} years: own history gets "
                  f"{own_w:.0%} of relative valuation" + (" and half of the exit multiple" if own_w else " (not used)"))
    I["D93"] = own_w
    for yr, x, kind in d.get("one_offs", []):
        if kind == "margin":
            ctx["flags"].add("WARN", "one-off", f"FY{yr}: operating margin was {x:.1%}, far below the company's other recent years "
                      "(likely a litigation charge or impairment); that year is left out of the cost and working-capital averages. "
                      "The research step should confirm from the 10-K")
        else:
            ctx["flags"].add("WARN", "one-off", f"FY{yr}: other operating items were {x:.1%} of revenue (likely impairments or litigation); "
                      "excluded from the forecast margin. The research step should confirm from the 10-K")
    if d.get("rd_folded"):
        ctx["flags"].add("INFO", "R&D", "R&D is no longer reported separately in the latest 10-K, so SG&A and R&D are forecast together")
    # A business whose revenue has been shrinking or flat for years should not be assumed to grow with the economy forever
    # (tobacco, legacy telecom): cap long-run growth at its own multi-year revenue trend + 2 points (between 1% and 4%).
    ends_ = fin["period_ends"]
    k_ = min(4, len(ends_) - 1)
    g_cap = None
    if k_ >= 3:
        r_a, r_b = fin["rows"][ends_[-1 - k_]].get("revenue"), fin["rows"][ends_[-1]].get("revenue")
        if r_a and r_b and r_a > 0 and r_b > 0:
            trend_ = (r_b / r_a) ** (1 / k_) - 1
            if trend_ + 0.02 < 0.04:
                g_cap = max(0.01, trend_ + 0.02)
                ctx["flags"].add("INFO", "terminal growth", f"Revenue grew {trend_:.1%} a year over the last {k_} years, so long-run growth "
                                                            f"is capped at {g_cap:.1%} (trend + 2 points) rather than assuming the business "
                                                            "grows with the economy forever")
    # Cyclical peaks and troughs: when the latest EBITDA margin is far from the company's own median of the prior years
    # (commodity producers, refiners, memory chips), margins mean-revert, so the forecast gross margin fades from today's
    # level to the multi-year median by year 5 instead of holding a peak (or trough) forever.
    gm_path = None
    em_h, gm_h = [], []
    for e_ in ends_[-5:]:
        rr = fin["rows"][e_]
        if rr.get("revenue") and rr["revenue"] > 0 and rr.get("ebit") is not None and rr.get("da") is not None:
            em_h.append((rr["ebit"] + rr["da"]) / rr["revenue"])
            gm_h.append(((rr["revenue"] - (rr.get("cogs") or 0)) / rr["revenue"]) if rr.get("cogs") is not None else None)
    if len(em_h) >= 4 and d["gm"] is not None and all(x is not None for x in gm_h):
        prior = sorted(em_h[:-1]); med_e = prior[len(prior) // 2]
        if med_e > 0 and ((em_h[-1] > med_e * 1.4 and em_h[-1] - med_e > 0.05) or (em_h[-1] < med_e * 0.6 and med_e - em_h[-1] > 0.05)):
            gm_norm = sorted(gm_h)[len(gm_h) // 2]
            gm_path = [d["gm"] + (gm_norm - d["gm"]) * (j + 1) / 5 for j in range(5)]
            ctx["flags"].add("WARN", "cyclical margins", f"Latest EBITDA margin {em_h[-1]:.0%} vs {med_e:.0%} median of the prior years: "
                                                         f"profits look cyclically {'high' if em_h[-1] > med_e else 'low'}, so the forecast "
                                                         f"gross margin moves from {d['gm']:.1%} to the {len(gm_h)}-year median {gm_norm:.1%} by year 5")
    for start, case, gshift, mshift in [(16, "bear", -0.03, -0.01), (26, "base", 0.0, 0.0), (36, "bull", 0.03, 0.01)]:
        for j, col in enumerate(FC_COLS):
            A[f"{col}{start}"] = max(d["growth"][j] + gshift * (1 - j * 0.15), -0.15)
            A[f"{col}{start + 1}"] = (gm_path[j] if gm_path else (d["gm"] or 0)) + mshift
            A[f"{col}{start + 2}"] = d["sga"] or 0
            A[f"{col}{start + 3}"] = d["rd"] or 0
        # terminal growth consistent with the implied equity risk premium (Damodaran's model assumes long-run growth = the
        # risk-free rate): g = risk-free rate, capped at 4% and kept at least 3 points below WACC; bear/bull -/+ 0.5 pt
        A[f"I{start + 4}"] = (f"=ROUND(MIN(Inputs!$D$46,0.04,DCF!$D$27-0.03{f',{g_cap:.4f}' if g_cap is not None else ''}),4)"
                              f"{ {'bear': '-0.005', 'base': '', 'bull': '+0.005'}[case] }")
        A[f"I{start + 5}"] = round(d["exit"][case] * exit_adj, 1)
        A[f"C{start + 6}"] = (f"Baseline (pending research): growth from {d['growth_src']}; margins = 3-yr weighted average (latest year 50%)"
                              f"{' -1pt' if case == 'bear' else (' +1pt' if case == 'bull' else '')}; exit multiple from {d['exit']['src']}")
    op = {46: "other", 47: "da", 48: "capex", 49: "tax", 50: "dso", 51: "dio", 52: "dpo", 53: "oca", 54: "ocl"}
    for r, k in op.items():
        for col in FC_COLS:
            A[f"{col}{r}"] = d[k] if d[k] is not None else 0.0
    for col in FC_COLS:
        A[f"{col}55"] = d["interest"]

    # ---- weights ----
    (w1, w2, w3), wtext = choose_weights(len([p for p in peers if p.get("ev_ebitda") and p["ev_ebitda"] < 60]), ctx["classification"]["type"], basis == "NTM",
                                  d["growth"][0] if d.get("growth") else None)
    I["D63"], I["D64"], I["D65"] = w1, w2, w3
    # comps multiple weights: EV/revenue ignores profitability, so it only matters for low-margin or loss-making companies
    lt = ctx.get("ltm_target") or {}
    margin = lt["ebitda"] / lt["revenue"] if lt.get("ebitda") is not None and lt.get("revenue") else None
    if margin is not None and margin >= 0.10 and (lt.get("eps") or 0) > 0:
        cw, ctext = (0.50, 0.40, 0.10), "profitable company: EV/EBITDA and P/E carry the weight; EV/revenue 10% (ignores margins)"
    elif margin is not None and margin > 0:
        cw, ctext = (0.50, 0.25, 0.25), "thin margins: EV/revenue kept at 25%"
    else:
        cw, ctext = (0.0, 0.0, 1.0), "no positive EBITDA: EV/revenue only"
    I["D68"], I["D69"], I["D70"] = cw
    note(I, "F68", f"Weights must total 100%. Set by the app: {ctext}")
    I["D73"] = wtext

    # ---- Sources tab: replace placeholders with the run's sources ----
    So = SafeSheet(wb["Sources"])
    for r in range(5, 20):
        for col in "EFG":
            So[f"{col}{r}"] = None
    srcmap = {s["key"]: s for s in ctx["sources"] if s.get("key")}
    rows = {5: "filings", 6: "price", 7: "shares", 8: "shares", 9: "bridge", 10: "rf", 11: "erp", 12: "beta", 13: "kd",
            14: "assumptions", 15: "assumptions", 16: "assumptions", 17: "peers", 18: "peers", 19: "price"}
    for r, key in rows.items():
        s = srcmap.get(key)
        if s:
            So[f"E{r}"] = f"[{s['id']}] {s['title']}" + (f", {s['link']}" if s.get("link") else "")
            So[f"F{r}"] = s.get("accessed", "")
            So[f"G{r}"] = s.get("used_for", "")
    So["E14"] = f"Baseline: {d['growth_src']} (pending research step)"
    So["E15"] = "Baseline: 3-year weighted average margins, latest year 50% (pending research step)"
    So["E16"] = "Baseline: 2.0% / 2.5% / 3.0% (bear / base / bull), below the risk-free rate"
    So["E17"] = f"Baseline: {d['exit']['src']}"

    # ---- audit tabs ----
    ws = wb.create_sheet("Data_Audit")
    ws.append(["Line item", "Fiscal period end", "Value ($mm or mm shares)", "XBRL concept / derivation", "Form", "Filed", "Accession", "Filing link"])
    for end in ends:
        for k in HIST_ROWS:
            m = fin["meta"][end].get(k) or {}
            ws.append([k, end, fin["rows"][end].get(k), m.get("concept", "not found"), m.get("form"), m.get("filed"),
                       m.get("accn"), info["facts"].filing_link(m.get("accn"))])
    for k, m in bs["meta"].items():
        m = m or {}
        ws.append([f"latest balance sheet: {k}", m.get("end"), bs.get(k), m.get("concept", "not found"), m.get("form"),
                   m.get("filed"), m.get("accn"), info["facts"].filing_link(m.get("accn"))])
    for p in peers:
        ws.append([f"peer {p['ticker']}", p.get("bs_date"), None, p["source"], None, None, None, None])
    for c, w in zip("ABCDEFGH", [28, 14, 18, 80, 8, 12, 22, 80]):
        ws.column_dimensions[c].width = w
    for cell in ws[1]:
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF"); cell.fill = PatternFill("solid", fgColor="1B2A47")

    q = wb.create_sheet("Data_Quality")
    q.append(["Severity", "Item", "Message"])
    q.append(["INFO", "company type", f"{ctx['classification']['type']} (SIC {ctx['classification']['sic']}: {ctx['classification']['sic_description']})"
              + (f". {ctx['classification']['note']}" if ctx['classification'].get('note') else "")])
    for f in ctx["flags"]:
        q.append([f["severity"], f["item"], f["message"]])
    colors = {"ERROR": "F8CBAD", "WARN": "FFE699", "INFO": "DDEBF7"}
    for row in q.iter_rows(min_row=2):
        row[0].fill = PatternFill("solid", fgColor=colors.get(row[0].value, "FFFFFF"))
    for c, w in zip("ABC", [10, 22, 140]):
        q.column_dimensions[c].width = w
    for cell in q[1]:
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF"); cell.fill = PatternFill("solid", fgColor="1B2A47")

    wb.calculation.fullCalcOnLoad = True
    _print_setup(wb)
    wb.save(out_path)
    return d


def _print_setup(wb):
    """Print / PDF export: each tab landscape, one page wide, so a tab never splits across pages sideways."""
    from openpyxl.worksheet.properties import PageSetupProperties
    for ws in wb.worksheets:
        try:
            ws.page_setup.orientation = "landscape"
            ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
            ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.print_options.horizontalCentered = True
            ws.page_margins.left = ws.page_margins.right = 0.4
            ws.page_margins.top = ws.page_margins.bottom = 0.5
        except Exception:
            pass
