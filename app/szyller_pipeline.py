"""End-to-end run: ticker -> data -> peers -> Excel model -> recalculation -> charts -> report, deck, sources doc."""
import datetime as dt
import json
import os
import logging
import traceback
from pathlib import Path

import szyller_config as cfg
import szyller_sec as S
import szyller_market as M
import szyller_peers as P
import szyller_yahoo as Y
import szyller_history as H
from szyller_excel import fill_model
from szyller_recalc import recalc
from szyller_extract import read_model
from szyller_charts import football_field, price_chart
from szyller_report import fill_report
from szyller_deck import fill_deck
from szyller_sources_doc import fill_sources_doc
import szyller_powerbi as PB

MODEL_VERSION = "1.7"  # bump when valuation logic changes; the scorecard re-runs older results


RF_FLOOR = 0.035  # normalized risk-free rate floor (Kroll practice in low-rate regimes)


class Unsupported(Exception):
    pass


DEFAULT_SETTINGS = {"author": "Kacper Szyller",
                    "credentials": "B.S. Mechanical Engineering (2027), B.A. Economics (2028), University of Notre Dame",
                    "purpose": "Personal research", "audience": "Personal research", "max_peers": 8, "extra_peers": [],
                    "allow_unsupported": False}


def _step(progress, pct, text, log):
    log.info(text)
    if progress:
        progress(pct, text)


def build_sources(ctx, today):
    info, fin, bs, mkt = ctx["info"], ctx["fin"], ctx["bs"], ctx["mkt"]
    F = info["facts"]
    fy0 = fin["period_ends"][-1]
    rev_meta = fin["meta"][fy0].get("revenue") or {}
    label = fin["fy_labels"][fy0]
    out = [{"id": 1, "key": "filings", "title": f"{mkt.get('name') or info['title']} Form 10-K for fiscal year {label}, SEC EDGAR",
            "document": "Form 10-K", "period": f"FY{label}", "used_for": "Historical financials (5 years)",
            "link": F.filing_link(rev_meta.get("accn")), "accessed": today}]
    cash_meta = bs["meta"].get("cash") or {}
    if cash_meta.get("form") == "10-Q":
        out.append({"id": 2, "key": "bridge", "title": f"{mkt.get('name') or info['title']} Form 10-Q for the period ended {bs['date']}, SEC EDGAR",
                    "document": "Form 10-Q", "period": bs["date"], "used_for": "Latest balance sheet, share count",
                    "link": F.filing_link(cash_meta.get("accn")), "accessed": today})
    mprov = mkt.get("provider") or "Financial Modeling Prep"
    mlink = "https://finance.yahoo.com/quote/" + info["ticker"] if mprov.startswith("Yahoo") else "https://site.financialmodelingprep.com/"
    out.append({"id": 6, "key": "price", "title": f"{mprov}, company profile and market data for {info['ticker']}",
                "document": "Share price, 52-week range, volume, dividend", "value": f"${mkt['price']:,.2f}", "provider": mprov,
                "link": mlink, "accessed": today, "used_for": "Market data"})
    bprov = mkt.get("beta_source") or mprov
    out.append({"id": 7, "key": "beta", "title": f"{bprov}, beta; Financial Modeling Prep, peer list", "document": "Beta (5-year monthly), peer list",
                "value": f"{mkt['beta']:.2f}" if mkt.get("beta") is not None else "n/a", "provider": bprov,
                "link": mlink, "accessed": today, "used_for": "CAPM beta, comparable companies"})
    rf, erp = ctx["rf"], ctx["erp"]
    out.append({"id": 8, "key": "rf", "title": f"{rf['source']}, {rf['date']}", "document": "10-year U.S. Treasury yield (risk-free rate)",
                "value": f"{rf['value']:.2%}", "provider": "FRED (Federal Reserve Bank of St. Louis)", "link": rf["link"], "accessed": today,
                "used_for": "Cost of equity (CAPM)"})
    out.append({"id": 9, "key": "erp", "title": erp["source"], "document": "Implied equity risk premium", "value": f"{erp['value']:.2%}",
                "provider": "A. Damodaran, NYU Stern", "link": erp["link"], "accessed": today, "used_for": "Cost of equity (CAPM)"})
    if ctx.get("pt"):
        tprov = ctx["pt"].get("provider") or "Financial Modeling Prep"
        out.append({"id": 10, "key": "targets", "title": ctx["pt"]["source"], "document": "Analyst price target range",
                    "value": f"${ctx['pt']['low']:,.0f} - ${ctx['pt']['high']:,.0f}", "provider": tprov,
                    "link": ("https://finance.yahoo.com/quote/" + info["ticker"] + "/analysis") if tprov.startswith("Yahoo")
                    else "https://site.financialmodelingprep.com/", "accessed": today, "used_for": "Football field reference"})
    if ctx["peers"]:
        out.append({"id": 11, "key": "peers", "title": "SEC EDGAR 10-K and 10-Q filings of peer companies: " +
                    ", ".join(f"{p['ticker']} (CIK {p['cik']})" for p in ctx["peers"]), "link": "https://www.sec.gov/edgar/search/",
                    "accessed": today, "used_for": "Peer LTM revenue, EBITDA, EPS, debt and cash"})
    if ctx.get("est_src"):
        y = ctx["est_src"].startswith("Yahoo")
        out.append({"id": 13, "key": "consensus", "title": f"{ctx['est_src']}, annual consensus revenue and EPS estimates for {info['ticker']}",
                    "document": "Consensus estimates (FY1, FY2)", "value": "see Comps tab", "provider": ctx["est_src"],
                    "link": ("https://finance.yahoo.com/quote/" + info["ticker"] + "/analysis") if y else "https://site.financialmodelingprep.com/",
                    "accessed": today, "used_for": "FY1 growth, NTM multiples"})
    if ctx.get("hist_src"):
        out.append({"id": 14, "key": "history", "title": f"{ctx['hist_src']}, one-year daily closing prices for {info['ticker']}",
                    "document": "Price history", "value": "chart", "provider": ctx["hist_src"],
                    "link": "https://finance.yahoo.com/quote/" + info["ticker"] + "/history" if ctx["hist_src"].startswith("Yahoo")
                    else ("https://stooq.com/" if ctx["hist_src"] == "Stooq" else "https://site.financialmodelingprep.com/"),
                    "accessed": today, "used_for": "Share price chart"})
    out.append({"id": 12, "key": "sp500", "title": "FRED, S&P 500 index (series SP500)", "link": "https://fred.stlouisfed.org/series/SP500",
                "accessed": today, "used_for": "Share price benchmark"})
    return sorted(out, key=lambda x: x["id"])


def run(query, settings=None, progress=None, cache_dir=None, valuation_date=None, output_root=None):
    settings = {**DEFAULT_SETTINGS, **(settings or {})}
    keys = cfg.load_keys()
    boot = logging.getLogger("szyller.boot")
    sec = S.SecClient(keys.get("SEC_USER_AGENT", ""), boot, cache_dir=cache_dir)
    cik, ticker, title = sec.lookup(query)
    today = valuation_date or dt.date.today()
    out = cfg.output_dir(ticker) if not output_root else Path(output_root) / f"Szyller_{ticker}_{today.isoformat()}"
    out.mkdir(parents=True, exist_ok=True)
    log_path = out / cfg.output_name(ticker, "Log", "txt")
    cfg.reset_logger()
    if log_path.exists():
        try:
            log_path.unlink()
        except OSError:
            pass
    log = cfg.get_logger(log_path)
    sec.log = log
    result = {"ticker": ticker, "folder": str(out), "files": {}, "flags": [], "status": "running"}
    ai = None
    if (keys.get("ANTHROPIC_API_KEY") or keys.get("PORTKEY_API_KEY")) and settings.get("ai", True) and not settings.get("fast"):
        try:
            import szyller_ai as AIM
            ai = AIM.AI(keys, log, model=settings.get("ai_model"))
            log.info(f"AI research step on: {ai.model} via {ai.via}")
        except Exception as e:
            log.warning(f"AI research step unavailable: {e}")
    try:
        _step(progress, 3, f"Found {title} ({ticker}), SEC CIK {cik}", log)
        facts_json = sec.company_facts(cik, ticker)
        F = S.Facts(facts_json, cik)
        sub = sec.submissions(cik, ticker)
        pred_cik, pred_note = None, None
        if not F.annual_period_ends():
            # a new holding company (reorganization) files 10-Ks only from its first full year: use the predecessor's history
            pred = sec.predecessor(cik, sub)
            if pred:
                pcik, pname = pred
                F = S.Facts(S.merge_facts(sec.company_facts(pcik), facts_json), cik)
                pred_cik = pcik
                pred_note = (f"{title} is a new holding company without 10-K history of its own; financial history is from its "
                             f"predecessor registrant {pname} (SEC CIK {pcik}), merged with the new company's filings")
                log.info(pred_note)
            else:
                rec = (sub.get("filings") or {}).get("recent") or {}
                forms = list(zip(rec.get("form", []), rec.get("filingDate", [])))
                ipo = [d for f, d in forms if f in ("S-1", "S-1/A", "424B4", "424B1", "F-1", "10-12B", "10-12B/A")]
                if ipo and not any(f in ("10-K", "10-K/A", "20-F", "40-F") for f, _ in forms):
                    raise ValueError(f"{title} became a public company recently (registration filed {min(ipo)}) and has not "
                                     "filed its first annual report (10-K) yet, so the audited multi-year statements this model "
                                     "needs are not in SEC data. It can be valued once its first 10-K is filed.")
                if any(f in ("20-F", "40-F") for f, _ in forms) and not any(f == "10-K" for f, _ in forms):
                    raise ValueError(f"{title} is a foreign private issuer whose annual report (Form 20-F/40-F) is prepared under "
                                     "IFRS or in a currency other than U.S. dollars; this model reads U.S. GAAP data in dollars, "
                                     "so it cannot value this company.")
        _step(progress, 10, "Reading five years of 10-K financial statements", log)
        fin = S.build_financials(F, log)
        flags = fin["flags"]
        if pred_note:
            flags.add("WARN", "predecessor", pred_note)
        bs = S.latest_balance_sheet(F, fin["period_ends"][-1], flags)
        # cover-page share count on the wrong scale (McDonald's tags 720.7 for 720.7 million): compare with the diluted
        # weighted average from the income statement, which build_financials has already checked for scale
        ref_sh = fin["rows"][fin["period_ends"][-1]].get("dil_shares")
        if ref_sh and bs.get("basic_shares") and not 0.3 <= bs["basic_shares"] / ref_sh <= 3:
            for k in (1e3, 1e6, 1e-3, 1e-6):
                if 0.5 <= bs["basic_shares"] * k / ref_sh <= 2:
                    flags.add("WARN", "shares", f"Cover-page shares outstanding ({bs['basic_shares']:,.4g}m) look mis-scaled vs "
                                                f"{ref_sh:,.1f}m diluted weighted shares; rescaled to {bs['basic_shares'] * k:,.1f}m")
                    bs["basic_shares"] *= k
                    break
        cls = S.classify(F, sub, fin)
        _step(progress, 18, f"Company type: {cls['type']}", log)
        if not cls["supported"] and not settings["allow_unsupported"]:
            raise Unsupported(cls["note"])
        if cls.get("note"):
            flags.add("WARN", "company type", cls["note"])

        _step(progress, 24, "Pulling market data, risk-free rate and equity risk premium", log)
        fmp = M.Fmp(keys.get("FMP_API_KEY"), log, cache_dir=cache_dir, day_cache=None if cache_dir else cfg.ROOT / "cache" / "daily")
        yahoo = Y.Yahoo(log, cache_dir=cache_dir)

        def profile(sym):
            """FMP quote first; Yahoo fills a missing quote or a missing beta."""
            p = fmp.profile(sym)
            if not p or p.get("price") is None:
                p = yahoo.profile(sym)
            elif p.get("beta") is None:
                yp = yahoo.profile(sym)
                if yp and yp.get("beta") is not None:
                    p["beta"], p["beta_source"] = yp["beta"], Y.Yahoo.PROVIDER
            return p

        def estimates(sym, fy0_end, lt, rev0):
            """FMP consensus first; Yahoo (revenue and EPS consensus) as the fallback."""
            e = fmp.estimates(sym)
            if e and P.ntm_from_estimates(e, fy0_end, today):
                return e
            margin = (lt["ebit"] + lt["da"]) / lt["revenue"] if lt and lt.get("revenue") and lt.get("ebit") is not None \
                and lt.get("da") is not None else None
            return yahoo.estimates(sym, fy0_end, rev0, margin) or e

        mkt = profile(ticker)
        if not mkt or mkt.get("price") is None:
            raise RuntimeError("No share price from Financial Modeling Prep or Yahoo Finance. Check the internet connection "
                               "and the FMP key in Szyller_API_Keys.env.")
        if mkt.get("provider") == Y.Yahoo.PROVIDER:
            flags.add("INFO", "market data", "Quote taken from Yahoo Finance because Financial Modeling Prep returned none")
        if mkt.get("beta") is None:
            flags.add("WARN", "beta", "No beta from the data providers; 1.00 used as a placeholder")
        # A stock split after the latest SEC share count (10-Q cover page) leaves SEC counts on the pre-split basis while
        # the price is already post-split (e.g. Netflix 10-for-1, November 2025): restate counts to the price's basis.
        try:
            splits_all = yahoo.splits(ticker) or []
        except Exception:
            splits_all = []

        def split_factor_after(d0):
            f = 1.0
            if not d0:
                return f
            d0 = dt.date.fromisoformat(str(d0)[:10])
            for sd, ratio in splits_all:
                if d0 < sd <= today and ratio and ratio > 0:
                    f *= ratio
            return f
        sh_date = (bs.get("meta", {}).get("basic_shares") or {}).get("end") or bs.get("date")
        f_sh = split_factor_after(sh_date)
        if f_sh != 1.0 and bs.get("basic_shares"):
            bs["basic_shares"] *= f_sh
            bs["options"] = (bs.get("options") or 0.0) * f_sh
            bs["rsus"] = (bs.get("rsus") or 0.0) * f_sh
            if bs.get("option_strike"):
                bs["option_strike"] /= f_sh
            flags.add("WARN", "shares", f"Stock split ({f_sh:g}-for-1) after the latest SEC share count ({sh_date}): shares, options "
                                        "and RSUs restated to the post-split basis so they match the share price")
        f_fy0 = split_factor_after(fin["period_ends"][-1])  # per-share history (LTM EPS) on today's share basis
        if mkt.get("market_cap") and bs.get("basic_shares"):
            implied = mkt["market_cap"] / 1e6 / bs["basic_shares"]
            if abs(implied / mkt["price"] - 1) > 0.15:
                flags.add("WARN", "shares", f"Provider market cap implies ${implied:,.2f}/share vs ${mkt['price']:,.2f} price; "
                                            "check the share count (share classes or a recent split)")
        pt = fmp.price_targets(ticker)
        if pt:
            pt["provider"] = "Financial Modeling Prep"
        else:
            pt = yahoo.price_targets(ticker)
        rf = M.treasury_10y(keys.get("FRED_API_KEY"), log, cache=cache_dir)
        erp = M.damodaran_erp(log, cache=cache_dir)
        rf_floor = float(os.environ.get("SZYLLER_RF_FLOOR", RF_FLOOR))
        if rf.get("value") is not None and rf["value"] < rf_floor:
            # When central-bank policy holds the 10-year yield far below its long-run level (2020-2022), valuation
            # practice (Kroll's normalized risk-free rate, 3.0-3.5% in that period) uses a normalized rate: otherwise the
            # cost of capital for a low-beta company falls to 3-4% and terminal values explode.
            flags.add("INFO", "risk-free rate", f"10-year Treasury yield {rf['value']:.2%} ({rf['date']}) is below the normalized "
                                                f"{rf_floor:.1%} floor; the normalized rate is used for the cost of capital")
            rf = {**rf, "value": rf_floor, "source": f"Normalized risk-free rate {rf_floor:.1%} (10-year Treasury {rf['value']:.2%} on "
                                                    f"{rf['date']}, FRED DGS10, below the floor; Kroll normalized-rate practice)"}
        if erp.get("fallback"):
            flags.add("WARN", "equity risk premium", erp["source"])
        hist, hist_src = fmp.history(ticker)
        if not hist:
            hist = yahoo.history(ticker); hist_src = Y.Yahoo.PROVIDER if hist else None
        if not hist:
            hist = M.stooq_history(ticker, log); hist_src = "Stooq" if hist else None
        try:
            bench = M.fred_series(keys.get("FRED_API_KEY"), "SP500", log, 400, cache=cache_dir)
            bench = [(d, v) for d, v in bench if not hist or d >= hist[0][0]]
        except Exception as e:
            bench = None
            log.warning(f"S&P 500 benchmark unavailable: {e}")
        if not hist:
            flags.add("INFO", "price history", "One-year price history unavailable from FMP, Yahoo Finance and Stooq; stock chart omitted")

        own = None
        try:  # own-history multiples (reference bar): needs split-adjusted long price history
            own = H.own_multiples(fin, yahoo.history_long(ticker), yahoo.splits(ticker))
            if own:
                flags.add("INFO", "own history", "Own 5-year median multiples at fiscal year-ends: "
                          + (f"{own['ev_ebitda']:.1f}x EV/EBITDA" if own.get("ev_ebitda") else "EV/EBITDA n/a") + ", "
                          + (f"{own['pe']:.1f}x P/E" if own.get("pe") else "P/E n/a"))
        except Exception as e:
            log.warning(f"Own-history multiples unavailable: {e}")
        _step(progress, 35, "Selecting comparable companies and reading their filings", log)
        lt_t = S.ltm(F, fin)
        r_fy0 = fin["rows"][fin["period_ends"][-1]]
        e_fy0 = (r_fy0.get("ebit") or 0) + (r_fy0.get("da") or 0) if r_fy0.get("ebit") is not None else None
        e_ltm = (lt_t["ebit"] + lt_t["da"]) if lt_t.get("ebit") is not None and lt_t.get("da") is not None else None
        if (e_fy0 is not None and e_fy0 <= 0) and (e_ltm is None or e_ltm <= 0):
            raise Unsupported(f"{title} is not yet profitable (EBITDA of ${e_fy0:,.0f}mm in its last fiscal year"
                              + (f" and ${e_ltm:,.0f}mm over the last twelve months" if e_ltm is not None else "") + "). Earnings- and "
                              "cash-flow-based methods give no meaningful value for a company before profitability, so it is not "
                              "rated rather than given a misleading target. Revenue-multiple and scenario approaches are needed instead.")
        est = estimates(ticker, fin["period_ends"][-1], lt_t, fin["rows"][fin["period_ends"][-1]].get("revenue"))
        est_src = (est[0].get("source") if est else None) or ("Financial Modeling Prep" if est else None)
        ntm_t = P.ntm_from_estimates(est, fin["period_ends"][-1], today)
        r0 = fin["rows"][fin["period_ends"][-1]]
        consensus_growth = consensus_growth2 = None
        if est:
            fut = sorted([e for e in est if e["date"][:10] > fin["period_ends"][-1]], key=lambda e: e["date"])
            if fut and fut[0].get("revenueAvg") and r0.get("revenue") and \
                    (dt.date.fromisoformat(fut[0]["date"][:10]) - dt.date.fromisoformat(fin["period_ends"][-1])).days < 400:
                consensus_growth = fut[0]["revenueAvg"] / 1e6 / r0["revenue"] - 1
                if len(fut) > 1 and fut[1].get("revenueAvg"):
                    consensus_growth2 = fut[1]["revenueAvg"] / fut[0]["revenueAvg"] - 1
        ytd_g, ytd_months, ytd_end = S.ytd_growth(F, fin)
        if consensus_growth is None and ytd_g is not None and ytd_months >= 6:
            consensus_growth = ytd_g
            flags.add("INFO", "forecast", f"FY1 revenue growth set to year-to-date growth of {ytd_g:.1%} "
                                          f"({ytd_months} months through {ytd_end}) because most of the year is already reported")
        elif est_src and consensus_growth is not None:
            flags.add("INFO", "forecast", f"FY1 revenue growth set to analyst consensus of {consensus_growth:.1%} ({est_src})")
        if est and any(e.get("ebitda_derived") for e in est):
            flags.add("INFO", "consensus", "Yahoo Finance has no EBITDA consensus: NTM EBITDA = consensus NTM revenue x LTM EBITDA margin "
                                           "(applied the same way to the company and every peer)")
        ytgt = mkt if mkt.get("provider") == Y.Yahoo.PROVIDER else yahoo.profile(ticker)  # Yahoo industry taxonomy for screening

        def peer_profile(sym):
            """Screening many candidates: Yahoo first to save the FMP daily quota, FMP as the fallback."""
            p = yahoo.profile(sym)
            return p if p and p.get("price") and p.get("market_cap") else fmp.profile(sym)

        n_cand = settings["max_peers"] + (5 if ai else 0)  # give the AI review a few more candidates to choose from
        peers, notes = P.build_peers(ticker, sec, fmp, log, today, n_cand, settings["extra_peers"],
                                     est_fn=estimates, profile_fn=peer_profile,
                                     target_mcap=(mkt.get("market_cap") or 0) / 1e6 or None, target_sic=cls.get("sic"),
                                     target_industry=(ytgt or {}).get("industry"), target_sector=(ytgt or {}).get("sector"))
        for n in notes:
            flags.add("INFO", "peers", n)
        ai_peer_notes = None
        if ai and len(peers) > 4:
            _step(progress, 52, "Claude is reviewing the peer set", log)
            try:
                ycand = {}
                cands = []
                for p_ in peers:
                    yp = yahoo.profile(p_["ticker"]) or {}
                    cands.append({"ticker": p_["ticker"], "name": p_["name"], "industry": yp.get("industry"),
                                  "mcap": (p_.get("price") or 0) * (p_.get("shares") or 0)})
                keep, dropped = ai.review_peers({"name": title, "ticker": ticker, "industry": (ytgt or {}).get("industry"),
                                                 "description": (mkt or {}).get("description") or (ytgt or {}).get("description")},
                                                cands, settings["max_peers"])
                if len(keep) >= 4:
                    order = [k["ticker"].upper() for k in keep]
                    peers = sorted([p_ for p_ in peers if p_["ticker"].upper() in order], key=lambda p_: order.index(p_["ticker"].upper()))
                    ai_peer_notes = {"kept": keep, "dropped": dropped}
                    flags.add("INFO", "peers", "Claude reviewed the peer set: kept " + ", ".join(order) +
                              ("; dropped " + "; ".join(f"{d['ticker']} ({d['reason']})" for d in dropped) if dropped else ""))
                else:
                    peers = peers[:settings["max_peers"]]
            except Exception as e:
                log.warning(f"AI peer review failed, using the data pipeline's ranking: {e}")
                peers = peers[:settings["max_peers"]]
        else:
            peers = peers[:settings["max_peers"]]
        basis = "NTM" if (ntm_t and sum(1 for p in peers if p.get("ntm_ebitda")) >= 3) else "LTM"
        if basis == "LTM":
            flags.add("INFO", "comps basis", "Consensus estimates unavailable for the company and/or peers on the free data plan; "
                                             "comps use LTM multiples on both sides (Inputs D77 = 2)")
        if len(peers) < 3:
            flags.add("WARN", "peers", f"Only {len(peers)} usable peers found; comps are not weighted (add peers on the Comps tab or in settings)")
        if fmp.rate_limited:
            flags.add("WARN", "data plan", "Financial Modeling Prep's free daily limit was reached; Yahoo Finance filled in where it could. "
                      "Peer lists come only from FMP, so if few peers were found, run this company again tomorrow.")
        if fmp.blocked:
            flags.add("INFO", "data plan", "Endpoints not available on the FMP plan: " + "; ".join(sorted(set(fmp.blocked))[:8]))

        ctx = {"info": {"cik": cik, "ticker": ticker, "title": title, "facts": F}, "fin": fin, "bs": bs, "mkt": mkt, "rf": rf, "erp": erp,
               "pt": pt, "peers": peers, "basis": basis, "consensus_growth": consensus_growth, "consensus_growth2": consensus_growth2, "classification": cls,
               "flags": flags, "settings": settings, "valuation_date": today, "est_src": est_src, "hist_src": hist_src,
               "yahoo_used": sorted(yahoo.used), "ntm_target": ntm_t, "own_multiples": own,
               "ltm_target": {"revenue": lt_t.get("revenue"),
                              "ebitda": (lt_t["ebit"] + lt_t["da"]) if lt_t.get("ebit") is not None and lt_t.get("da") is not None else None,
                              "eps": (lt_t["net_income"] / (r0["dil_shares"] * f_fy0)) if lt_t.get("net_income") is not None and r0.get("dil_shares") else None}}
        ctx["sources"] = build_sources(ctx, today.isoformat())
        ctx["captive_debt"] = 0.0
        if "captive finance" in cls["type"]:
            ctx["captive_debt"] = min((bs.get("debt") or 0) * 0.9, cls.get("fin_receivables") or 0)
            flags.add("WARN", "captive finance", f"Estimated finance-arm debt of ${ctx['captive_debt']:,.0f}mm (customer financing receivables, "
                      "assumed fully debt-funded) is excluded from net debt because its interest is already inside EBIT. "
                      "Replace with the exact finance-segment debt from the 10-K supplemental schedule (Inputs D43).")
        ctx["roic"] = H.roic_history(fin, ctx["captive_debt"])
        if ctx["roic"]:
            rm = ctx["roic"]["median"]
            flags.add("INFO", "return on capital", ("Book equity is too small to measure ROIC (large buybacks); " if rm > 5 else
                      f"Median ROIC (last 3 years) {rm:.1%}; ") + "steady-state reinvestment = growth / RONIC (RONIC floored at WACC, capped at 40%)")
        else:
            flags.add("WARN", "return on capital", "ROIC could not be measured (equity or debt missing); RONIC set to WACC, the conservative no-moat case")
        n_beta = sum(1 for p in peers if p.get("beta"))
        ctx["beta_choice"] = 2 if n_beta >= 5 else 1
        if ctx["beta_choice"] == 2:
            flags.add("INFO", "beta", f"Bottom-up beta used: median unlevered beta of {n_beta} peers, relevered at the company's debt/equity "
                                      "(more stable than a single regression beta)")

        _step(progress, 50, "Building the Excel valuation model", log)
        model_path = out / cfg.output_name(ticker, "Valuation_Model", "xlsx")
        fill_model(cfg.TEMPLATE_MODEL, model_path, ctx, log)
        result["files"]["model"] = str(model_path)

        _step(progress, 60, "Recalculating the model in Excel", log)
        recalc(model_path, log)
        m = read_model(model_path)
        for attempt in range(2):  # Excel occasionally saves without results (e.g. another run using Excel at the same moment)
            if isinstance((m.get("rec") or {}).get("pt"), (int, float)):
                break
            log.warning("The model came back without results; recalculating again")
            import time
            time.sleep(5 + 5 * attempt)
            recalc(model_path, log)
            m = read_model(model_path)
        else:
            if not isinstance((m.get("rec") or {}).get("pt"), (int, float)):
                raise RuntimeError("Excel did not calculate the model (no price target). Close other Excel windows or runs and try again.")
        if not isinstance(m["rec"].get("pt"), (int, float)) or m["rec"]["pt"] <= 0 or (m["rec"].get("fair_value_today") or 0) <= 0:
            raise Unsupported(f"The valuation of {title} comes out at zero or below (its cash flows do not yet cover its costs and "
                              "investment), which is not a meaningful price target. Not rated.")
        result["summary"] = {"rating": m["rec"]["rating"], "pt": m["rec"]["pt"], "price": m["rec"]["price"],
                             "total_return": m["rec"]["total_return"], "checks": m["checks"]["status"],
                             "dcf_pgm": m["dcf"]["pgm"]["price"], "dcf_exit": m["dcf"]["exit"]["price"], "comps": None if not peers else (m.get("relative_price") if m.get("relative_price") is not None else m["comps_price"]),
                             "wacc": m["wacc"]["wacc"], "basis": basis, "company_type": cls["type"], "n_peers": len(peers),
                             "model_version": MODEL_VERSION, "relative": m.get("relative_price"),
                             "consensus_pt": (pt or {}).get("consensus"), "consensus_low": (pt or {}).get("low"),
                             "consensus_high": (pt or {}).get("high")}
        try:
            rc = yahoo.recommendation(ticker)
            if rc:
                result["summary"].update(consensus_rating=rc["key"], consensus_mean=rc["mean"], consensus_n=rc["n"])
                if not result["summary"]["consensus_pt"]:
                    result["summary"]["consensus_pt"] = rc["target_mean"]
        except Exception:
            pass

        try:  # sanity check between the two terminal-value methods
            cross, exitm = m["dcf"]["pgm"].get("cross"), m["dcf"]["exit"].get("g_or_mult")
            if isinstance(cross, (int, float)) and isinstance(exitm, (int, float)) and exitm > 0 and not 0.6 <= cross / exitm <= 1.6:
                flags.add("WARN", "terminal value", f"The perpetuity-growth DCF implies {cross:.1f}x terminal EBITDA vs the {exitm:.1f}x exit "
                          "multiple from peers. Big gaps usually mean the growth or WACC assumptions, or the peer multiples, need review.")
        except Exception:
            pass
        # reasonableness checks and confidence grade (independent data cross-check on live runs only)
        try:
            import szyller_quality as Q
            live = (dt.date.today() - today).days <= 7
            indep = yahoo.fundamentals(ticker) if live and not settings.get("fast") else None
            hm = []
            for e_ in fin["period_ends"][-5:]:
                rr = fin["rows"][e_]
                if rr.get("revenue") and rr.get("ebit") is not None and rr.get("da") is not None and rr["revenue"] > 0:
                    hm.append((rr["ebit"] + rr["da"]) / rr["revenue"])
            quality = Q.evaluate(m, result["summary"], indep=indep, ltm=ctx["ltm_target"], n_peers=len(peers), live=live,
                                 hist_margins=hm)
            result["quality"] = quality
            result["summary"]["confidence"] = quality["grade"]
            for c in quality["checks"]:
                if c["status"] != "pass":
                    flags.add("ERROR" if c["kind"] == "data" and c["status"] == "fail" else "WARN", f"check: {c['name'].lower()}",
                              c["detail"])
            log.info(f"Confidence {quality['grade']}: {quality['passed']} of {quality['total']} reasonableness checks passed")
        except Exception as e:
            log.warning(f"Reasonableness checks failed to run: {e}")
            result["quality"] = None
        m["quality"] = result.get("quality")
        charts, run_info = {}, {}
        if not settings.get("fast"):  # backtests skip the documents and charts
            _step(progress, 70, "Drawing charts", log)
            deck_style = "wbi" if str(settings.get("deck_style", "firm")).lower().startswith("wbi") else "firm"
            charts = {"football": football_field(m, out / "_chart_football.png"),
                      "football_wide": football_field(m, out / "_chart_football_wide.png", w=12.3, h=5.0, style=deck_style)}
            if hist:
                charts["price"] = price_chart(hist, bench, ticker, out / "_chart_price.png")
            providers = ["Financial Modeling Prep"] if mkt.get("provider") != Y.Yahoo.PROVIDER else []
            if yahoo.used:
                providers.append("Yahoo Finance")
            run_info = {"position_text": "does" if settings.get("holds_position") else "does not", "sources": ctx["sources"], "price_history": hist, "bench_history": bench, "profile": mkt, "peers": peers,
                        "provider": " and ".join(providers) or "Financial Modeling Prep"}

            narrative = {}
            if ai:
                _step(progress, 74, "Claude is reading the 10-K and earnings release and writing the research", log)
                try:
                    import szyller_ai as AIM
                    import szyller_filings as FL
                    FLC = FL.Filings(sec, cfg.ROOT / "cache" / "filings", log)
                    filings = FLC.latest(cik, ticker, sub, today)
                    if pred_cik and not (filings or {}).get("10-K"):  # 10-K still filed by the predecessor
                        old = FLC.latest(pred_cik, f"{ticker}_predecessor", sec.submissions(pred_cik), today) or {}
                        if old.get("10-K"):
                            filings = {**(filings or {}), "10-K": old["10-K"]}
                    if not filings:
                        flags.add("WARN", "AI research", "Could not read the 10-K text from SEC EDGAR; written sections use model numbers only")
                    facts = AIM.facts_for_ai(m, run_info, list(flags))
                    narrative = ai.write_report(facts, filings)
                    fact = None
                    if filings and settings.get("fact_check", True):
                        _step(progress, 76, "An independent model is fact-checking every sentence against the filings", log)
                        try:
                            ver = AIM.Verifier(keys, log)
                            _, blocks_ = AIM.sources_and_blocks(filings)
                            claims = AIM.claims_from_report(narrative)
                            res = ver.check(claims, blocks_)
                            bad = [r for r in res if r["verdict"] != "supported"]
                            revised = False
                            if bad:
                                log.info(f"Fact check: {len(bad)} of {len(res)} sentences not fully supported; asking Claude to correct them")
                                audit_keep = narrative.get("_audit")
                                narrative = {**AIM.revise_report(ai, facts, filings, narrative, bad), "_audit": audit_keep}
                                allowed_ = AIM.allowed_numbers(facts, blocks_)
                                narrative["_audit"]["untraced_numbers"] = sorted(AIM.audit(narrative, allowed_))
                                claims = AIM.claims_from_report(narrative)
                                res = ver.check(claims, blocks_)
                                bad = [r for r in res if r["verdict"] != "supported"]
                                revised = True
                            fact = {"model": ver.model, "checked": len(res), "supported": sum(r["verdict"] == "supported" for r in res),
                                    "partly": [r for r in res if r["verdict"] == "partly"], "unsupported": [r for r in res if r["verdict"] == "unsupported"],
                                    "revised": revised, "usage": ver.usage}
                            if bad:
                                flags.add("WARN", "AI fact check", f"{len(bad)} of {len(res)} sentences citing the filings were not fully confirmed by "
                                          f"an independent model ({ver.model}); see Sources & Quality before sending")
                            else:
                                flags.add("INFO", "AI fact check", f"All {len(res)} sentences citing the 10-K or earnings release were confirmed by an "
                                          f"independent model ({ver.model})")
                        except Exception as e:
                            log.warning(f"Fact check failed: {e}")
                            flags.add("WARN", "AI fact check", f"The independent fact check could not run ({str(e)[:160]})")
                    narrative["_deck_fn"] = lambda items: ai.fill_deck(facts, filings, narrative, items)[0]
                    aud = narrative["_audit"]
                    if aud["untraced_numbers"]:
                        flags.add("WARN", "AI number audit", f"{len(aud['untraced_numbers'])} figure(s) in the written sections could not be traced "
                                  "to the model or the filings: " + ", ".join(aud["untraced_numbers"][:12]) + ". Check them before sending.")
                    else:
                        flags.add("INFO", "AI number audit", "Every figure in the written sections traces to the model or the SEC filings")
                    result["ai"] = {"model": aud["model"], "usage": dict(ai.usage), "untraced": aud["untraced_numbers"],
                                    "sources": aud["sources"], "peers": ai_peer_notes, "fact_check": fact,
                                    "headline": narrative.get("headline"),
                                    "theses": [t.get("headline") for t in (narrative.get("theses") or []) if isinstance(t, dict)]}
                    run_info["ai"] = result["ai"]
                except Exception as e:
                    log.error(f"AI research step failed: {e}\n{traceback.format_exc()}")
                    flags.add("WARN", "AI research", f"The AI writing step failed ({e}); written sections show placeholders")
                    narrative = {}
            _step(progress, 78, "Writing the equity research report", log)
            result["files"]["report"] = str(fill_report(cfg.TEMPLATE_REPORT, out / cfg.output_name(ticker, "Equity_Research_Report", "docx"), m, run_info, charts, narrative=narrative, log=log))
            _step(progress, 86, "Building the pitch deck", log)
            deck_tpl = cfg.TEMPLATE_DECK_WBI if deck_style == "wbi" and cfg.TEMPLATE_DECK_WBI.exists() else cfg.TEMPLATE_DECK
            result["files"]["deck"] = str(fill_deck(deck_tpl, out / cfg.output_name(ticker, "Pitch_Deck", "pptx"), m, run_info, charts, narrative=narrative, log=log))
            _step(progress, 93, "Writing the sources and methodology document", log)
            result["files"]["sources"] = str(fill_sources_doc(cfg.TEMPLATE_SOURCES, out / cfg.output_name(ticker, "Sources_and_Methodology", "docx"), m, run_info, log=log))
            _step(progress, 97, "Exporting the Power BI dataset", log)
            try:
                result["files"]["powerbi_data"] = str(PB.export_dataset(m, run_info, {"summary": result["summary"], "flags": list(flags), "quality": result.get("quality")},
                                                                        out, f"{cfg.AUTHOR_PREFIX}_{ticker}"))
                pbip = PB.ensure_project(cfg.ROOT / "PowerBI", cfg.OUTPUTS, Path(__file__).resolve().parent / "powerbi_assets" / "CY24SU10.json")
                result["files"]["powerbi_project"] = str(pbip)
            except Exception as e:
                flags.add("WARN", "Power BI", f"Power BI export failed: {e}")
                log.error(f"Power BI export failed: {e}\n{traceback.format_exc()}")
            keep = out / cfg.output_name(ticker, "Football_Field", "png")
            if charts.get("football_wide") and Path(charts["football_wide"]).exists():
                Path(charts["football_wide"]).replace(keep)
                result["files"]["football_png"] = str(keep)
            for p in out.glob("_chart_*.png"):
                p.unlink()
        result["sources"] = [{k: x.get(k) for k in ("id", "title", "provider", "link", "used_for", "accessed", "value")} for x in ctx["sources"]]
        result["details"] = {"football": m["football"], "pt_build": m["pt_build"], "scenarios": m["scenarios"],
                             "checks": m["checks"], "market": {k: m["market"].get(k) for k in ("market_cap", "ev", "low52", "high52", "pt_low", "pt_high", "dps")},
                             "company": m["company"], "method_text": m["rec"].get("method_text"), "peers": m["peers"],
                             "comps_basis": m.get("comps_basis"), "years": m["years"],
                             "revenue": m["is"].get("revenue"), "ebitda_margin": m["is"].get("ebitda_margin"),
                             "reverse": {**(m.get("reverse") or {}), "base_g": m["dcf"]["pgm"].get("g_or_mult"),
                                         "base_exit": m["dcf"]["exit"].get("g_or_mult"), "price": m["rec"].get("price")},
                             "own_multiples": own,
                             "roic": ctx.get("roic"), "ronic": m.get("ronic"), "comps_adj": m.get("comps_adj")}
        result["flags"] = list(flags)
        result["status"] = "done"
        if not settings.get("fast") and output_root is None:
            try:
                import szyller_track as T
                T.record(result)
            except Exception as e:
                log.warning(f"Track record not updated: {e}")
        _step(progress, 100, f"Done: {m['rec']['rating']}, 12-month target ${m['rec']['pt']:,.2f} ({m['rec']['total_return']:.1%} total return)", log)
    except Unsupported as e:
        result.update(status="unsupported", message=str(e))
        log.warning(f"Unsupported company: {e}")
    except Exception as e:
        result.update(status="error", message=str(e))
        log.error(f"FAILED: {e}\n{traceback.format_exc()}")
    finally:
        (out / cfg.output_name(ticker, "Run_Summary", "json")).write_text(json.dumps(result, indent=2, default=str), encoding="utf-8")
    return result
