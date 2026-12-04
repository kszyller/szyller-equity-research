"""Fill the equity research report template with model numbers, tables and charts.
Narrative sections (theses, industry, risks...) stay as marked placeholders until the AI research step fills them."""
from docx import Document
import szyller_fmt as F
from szyller_docx_util import replace_runs, set_cell, fill_table, resize_rows, find_table, table_to_picture

FY_IDX = [2, 3, 4, 5, 6, 7]  # template columns [2023A..2028E] -> model years FY-2A .. FY+3E


def _row(vals, idx, f):
    return [f(vals[i]) for i in idx]


def fill_report(template, out_path, m, run, charts, narrative=None, log=None):
    doc = Document(template)
    c, rec, mk, w, dcf = m["company"], m["rec"], m["market"], m["wacc"], m["dcf"]
    narrative = narrative or {}
    yrs = m["years"]
    headline = narrative.get("headline") or (f"Initiating at {rec['rating'].title()} with a {F.usd(rec['pt'])} 12-Month Price Target "
                                              f"({F.pct(rec['total_return'])} Expected Total Return)")
    pt_rows = m["pt_build"]
    weights = " / ".join(F.pct(r["weight"], 0) for r in pt_rows)
    valuation_text = (f"Our 12-month price target of {F.usd(rec['pt'])} rolls a weighted fair value of {F.usd(rec['fair_value_today'])} "
                      f"forward at the {F.pct(w['ke'])} cost of equity, less dividends. Fair value weights the perpetuity-growth DCF, "
                      f"exit-multiple DCF and trading comps at {weights} ({rec['method_text']}). Key inputs: WACC {F.pct(w['wacc'])}, "
                      f"terminal growth {F.pct(dcf['pgm']['g_or_mult'])}, exit multiple {F.mult(dcf['exit']['g_or_mult'])} EBITDA.")
    mapping = {
        "[Company Name] ([EXCHANGE]: [TICKER])": f"{c['name']} ({c['exchange']}: {c['ticker']})",
        "[Company Name] ([TICKER])": f"{c['name']} ({c['ticker']})",
        "[Sector]  |  [Month DD, YYYY]": f"{c['sector']}  |  {F.date(c['valuation_date'])}",
        "RATING: [BUY]": f"RATING: {rec['rating']}",
        "Price Target: $[XX.XX]": f"Price Target: {F.usd(rec['pt'])}",
        "Current Price: $[XX.XX]  |  Total Return: [XX.X]%": f"Current Price: {F.usd(rec['price'])}  |  Total Return: {F.pct(rec['total_return'])}",
        "[purpose, e.g. for personal research]": f"for {c['purpose'].lower()}" if c.get("purpose") else "for personal research",
        "Data as of [date]": f"Data as of {F.date(c['valuation_date'])}",
        "[Data provider] as of [date]": f"{run.get('provider') or 'Financial Modeling Prep'} as of {F.date(c['valuation_date'])}",
        "[TICKER]": c["ticker"],
        "[does / does not]": run.get("position_text") or "does not",
    }
    plain = {}
    # paragraphs whose whole run is a placeholder we can now write deterministically
    for p_key, text in (("[Headline: one line stating the call", headline), ("[2 sentences: 12-month price target", valuation_text)):
        mapping_full = None
    replace_runs(doc, mapping)
    from szyller_docx_util import all_paragraphs
    from docx.shared import RGBColor
    for p in all_paragraphs(doc):
        for r in p.runs:
            if r.text.startswith("[Headline: one line stating the call"):
                r.text = headline
            elif r.text.startswith("[2 sentences: 12-month price target"):
                r.text = valuation_text
                r.font.italic = False; r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
            elif r.text.startswith("[One sentence naming the primary valuation method"):
                r.text = f"Primary method and rationale: {rec['method_text']}."
                r.font.italic = False; r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
            for k, v in narrative.get("replace", {}).items():
                if r.text.startswith(k):
                    r.text = v; r.font.italic = False; r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

    # ---- page 1 sidebar ----
    kv = find_table(doc, "Ticker / Exchange")
    if kv is not None:
        vals = {"Ticker / Exchange": f"{c['ticker']} / {c['exchange']}", "Sector": c["sector"] or "–", "Industry": c["industry"] or "–",
                "52-week range": f"{F.usd(mk['low52'])} – {F.usd(mk['high52'])}", "Market cap": F.bn(mk["market_cap"]),
                "Enterprise value": F.bn(mk["ev"]), "Shares outstanding": f"{F.money(mk['fdso'], 1)}mm",
                "Free float": "–",
                "Avg. daily volume": f"{F.num(mk['adv'], 1)}mm", "Beta": F.num(mk["beta_used"]), "Dividend yield": F.pct(mk["div_yield"])}
        for row in kv.rows:
            k = row.cells[0].text.strip()
            if k in vals:
                set_cell(row.cells[1], vals[k])
    fs = find_table(doc, "FY ($mm)")
    if fs is not None:
        idx = [3, 4, 5, 6]
        set_cell(fs.rows[0].cells[1], yrs[3][2:]); set_cell(fs.rows[0].cells[2], yrs[4][2:]); set_cell(fs.rows[0].cells[3], yrs[5][2:]); set_cell(fs.rows[0].cells[4], yrs[6][2:])
        IS = m["is"]
        ev = mk["ev"]
        rows = [_row(IS["revenue"], idx, F.money), _row(IS["growth"], idx, F.pct), _row(IS["ebitda"], idx, F.money),
                _row(IS["ebitda_margin"], idx, F.pct), _row(IS["eps"], idx, lambda x: F.num(x)),
                [F.mult(rec["price"] / IS["eps"][i]) if isinstance(IS["eps"][i], (int, float)) and IS["eps"][i] > 0 else "NM" for i in idx],
                [F.mult(ev / IS["ebitda"][i]) if isinstance(IS["ebitda"][i], (int, float)) and IS["ebitda"][i] > 0 else "NM" for i in idx]]
        fill_table(fs, rows, 1, 1)
    # ---- charts ----
    t = find_table(doc, "[Chart: 12-month share price")
    if t is not None and charts.get("price"):
        table_to_picture(t, charts["price"], 4.3)
    elif t is not None:
        set_cell(t.rows[0].cells[0], "One-year price history unavailable on the current data plan")
    t = find_table(doc, "[Chart: valuation football field")
    if t is not None and charts.get("football"):
        table_to_picture(t, charts["football"], 6.6)

    # ---- financial tables ----
    IS = m["is"]
    t = find_table(doc, "$mm, FY ending")
    if t is not None:
        set_cell(t.rows[0].cells[0], f"$mm, FY ending {c['fy0_end'].strftime('%b')}")
        for j, i in enumerate(FY_IDX):
            set_cell(t.rows[0].cells[1 + j], yrs[i][2:])
        fill_table(t, [_row(IS["revenue"], FY_IDX, F.money), _row(IS["growth"], FY_IDX, F.pct), _row(IS["gross_profit"], FY_IDX, F.money),
                       _row(IS["gross_margin"], FY_IDX, F.pct), _row(IS["ebitda"], FY_IDX, F.money), _row(IS["ebitda_margin"], FY_IDX, F.pct),
                       _row(IS["net_income"], FY_IDX, F.money), _row(IS["eps"], FY_IDX, F.num)], 1, 1)
    t = find_table(doc, "Ratio")
    if t is not None:
        hx = m["hist_extra"]
        for j, i in enumerate([2, 3, 4]):
            set_cell(t.rows[0].cells[1 + j], yrs[i][2:])
        lev = [hx["debt"][i] / IS["ebitda"][i] if isinstance(hx["debt"][i], (int, float)) and IS["ebitda"][i] else None for i in (2, 3, 4)]
        capex = [IS["capex"][i] / IS["revenue"][i] if IS["revenue"][i] else None for i in (2, 3, 4)]
        fill_table(t, [["EBITDA margin"] + [F.pct(IS["ebitda_margin"][i]) for i in (2, 3, 4)] + [F.pct(m["peer_stats"]["median"]["margin"])],
                       ["FCF conversion (FCF / net income)"] + [F.pct(hx["fcf_conversion"][i]) for i in (2, 3, 4)] + ["–"],
                       ["Total debt / EBITDA"] + [F.mult(x) for x in lev] + ["–"],
                       ["CapEx / revenue"] + [F.pct(x) for x in capex] + ["–"]], 1, 0)
    t = find_table(doc, "Method")
    if t is not None:
        b = m["pt_build"]
        fill_table(t, [[None, F.usd(b[0]["value"]), F.pct(b[0]["weight"], 0), F.usd(b[0]["contribution"])],
                       [None, F.usd(b[1]["value"]), F.pct(b[1]["weight"], 0), F.usd(b[1]["contribution"])],
                       [None, F.usd(b[2]["value"]), F.pct(b[2]["weight"], 0), F.usd(b[2]["contribution"])],
                       [None, None, "100%", F.usd(rec["fair_value_today"])],
                       [None, None, None, F.usd(rec["growth_to_target"])],
                       [None, None, None, F.usd(rec["dividends"])],
                       [None, None, None, F.usd(rec["pt"])]], 1, 0)
    t = find_table(doc, "Input")
    if t is not None:
        src = run.get("source_labels", {})
        beta_src = "Relevered peer median (Hamada)" if w["beta_choice"] == 2 else src.get("beta", "Data provider")
        fill_table(t, [[None, F.pct(w["rf"], 2), src.get("rf", "FRED DGS10")], [None, F.pct(w["erp"], 2), src.get("erp", "Damodaran")],
                       [None, F.num(w["beta"]), beta_src], [None, F.pct(w["ke"]), "CAPM"], [None, F.pct(w["kd"]), src.get("kd", "Model input")],
                       [None, F.pct(w["tax"], 0), "Marginal rate"], [None, F.pct(w["debt_weight"], 0), "Market values"],
                       [None, F.pct(w["wacc"]), "Calculated"]], 1, 0)
    for tt in [x for x in doc.tables if len(x.columns) == 3 and x.rows[0].cells[0].text.strip() == "$mm" and x.rows[0].cells[1].text.strip() == "Perpetuity growth"]:
        p, e = dcf["pgm"], dcf["exit"]
        fill_table(tt, [[None, F.money(p["sum_pv"]), F.money(e["sum_pv"])], [None, F.money(p["pv_tv"]), F.money(e["pv_tv"])],
                        [None, F.money(p["ev"]), F.money(e["ev"])], ["Less: net debt & other claims", F.money(-dcf["net_claims"]), F.money(-dcf["net_claims"])],
                        [None, F.money(p["equity"]), F.money(e["equity"])], [None, F.money(dcf["fdso"], 1), F.money(dcf["fdso"], 1)],
                        [None, F.usd(p["price"]), F.usd(e["price"])], [None, F.pct(p["tv_share"]), F.pct(e["tv_share"])],
                        ["Implied exit multiple / implied perpetual growth", F.mult(p["cross"]), F.pct(e["cross"])]], 1, 0)
    for key, head, cf in (("pgm", "WACC \\ g", lambda x: F.pct(x, 2)), ("exit", "WACC \\ Multiple", F.mult)):
        t = find_table(doc, head)
        if t is not None:
            sg = m["sens"][key]
            for j, cv in enumerate(sg["cols"]):
                set_cell(t.rows[0].cells[1 + j], cf(cv))
            fill_table(t, [[F.pct(sg["rows"][i], 1)] + [F.usd(x, 0) if isinstance(x, (int, float)) else str(x) for x in sg["grid"][i]] for i in range(5)], 1, 0)
    for tt in [x for x in doc.tables if x.rows[0].cells[0].text.strip() == "Company" and len(x.columns) == 8]:
        peers = m["peers"]
        ltm = m["comps_basis"] == "LTM"
        k_rev, k_ebitda, k_pe = ("ev_rev_ltm", "ev_ebitda_ltm", "pe_ltm") if ltm else ("ev_rev_ntm", "ev_ebitda_ntm", "pe_ntm")
        tag = "LTM" if ltm else "NTM"
        for j, h in enumerate([f"EV/Rev. {tag}", f"EV/EBITDA {tag}", f"P/E {tag}", "Rev. growth" if not ltm else "EBITDA margin", "EBITDA margin" if not ltm else "Beta"]):
            set_cell(tt.rows[0].cells[3 + j], h)
        resize_rows(tt, max(len(peers), 1) + 3)
        def tail(p_or_s, is_stat=False):
            return [F.pct(p_or_s["margin"]), F.num(p_or_s.get("beta")) if not is_stat else "–"] if ltm else [F.pct(p_or_s["growth"]), F.pct(p_or_s["margin"])]
        rows = [[p["name"], p["ticker"], F.num(p["market_cap"] / 1000, 1), F.mult(p[k_rev]), F.mult(p[k_ebitda]), F.mult(p[k_pe])] + tail(p) for p in peers] \
            or [["Peers pending", "", "", "", "", "", "", ""]]
        st = m["peer_stats"]; tm = m["target_multiples"]
        for lab, s_ in (("Mean", st["mean"]), ("Median", st["median"])):
            rows.append([lab, "", "", F.mult(s_[k_rev]), F.mult(s_[k_ebitda]), F.mult(s_[k_pe])] + tail(s_, True))
        rows.append([c["name"], c["ticker"], F.num(mk["market_cap"] / 1000, 1), F.mult(tm[k_rev]), F.mult(tm[k_ebitda]), F.mult(tm[k_pe])]
                    + ([F.pct(tm["margin"]), F.num(mk["beta_used"])] if ltm else [F.pct(tm["growth"]), F.pct(tm["margin"])]))
        fill_table(tt, rows, 1, 0)
    for tt in [x for x in doc.tables if len(x.columns) == 4 and x.rows[0].cells[1].text.strip() == "Bear"]:
        sc = m["scenarios"]
        cols = ["Bear", "Base", "Bull"]
        fill_table(tt, [[None] + [F.pct(sc[k]["rev_cagr"]) for k in cols], [None] + [F.pct(sc[k]["ebitda_margin_fy5"]) for k in cols],
                        [None] + [F.mult(sc[k]["multiple"]) for k in cols], ["12-month price target"] + [F.usd(sc[k]["pt"]) for k in cols],
                        ["Expected total return"] + [F.pct(sc[k]["total_return"]) for k in cols]], 1, 0)
    # appendix: working capital & debt, cash flow
    apx = [x for x in doc.tables if x.rows[0].cells[0].text.strip() == "$mm" and len(x.columns) == 7]
    if len(apx) >= 2:
        bs_t, cf_t = apx[0], apx[1]
        for tt in (bs_t, cf_t):
            for j, i in enumerate(FY_IDX):
                set_cell(tt.rows[0].cells[1 + j], yrs[i][2:])
        hx = m["hist_extra"]
        def hrow(lst):  # historical-only list (5 values) mapped onto the 6 report columns
            return [F.money(lst[i]) if i < 5 else "–" for i in FY_IDX]
        resize_rows(bs_t, 7)
        fill_table(bs_t, [["Accounts receivable"] + _row(IS["ar"], FY_IDX, F.money), ["Inventory"] + _row(IS["inventory"], FY_IDX, F.money),
                          ["Other current assets"] + _row(IS["other_ca"], FY_IDX, F.money), ["Accounts payable"] + _row(IS["ap"], FY_IDX, F.money),
                          ["Accrued & other current liabilities"] + _row(IS["other_cl"], FY_IDX, F.money),
                          ["Net working capital"] + _row(IS["nwc"], FY_IDX, F.money), ["Total debt"] + hrow(hx["debt"])], 1, 0)
        ufcf = [None] * 5 + dcf["ufcf"]
        resize_rows(cf_t, 5)
        fill_table(cf_t, [["Cash from operations"] + hrow(hx["cfo"]), ["Capital expenditures"] + _row(IS["capex"], FY_IDX, lambda x: F.money(-x if isinstance(x, (int, float)) else x)),
                          ["Free cash flow (CFO - CapEx)"] + hrow(hx["fcf"]), ["Unlevered free cash flow (forecast)"] + [F.money(ufcf[i]) if ufcf[i] is not None else "–" for i in FY_IDX],
                          ["Stock-based compensation"] + hrow(hx["sbc"])], 1, 0)
        for p in doc.paragraphs:
            if p.text.strip() == "Condensed Balance Sheet":
                p.runs[0].text = "Working Capital and Debt"
    # sources list (Appendix B): replace the placeholder numbered items with the run's numbered sources
    srcs = run.get("sources", [])
    if srcs:
        import copy
        from docx.text.paragraph import Paragraph
        olds = [p for p in doc.paragraphs if p._p.pPr is not None and p._p.pPr.numPr is not None
                and p.text.startswith(("[Company] ", "Market data and peer", "10-year U.S.", "[Industry source]"))]
        if olds:
            prev = olds[-1]
            for s_ in srcs:
                el = copy.deepcopy(olds[0]._p)
                prev._p.addnext(el)
                para = Paragraph(el, olds[0]._parent)
                for r in para.runs[1:]:
                    r._r.getparent().remove(r._r)
                para.runs[0].text = (f"[{s_['id']}] {s_['title']}" + (f", {s_['link']}" if s_.get("link") else "")
                                     + (f" (accessed {s_['accessed']})" if s_.get("accessed") else ""))
                para._p.pPr.remove(para._p.pPr.numPr)
                prev = para
            for p in olds:
                p._p.getparent().remove(p._p)
    if narrative.get("theses"):
        from szyller_narrative import apply_report
        caps = {(x.get("ticker") or "").upper(): x.get("market_cap") for x in m.get("peers") or []}
        caps[(c.get("ticker") or "").upper()] = (mk.get("market_cap") or 0) / 1e6 if (mk.get("market_cap") or 0) > 1e7 else mk.get("market_cap")
        apply_report(doc, narrative, m, caps)
    _add_price_implies(doc, m)
    _fit_page_one(doc, log)
    doc.save(out_path)
    if log: log.info(f"Report saved: {out_path}")
    return out_path


def _fit_page_one(doc, log=None, max_chars=2100):
    """Page 1 is a two-column table; when the written summary is long, the price chart at its foot spills onto page 2
    and the hard page break after the table would then leave page 2 almost empty. In that case the break is removed so
    Section 1 follows the chart directly."""
    from docx.oxml.ns import qn
    if not doc.tables:
        return
    tbl = doc.tables[0]
    n = sum(len(p.text) for p in tbl.rows[0].cells[0].paragraphs)
    if n <= max_chars:
        return
    el = tbl._tbl.getnext()
    for _ in range(4):  # the break paragraph sits right after the page-1 table (possibly after the banner spacer)
        if el is None:
            return
        brs = [b for b in el.iter(qn("w:br")) if b.get(qn("w:type")) == "page"]
        if brs and el.tag == qn("w:p") and not "".join(t.text or "" for t in el.iter(qn("w:t"))).strip():
            el.getparent().remove(el)
            if log: log.info(f"Page 1 summary is long ({n} characters): Section 1 follows the chart without a page break")
            return
        el = el.getnext()


def _add_price_implies(doc, m):
    """Page 1: a 'What the price implies' paragraph (reverse DCF in plain English) right after the Valuation paragraph."""
    import copy
    from docx.text.paragraph import Paragraph
    rev, dcf = m.get("reverse") or {}, m["dcf"]
    lead, verdict = F.price_implies(m["rec"].get("price"), rev.get("implied_g"), rev.get("implied_exit"),
                                    dcf["pgm"].get("g_or_mult"), dcf["exit"].get("g_or_mult"))
    if not lead or not doc.tables:
        return
    cell = doc.tables[0].rows[0].cells[0]
    para = next((p for p in cell.paragraphs if p.text.strip().startswith("Valuation.")), None)
    if para is None or len(para.runs) < 2:
        return
    el = copy.deepcopy(para._p)
    para._p.addnext(el)
    new = Paragraph(el, para._parent)
    new.runs[0].text = "What the price implies. "
    body = new.runs[1]
    body.text = lead + (" " + verdict if verdict else "")
    if body.italic:  # the Valuation paragraph was still a grey placeholder (no AI): use normal body text
        body.font.color.rgb = None
    body.italic = False
    for r in new.runs[2:]:
        r._r.getparent().remove(r._r)
    q = m.get("quality") or {}
    if q.get("grade"):
        el2 = copy.deepcopy(new._p)
        new._p.addnext(el2)
        p2 = Paragraph(el2, para._parent)
        p2.runs[0].text = "Valuation confidence. "
        issues = [c for c in q.get("checks", []) if c["status"] != "pass"]
        if not issues:
            txt = (f"High: all {q['total']} reasonableness checks passed, including a cross-check of the share count and "
                   "revenue against an independent data source.")
        else:
            txt = (f"{q['grade']}: {q['passed']} of {q['total']} reasonableness checks passed. "
                   + " ".join(f"{c['name']}: {c['detail']}." for c in issues[:2]))
        p2.runs[1].text = txt
