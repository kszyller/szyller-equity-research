"""Fill the stock pitch deck template with model numbers, native charts and tables."""
import copy
import datetime as dt
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.util import Inches, Pt
import szyller_fmt as F
from pptx.dml.color import RGBColor


def _shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:  # group
            yield from _shapes(sh.shapes)


def _text_frames(slide):
    for sh in _shapes(slide.shapes):
        if sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def replace_runs(prs, mapping, startswith=None):
    startswith = startswith or {}
    for slide in prs.slides:
        for tf in _text_frames(slide):
            for p in tf.paragraphs:
                for r in p.runs:
                    for k, v in startswith.items():
                        if r.text.startswith(k):
                            r.text = v
                    for k, v in mapping.items():
                        if k in r.text:
                            r.text = r.text.replace(k, str(v))


def set_text(shape, text):
    tf = shape.text_frame
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = str(text)
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run().text = str(text)
    for extra in tf.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def named(slide, name):
    return [sh for sh in _shapes(slide.shapes) if sh.name == name]


def set_cell(cell, text):
    tf = cell.text_frame
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = str(text)
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run().text = str(text)


def resize_table_rows(table, n_rows_total, template_idx=1):
    tbl = table._tbl
    trs = tbl.tr_lst
    while len(tbl.tr_lst) > n_rows_total:
        tbl.remove(tbl.tr_lst[template_idx])
    while len(tbl.tr_lst) < n_rows_total:
        tbl.tr_lst[template_idx].addnext(copy.deepcopy(tbl.tr_lst[template_idx]))


def chart_data(categories, series):
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, [v if isinstance(v, (int, float)) else None for v in vals])
    return cd


def placeholder_box(slide, shape, text):
    """Swap a chart that has no real data for a gray box saying what will go there."""
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    x, y, w, h = shape.left, shape.top, shape.width, shape.height
    shape._element.getparent().remove(shape._element)
    box = slide.shapes.add_shape(1, x, y, w, h)
    box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF2, 0xF2, 0xF2)
    box.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF); box.line.dash_style = 4
    tf = box.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.size = Pt(12); r.font.italic = True; r.font.color.rgb = RGBColor(0x5B, 0x6B, 0x82)
    box.name = "Pending chart"


def fill_deck(template, out_path, m, run, charts, narrative=None, log=None):
    prs = Presentation(template)
    counters = {"Thesis driver chart": 0, "Peer bar chart": 0}
    c, rec, mk, w, dcf, IS = m["company"], m["rec"], m["market"], m["wacc"], m["dcf"], m["is"]
    rating_t = rec["rating"].title()
    date_s = F.date(c["valuation_date"])
    prov = run.get("provider") or "Financial Modeling Prep"
    mapping = {
        "[Company Name] ([EXCHANGE]: [TICKER])": f"{c['name']} ({c['exchange']}: {c['ticker']})",
        "[EXCHANGE: TICKER]": f"{c['exchange']}: {c['ticker']}",
        "[Buy / Hold / Sell]": rating_t, "[Month DD, YYYY]": date_s, "'[Buy]'": f"'{rating_t}'", "[Buy]": rating_t,
        "Current Price: $[XX.XX]": f"Current Price: {F.usd(rec['price'])}",
        "Price Target: $[XX.XX]": f"Price Target: {F.usd(rec['pt'])}",
        "Expected Total Return: [XX.X]%": f"Expected Total Return: {F.pct(rec['total_return'])}",
        "[purpose, e.g. for personal research]": f"for {c['purpose'].lower()}" if c.get("purpose") else "for personal research",
        "Data as of [date].": f"Data as of {date_s}.",
        "[Data provider] market data as of [date]": f"{prov} market data as of {date_s}",
        "[Data provider] as of [date]": f"{prov} as of {date_s}",
        "[Data provider]": prov,
        "[Company]": c["name"], "[TICKER]": c["ticker"],
        "[does / does not]": run.get("position_text") or "does not",
        "5-year unlevered FCF forecast; terminal value via the Gordon Growth formula; discounted at WACC (CAPM cost of equity).":
            "5-year forecast plus a 5-year fade to terminal growth; terminal FCF = NOPAT × (1 – g / RONIC); discounted at WACC (CAPM, bottom-up beta).",
        "Peer median NTM EV/EBITDA, P/E and EV/Revenue applied to company estimates.":
            "Peer multiples, adjusted for growth and margin differences, applied to NTM estimates; blended with the company's own history when stable.",
        "Claude gathered filings, transcripts and presentations and proposed assumptions; formulas were calculated in Excel.":
            ("Claude (Anthropic) chose peers and wrote the text from the 10-K and earnings release; it cannot change any number. "
             "Every figure is checked against the model and filings." if run.get("ai") else
             "All numbers come from SEC filings and market data and are calculated in Excel; written sections are added by the AI step."),
        "Revenue & EBITDA ($mm, illustrative)": "Revenue & EBITDA ($mm)", "Revenue &amp; EBITDA ($mm, illustrative)": "Revenue & EBITDA ($mm)",
        "(start = 100, illustrative)": "(start = 100)", "Unlevered Free Cash Flow ($mm, illustrative)": "Unlevered Free Cash Flow ($mm)",
    }
    pt_text = (f"Weighted fair value of {F.usd(rec['fair_value_today'])} today implies a 12-month price target of {F.usd(rec['pt'])} "
               f"vs. {F.usd(rec['price'])} current price ({F.pct(rec['total_return'])} expected total return)")
    startswith = {
        "[One sentence: blended implied price": pt_text,
        "[One sentence: DCF implies": (f"DCF implies {F.usd(dcf['pgm']['price'])} (perpetuity growth, g = {F.pct(dcf['pgm']['g_or_mult'])}) and "
                                       f"{F.usd(dcf['exit']['price'])} (exit multiple, {F.mult(dcf['exit']['g_or_mult'])}) at a {F.pct(w['wacc'])} WACC"),
        "[One sentence: peers trade": (f"Peers trade at a median {F.mult(m['peer_stats']['median']['ev_ebitda_ltm' if m['comps_basis'] == 'LTM' else 'ev_ebitda_ntm'])} {m['comps_basis']} EV/EBITDA; "
                                       f"weighted comps imply {F.usd(m['comps_price'])} per share") if m["peers"] else "Peer set to be selected in the research step",
        "[One sentence: risk / reward": (f"Bear / base / bull 12-month targets of {F.usd(m['scenarios']['Bear']['pt'])} / {F.usd(m['scenarios']['Base']['pt'])} / "
                                         f"{F.usd(m['scenarios']['Bull']['pt'])} vs. {F.usd(rec['price'])} today"),
    }
    startswith.update((narrative or {}).get("deck_startswith", {}))
    replace_runs(prs, mapping, startswith)
    slides = list(prs.slides)
    sc = m["scenarios"]
    _fill_price_implies(slides, m)
    for slide in slides:
        for sh in named(slide, "Scenario upside chart"):
            sh.chart.replace_data(chart_data(["Bear", "Base", "Bull"], [("Total return", [sc[k]["total_return"] for k in ("Bear", "Base", "Bull")])]))
        for sh in named(slide, "Stat value: mcap"): set_text(sh, F.bn(mk["market_cap"]))
        for sh in named(slide, "Stat label: mcap"): set_text(sh, "Market capitalization")
        for sh in named(slide, "Stat value: ltm_rev"): set_text(sh, F.bn(IS["revenue"][4]))
        for sh in named(slide, "Stat label: ltm_rev"): set_text(sh, f"Revenue, {m['years'][4]}")
        for sh in named(slide, "Stat value: ltm_margin"): set_text(sh, F.pct(IS["ebitda_margin"][4]))
        for sh in named(slide, "Stat label: ltm_margin"): set_text(sh, f"EBITDA margin, {m['years'][4]}")
        for sh in named(slide, "Revenue EBITDA chart"):
            sh.chart.replace_data(chart_data(m["years"][:5], [("Revenue", IS["revenue"][:5]), ("EBITDA", IS["ebitda"][:5])]))
        for sh in named(slide, "Stock price chart"):
            ph, bh = run.get("price_history") or [], run.get("bench_history") or []
            if not ph:
                placeholder_box(slide, sh, "One-year price history unavailable on the current data plan")
            if ph:
                step = max(1, len(ph) // 12)
                pts = ph[::step][-13:] if len(ph) > 13 else ph
                p0 = pts[0][1]
                cats = [d.strftime("%b %y") if hasattr(d, "strftime") else str(d)[:7] for d, _ in pts]
                series = [(c["ticker"], [v / p0 * 100 for _, v in pts])]
                if bh:
                    bmap = dict(bh); b0 = None; bvals = []
                    for d, _ in pts:
                        v = bmap.get(d)
                        if v is not None and b0 is None: b0 = v
                        bvals.append(v / b0 * 100 if (v is not None and b0) else None)
                    series.append(("S&P 500 (SPY)", bvals))
                sh.chart.replace_data(chart_data(cats, series))
                vals = [v for _, vs in series for v in vs if v is not None]
                if vals:  # fit the axis to the data (a fixed 80-120 range cut off big moves)
                    import math
                    ax = sh.chart.value_axis
                    ax.minimum_scale = math.floor((min(vals) - 3) / 10) * 10
                    ax.maximum_scale = math.ceil((max(vals) + 3) / 10) * 10
        for sh in named(slide, "Market data table"):
            vals = [F.usd(mk["price"]), f"{F.usd(mk['low52'], 0)} – {F.usd(mk['high52'], 0)}", F.bn(mk["market_cap"]), F.bn(mk["ev"]),
                    f"{F.money(mk['fdso'], 1)}mm", f"{F.num(mk['adv'], 1)}mm", F.num(mk["beta_used"]), F.pct(mk["div_yield"])]
            for i, v in enumerate(vals):
                set_cell(sh.table.cell(i, 1), v)
        for sh in named(slide, "DCF assumptions table"):
            sc_base = sc.get(c["scenario"].split()[0].title(), sc["Base"]) if c.get("scenario") else sc["Base"]
            vals = [F.pct(sc_base["rev_cagr"]), F.pct(sc_base["ebitda_margin_fy5"]), F.pct(m["assumptions"]["tax"]), F.pct(m["assumptions"]["capex_pct"]),
                    F.pct(w["wacc"]), F.pct(dcf["pgm"]["g_or_mult"]), F.mult(dcf["exit"]["g_or_mult"])]
            set_cell(sh.table.cell(2, 0), "FY5 EBITDA margin")
            for i, v in enumerate(vals):
                set_cell(sh.table.cell(i + 1, 1), v)
        for sh in named(slide, "UFCF chart"):
            sh.chart.replace_data(chart_data(m["years"][5:], [("UFCF", dcf["ufcf"])]))
        for sh in named(slide, "DCF value perpetuity"): set_text(sh, F.usd(dcf["pgm"]["price"]))
        for sh in named(slide, "DCF value exit"): set_text(sh, F.usd(dcf["exit"]["price"]))
        for key, nm, cf in (("pgm", "Sensitivity: Perpetuity Growth Method", lambda x: F.pct(x, 2)), ("exit", "Sensitivity: Exit Multiple Method", F.mult)):
            for sh in [s for s in named(slide, nm) if s.has_table]:
                sg = m["sens"][key]; t = sh.table
                for j in range(5):
                    set_cell(t.cell(0, j + 1), cf(sg["cols"][j]))
                    set_cell(t.cell(j + 1, 0), F.pct(sg["rows"][j]))
                    for k in range(5):
                        x = sg["grid"][j][k]
                        set_cell(t.cell(j + 1, k + 1), F.usd(x, 0) if isinstance(x, (int, float)) else str(x))
        for sh in named(slide, "Comps table"):
            peers = m["peers"]; t = sh.table
            ltm = m["comps_basis"] == "LTM"; tag = "LTM" if ltm else "NTM"
            k_rev, k_ebitda, k_pe = ("ev_rev_ltm", "ev_ebitda_ltm", "pe_ltm") if ltm else ("ev_rev_ntm", "ev_ebitda_ntm", "pe_ntm")
            for j, h in enumerate([f"EV / Rev. ({tag})", f"EV / EBITDA ({tag})", f"P / E ({tag})", "Rev. Growth" if not ltm else "Beta", "EBITDA Margin"]):
                set_cell(t.cell(0, 4 + j), h)
            resize_table_rows(t, 1 + max(len(peers), 1) + 3)
            g_or_b = (lambda x: F.num(x.get("beta"))) if ltm else (lambda x: F.pct(x["growth"]))
            rows = [[p["name"], p["ticker"], F.num(p["market_cap"] / 1000, 1), F.num(p["ev"] / 1000, 1), F.mult(p[k_rev]),
                     F.mult(p[k_ebitda]), F.mult(p[k_pe]), g_or_b(p), F.pct(p["margin"])] for p in peers] or [["Peers pending"] + [""] * 8]
            st, tm = m["peer_stats"], m["target_multiples"]
            for lab, s_ in (("Mean", st["mean"]), ("Median", st["median"])):
                rows.append([lab, "", "", "", F.mult(s_[k_rev]), F.mult(s_[k_ebitda]), F.mult(s_[k_pe]), "–" if ltm else F.pct(s_["growth"]), F.pct(s_["margin"])])
            rows.append([c["name"], c["ticker"], F.num(mk["market_cap"] / 1000, 1), F.num(mk["ev"] / 1000, 1), F.mult(tm[k_rev]),
                         F.mult(tm[k_ebitda]), F.mult(tm[k_pe]), F.num(mk["beta_used"]) if ltm else F.pct(tm["growth"]), F.pct(tm["margin"])])
            for i, r in enumerate(rows):
                for j, v in enumerate(r):
                    set_cell(t.cell(i + 1, j), v)
            if len(t.rows) > 10:  # keep the table above the implied-price boxes
                for row in t.rows:
                    row.height = Inches(3.55 / len(t.rows))
                    for cell in row.cells:
                        cell.margin_top = cell.margin_bottom = Inches(0.01)
                        for p in cell.text_frame.paragraphs:
                            for r_ in p.runs:
                                r_.font.size = Pt(9)
        ci = {x["multiple"]: x for x in m["comps_implied"]}
        tag = "LTM" if m["comps_basis"] == "LTM" else "NTM"
        for key, mult_name in (("comps_ev_ebitda", f"EV / {tag} EBITDA"), ("comps_pe", f"P / {tag} EPS"), ("comps_ev_rev", f"EV / {tag} revenue")):
            for sh in named(slide, f"Stat value: {key}"):
                set_text(sh, F.usd(ci.get(mult_name, {}).get("price_median")))
            for sh in named(slide, f"Stat label: {key}"):
                set_text(sh, f"Implied price at median {mult_name}")
        for ci_, case in enumerate(("Bear", "Base", "Bull")):
            s_ = sc[case]
            for sh in named(slide, f"Case {ci_} row 0"): set_text(sh, f"Revenue CAGR: {F.pct(s_['rev_cagr'])}")
            for sh in named(slide, f"Case {ci_} row 1"): set_text(sh, f"FY5 EBITDA margin: {F.pct(s_['ebitda_margin_fy5'])}")
            for sh in named(slide, f"Case {ci_} row 2"): set_text(sh, f"Exit multiple: {F.mult(s_['multiple'])}  |  12-mo target: {F.usd(s_['pt'], 0)}")
        ff = named(slide, "FF item")
        if ff and charts.get("football_wide"):
            for sh in ff:
                sh._element.getparent().remove(sh._element)
            slide.shapes.add_picture(str(charts["football_wide"]), Inches(0.5), Inches(1.62), width=Inches(12.33), height=Inches(5.0))
        for sh in named(slide, "Sources list"):
            srcs = run.get("sources", [])
            if srcs:
                tf = sh.text_frame
                first = tf.paragraphs[0]
                for p in tf.paragraphs[1:]:
                    p._p.getparent().remove(p._p)
                for i, s_ in enumerate(srcs[:9]):
                    p = first if i == 0 else tf.add_paragraph()
                    if i > 0:
                        p._p.getparent().remove(p._p); first._p.getparent().append(copy.deepcopy(first._p)); p = tf.paragraphs[-1]
                    if p.runs:
                        p.runs[0].text = s_["title"] + (f", {s_['link']}" if s_.get("link") else "")
                        for r in p.runs[1:]: r._r.getparent().remove(r._r)
                    else:
                        p.add_run().text = s_["title"]
        for sh in named(slide, "Ticker mark text"):
            set_text(sh, c["ticker"])
        filled = dict((narrative or {}).get("charts", {}))
        try:
            filled.update(_auto_charts(slide, m, narrative or {}, counters))
        except Exception as e:
            if log: log.warning(f"Chart fill: {e}")
        for nm, label in (("Market size chart", "Industry size chart: pending research step"),
                          ("Thesis driver chart", "Thesis evidence chart: pending research step"),
                          ("Peer bar chart", "Peer comparison chart: pending research step")):
            for sh in named(slide, nm):
                if nm not in filled:
                    placeholder_box(slide, sh, label)
    if narrative and narrative.get("_deck_fn"):
        from szyller_narrative import deck_placeholders, apply_deck_items
        items, where = deck_placeholders(prs)
        if items:
            try:
                repl = narrative["_deck_fn"](items)
                n = apply_deck_items(where, repl)
                if log: log.info(f"AI filled {n} of {len(items)} slide placeholders")
            except Exception as e:
                if log: log.warning(f"AI slide text failed: {e}")
    prs.save(out_path)
    if log: log.info(f"Deck saved: {out_path}")
    return out_path


DRIVER = {"revenue": ("Revenue ($mm)", 1), "ebitda": ("EBITDA ($mm)", 1), "growth": ("Revenue growth (%)", 100),
          "ebitda_margin": ("EBITDA margin (%)", 100), "gross_margin": ("Gross margin (%)", 100), "eps": ("Diluted EPS ($)", 1)}
PEER = {"ev_ebitda_ntm": ("NTM EV / EBITDA (x)", 1), "pe_ntm": ("NTM P / E (x)", 1), "ev_rev_ntm": ("NTM EV / revenue (x)", 1),
        "growth": ("Revenue growth (%)", 100), "margin": ("EBITDA margin (%)", 100), "ev_ebitda_ltm": ("LTM EV / EBITDA (x)", 1),
        "pe_ltm": ("LTM P / E (x)", 1)}
DEFAULT_DRIVER = ["revenue", "ebitda_margin", "growth"]
DEFAULT_PEER = ["ev_ebitda_ntm", "growth", "margin"]


def _title(slide, text):
    """Set the small chart title on the slide (the line ending in '(illustrative)')."""
    for sh in _shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and "(illustrative)" in sh.text_frame.text:
            set_text(sh, text)
            return


def _num(v, k):
    return round(v * k, 2) if isinstance(v, (int, float)) else None


def _auto_charts(slide, m, narrative, counters):
    """Fill the thesis, peer and industry charts from the model's own numbers; returns {chart name: True} for filled ones."""
    done = {}
    th = narrative.get("theses") or []
    for sh in named(slide, "Thesis driver chart"):
        i = counters["Thesis driver chart"]; counters["Thesis driver chart"] += 1
        key = (th[i].get("driver_chart") if i < len(th) else None) or DEFAULT_DRIVER[i % 3]
        label, k = DRIVER.get(key, DRIVER["revenue"])
        vals = (m["is"].get(key) or m["is"]["revenue"])
        pairs = [(y, _num(v, k)) for y, v in zip(m["years"], vals) if isinstance(v, (int, float))]
        if len(pairs) >= 3 and sh.has_chart:
            sh.chart.replace_data(chart_data([p[0] for p in pairs], [(label, [p[1] for p in pairs])]))
            _title(slide, f"{label}: reported (A) and model forecast (E)")
            done["Thesis driver chart"] = True
    for sh in named(slide, "Peer bar chart"):
        i = counters["Peer bar chart"]; counters["Peer bar chart"] += 1
        key = (th[i].get("peer_chart") if i < len(th) else None) or DEFAULT_PEER[i % 3]
        label, k = PEER.get(key, PEER["ev_ebitda_ntm"])
        rows = [(p.get("ticker"), _num(p.get(key), k)) for p in m.get("peers") or []]
        rows = [r for r in rows if r[1] is not None]
        own = _num((m.get("target_multiples") or {}).get(key), k)
        if own is not None:
            rows = [(m["company"]["ticker"], own)] + rows
        if len(rows) >= 3 and sh.has_chart:
            sh.chart.replace_data(chart_data([r[0] for r in rows], [(label, [r[1] for r in rows])]))
            _title(slide, f"{label}: {m['company']['ticker']} vs. peers")
            done["Peer bar chart"] = True
    for sh in named(slide, "Market size chart"):
        segs = []
        for s_ in narrative.get("segments") or []:
            import re as _re
            mt = _re.search(r"(\d+(?:\.\d+)?)\s*%", s_.get("pct_revenue") or "")
            if mt:
                segs.append((s_["name"][:22], float(mt.group(1))))
        if len(segs) >= 2 and sh.has_chart:
            sh.chart.replace_data(chart_data([x[0] for x in segs], [("% of revenue", [x[1] for x in segs])]))
            _title_any(slide, "Industry Market Size", "Revenue mix by segment (% of last fiscal year, 10-K)")
            done["Market size chart"] = True
        elif sh.has_chart:
            pairs = [(y, v) for y, v in zip(m["years"], m["is"]["revenue"]) if isinstance(v, (int, float))]
            sh.chart.replace_data(chart_data([p[0] for p in pairs], [("Revenue ($mm)", [p[1] for p in pairs])]))
            _title_any(slide, "Industry Market Size", "Company revenue ($mm): reported and forecast")
            done["Market size chart"] = True
    return done


def _title_any(slide, starts, text):
    for sh in _shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip().startswith(starts):
            set_text(sh, text)
            return


def _fill_price_implies(slides, m):
    """'What the Price Implies' slide: reverse DCF in three numbers and the automatic confidence grade with its checks."""
    slide = next((sl for sl in slides if named(sl, "Confidence grade")), None)
    if slide is None:
        return
    rev, dcf, rec = m.get("reverse") or {}, m["dcf"], m["rec"]
    ix, ig = rev.get("implied_exit"), rev.get("implied_g")
    bx = dcf["exit"].get("g_or_mult")
    ok = lambda v: isinstance(v, (int, float))
    for sh in named(slide, "Implied value: implied_exit"): set_text(sh, f"{ix:.1f}x" if ok(ix) and ix > 0 else "n/m")
    for sh in named(slide, "Implied label: implied_exit"):
        set_text(sh, "EBITDA multiple the market must pay in year 5 for today's price to earn our cost of capital"
                 + (f" (our base case: {bx:.1f}x)" if ok(bx) else ""))
    for sh in named(slide, "Implied value: implied_g"): set_text(sh, f"{ig:.1%}" if ok(ig) and -0.05 < ig < 0.25 else "n/m")
    for sh in named(slide, "Implied value: price_vs_pt"): set_text(sh, F.usd(rec.get("price")))
    for sh in named(slide, "Implied label: price_vs_pt"):
        tr = rec.get("total_return")
        set_text(sh, f"Share price today; our 12-month target is {F.usd(rec.get('pt'))}"
                 + (f", a {tr:+.1%} expected total return" if ok(tr) else ""))
    lead, verdict = F.price_implies(rec.get("price"), ig, ix, dcf["pgm"].get("g_or_mult"), bx)
    sub = verdict or (lead or "")
    for sh in _shapes(slide.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip() == "PRICE_IMPLIES_SUBTITLE":
            set_text(sh, sub)
    q = m.get("quality") or {}
    grade = q.get("grade")
    colors = {"High": RGBColor(0x1E, 0x6B, 0x45), "Medium": RGBColor(0x8C, 0x6E, 0x33), "Low": RGBColor(0xA2, 0x3B, 0x2A)}
    for sh in named(slide, "Confidence grade"):
        set_text(sh, f"{grade.upper()} CONFIDENCE" if grade else "CONFIDENCE NOT GRADED")
        if grade and sh.text_frame.paragraphs[0].runs:
            r0 = sh.text_frame.paragraphs[0].runs[0]
            r = sh.text_frame.paragraphs[0].add_run()
            r.text = f"   {q.get('passed')} of {q.get('total')} checks passed"
            r.font.bold = False; r.font.size = Pt(13); r.font.name = r0.font.name
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for sh in named(slide, "Confidence grade box"):
        if grade in colors:
            sh.fill.solid(); sh.fill.fore_color.rgb = colors[grade]
    for sh in named(slide, "Confidence checks"):
        checks = sorted(q.get("checks") or [], key=lambda c: {"fail": 0, "warn": 1, "pass": 2}[c["status"]])
        tf = sh.text_frame
        base = tf.paragraphs[0]
        size = base.runs[0].font.size if base.runs else None
        for p in list(tf.paragraphs)[1:]:
            p._p.getparent().remove(p._p)
        lines = checks[:9] or [{"status": "pass", "name": "Checks", "detail": "not available for this run"}]
        for i, c in enumerate(lines):
            p = base if i == 0 else tf.add_paragraph()
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            mark = {"pass": "✓", "warn": "!", "fail": "✗"}[c["status"]]
            r1 = p.add_run(); r1.text = f"{mark}  {c['name']}: "; r1.font.bold = True
            r1.font.color.rgb = colors["High"] if c["status"] == "pass" else (colors["Medium"] if c["status"] == "warn" else colors["Low"])
            detail = c["detail"].split(";")[0]
            r2 = p.add_run(); r2.text = detail
            p.space_after = Pt(5)
            for r in (r1, r2):
                r.font.size = Pt(12.5)
                r.font.name = "Garamond"
