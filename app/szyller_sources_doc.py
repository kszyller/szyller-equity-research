"""Fill the sources & methodology document from the model and the run's source registry."""
from docx import Document
import szyller_fmt as F
from szyller_docx_util import replace_runs, set_cell, fill_table, resize_rows


def fill_sources_doc(template, out_path, m, run, narrative=None, log=None):
    doc = Document(template)
    c, rec, w, dcf, sc = m["company"], m["rec"], m["wacc"], m["dcf"], m["scenarios"]
    date_s = F.date(c["valuation_date"])
    replace_runs(doc, {
        "[Company Name] ([EXCHANGE]: [TICKER])": f"{c['name']} ({c['exchange']}: {c['ticker']})",
        "[Company Name] ([TICKER])": f"{c['name']} ({c['ticker']})",
        "[Month DD, YYYY]": date_s,
        "[Purpose, e.g. personal research]": c.get("purpose") or "Personal research",
    })
    T = doc.tables
    srcs = {s["id"]: s for s in run.get("sources", [])}
    n_src = len(run.get("sources", []))
    warn = [x["check"] for x in m["checks"]["items"] if str(x["result"]).startswith(("WARN", "ERROR"))]
    pt = m["pt_build"]
    fill_table(T[0], [[None, f"{rec['rating']} / {F.usd(rec['pt'])}"],
                      [f"Current price (as of {date_s}) / expected total return", f"{F.usd(rec['price'])} / {F.pct(rec['total_return'])}"],
                      [None, rec["method_text"] or "–"],
                      [None, " / ".join(F.pct(r["weight"], 0) for r in pt)],
                      [None, str(n_src)],
                      [None, m["checks"]["status"] + (f": {'; '.join(warn)}" if warn else "")]], 1, 0)

    def src_row(i, cols):
        s = srcs.get(i)
        return [f"[{i}]"] + [(s.get(k) or "–") if s else "–" for k in cols]
    # 1.1 filings
    fill_table(T[1], [src_row(1, ["document", "period", "used_for", "link", "accessed"]),
                      src_row(2, ["document", "period", "used_for", "link", "accessed"])], 1, 0)
    # remaining rows (earnings call, presentation, proxy) are filled by the research step; keep them if narrative provides them
    for i, r in enumerate([3, 4, 5]):
        s = srcs.get(r)
        if s:
            fill_table(T[1], [src_row(r, ["document", "period", "used_for", "link", "accessed"])], 3 + i, 0)
    # 1.2 market and macro
    rows = []
    ids = [6, 7, 8, 9, 10] + [i for i in (13, 14) if i in srcs]
    if len(ids) > 5:
        resize_rows(T[2], len(ids))
    for i in ids:
        s = srcs.get(i)
        rows.append([f"[{i}]", (s or {}).get("document", "–"), (s or {}).get("value", "–"), (s or {}).get("provider", "–"),
                     (s or {}).get("accessed", "–"), (s or {}).get("link", "–")])
    fill_table(T[2], rows, 1, 0)
    # 1.4 peers
    peers = m["peers"]
    if peers:
        resize_rows(T[4], len(peers))
        why = (narrative or {}).get("peer_reasons", {})
        fill_table(T[4], [[p["name"], p["ticker"], why.get(p["ticker"], "[Reason from research step]"), "[6]"] for p in peers], 1, 0)
    # 2 assumption log
    k = ("Bear", "Base", "Bull")
    fill_table(T[5], [["Revenue growth (5-yr CAGR)"] + [F.pct(sc[x]["rev_cagr"]) for x in k] + [None],
                      ["EBITDA margin (FY5)"] + [F.pct(sc[x]["ebitda_margin_fy5"]) for x in k] + [None],
                      ["SG&A and R&D % of revenue", "see model", "see model", "see model", None],
                      [None] + [F.pct(sc[x]["g"]) for x in k] + [None],
                      [None] + [F.mult(sc[x]["multiple"]) for x in k] + [None],
                      [None, "All cases", f"Tax {F.pct(m['assumptions']['tax'])}, CapEx {F.pct(m['assumptions']['capex_pct'])} of revenue", "", None],
                      [f"WACC (cost of equity {F.pct(w['ke'])}, after-tax cost of debt {F.pct(w['kd_after'])})", "All cases", F.pct(w["wacc"]), "", "[8], [9], [7], [1]"],
                      [None, "All cases", " / ".join(F.pct(r["weight"], 0) for r in pt), "", rec["method_text"] or None]], 1, 0)
    basis = (narrative or {}).get("assumption_basis")
    if basis:
        fill_table(T[5], [[None, None, None, None, b] for b in basis], 1, 0)
    # 3.3 verification
    items = {x["check"]: x["result"] for x in m["checks"]["items"]}
    errs = [x for x in m["checks"]["items"] if x["result"] == "ERROR"]
    fill_table(T[7], [[None, m["checks"]["status"]],
                      [None, items.get("Model EBIT ties to reported EBIT (all actual years)", "–")],
                      [None, "[Reviewer step]"],
                      [None, "[Author spot check]"],
                      [None, "; ".join(warn) if warn else "None"]], 1, 0)
    # RADAR dates
    for row in T[8].rows[1:]:
        if row.cells[3].text.strip() in ("[Latest]", "[Daily]", "[Date]"):
            set_cell(row.cells[3], date_s)
    ai = (run or {}).get("ai")
    if ai:
        from docx.shared import Pt
        h = doc.add_paragraph()
        r = h.add_run("AI research step (Claude, by Anthropic)")
        r.bold = True; r.font.size = Pt(12)
        lines = [f"Model: {ai.get('model')}. Claude wrote the narrative sections of the report and the text on the pitch-deck slides. "
                 "It was given only this run's model numbers and excerpts of the company's SEC filings, and it could not change any "
                 "valuation figure, weight, rating or price target.",
                 "Sources it could cite: " + "; ".join(f"[{k}] {v}" for k, v in (ai.get("sources") or {}).items()) + ".",
                 ("Number audit: every figure in the written sections was matched to the model or the filings at the precision written."
                  if not ai.get("untraced") else
                  "Number audit: these figures could not be traced to the model or the filings and should be checked before the "
                  "report is shared: " + ", ".join(ai["untraced"]) + ".")]
        fc = ai.get("fact_check")
        if fc:
            bad = (fc.get("partly") or []) + (fc.get("unsupported") or [])
            lines.append(f"Independent fact check: a second model from a different company ({fc.get('model')}) compared every sentence that "
                         f"cites the 10-K or earnings release with the filing text. {fc.get('supported')} of {fc.get('checked')} were confirmed"
                         + (" after one correction round by the writer" if fc.get("revised") else "") + "." +
                         ("" if not bad else " Not fully confirmed: " + " | ".join(f"\"{b['text'][:160]}\" ({b['verdict']}: {b['note']})" for b in bad[:10])))
        pr = ai.get("peers")
        if pr:
            lines.append("Peer review: Claude kept " + "; ".join(f"{k['ticker']} ({k['reason']})" for k in pr.get("kept", [])) +
                         (". Dropped " + "; ".join(f"{d['ticker']} ({d['reason']})" for d in pr.get("dropped", [])) if pr.get("dropped") else "") + ".")
        u = ai.get("usage") or {}
        if u.get("calls"):
            lines.append(f"Usage: {u['calls']} calls, {u.get('input_tokens', 0):,} input and {u.get('output_tokens', 0):,} output tokens.")
        for t in lines:
            doc.add_paragraph(t)
    doc.save(out_path)
    if log: log.info(f"Sources document saved: {out_path}")
    return out_path
