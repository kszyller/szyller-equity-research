"""Accuracy scorecard: runs the full analysis on a list of companies and compares each result with
the analyst consensus (price target and rating). Writes Szyller_Accuracy_Scorecard_<date>.xlsx in outputs/.

Usage:  python szyller_scorecard.py            (default list across sectors)
        python szyller_scorecard.py CAT ADSK KO (your own list)
Companies already run today are reused, so it can be stopped and restarted (useful with the free data plan's daily limit)."""
import datetime as dt
import json
import statistics
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

import szyller_config as cfg
import szyller_pipeline as PL

DEFAULT = ["CAT", "ADSK", "AAPL", "KO", "HD", "UNP", "JNJ", "MSFT", "NVDA", "ODFL", "DE", "COST"]
RATING_SCORE = {"strong_buy": 1, "buy": 2, "hold": 3, "underperform": 4, "sell": 5}


def run_one(t, settings):
    today = dt.date.today().isoformat()
    summ = cfg.OUTPUTS / f"{cfg.AUTHOR_PREFIX}_{t}_{today}" / f"{cfg.AUTHOR_PREFIX}_{t}_Run_Summary_{today}.json"
    if summ.exists():
        d = json.loads(summ.read_text(encoding="utf-8"))
        if d.get("status") == "done" and (d.get("summary") or {}).get("model_version") == PL.MODEL_VERSION:
            print(f"  {t}: reusing today's run")
            return d
    print(f"  {t}: running…", flush=True)
    try:
        return PL.run(t, settings=settings)
    except Exception as e:
        return {"status": "error", "ticker": t, "message": str(e)}


def main(tickers):
    settings = {"author": "Kacper Szyller", "purpose": "Accuracy scorecard"}
    rows = []
    for t in tickers:
        r = run_one(t.upper(), settings)
        s = r.get("summary") or {}
        flags = r.get("flags") or []
        cpt, pt, px = s.get("consensus_pt"), s.get("pt"), s.get("price")
        rows.append({
            "Ticker": t.upper(), "Status": r.get("status"), "Our rating": s.get("rating"), "Price": px, "Our 12m target": pt,
            "Consensus target": cpt, "Gap vs consensus": (pt / cpt - 1) if pt and cpt else None,
            "Our upside": (pt / px - 1) if pt and px else None, "Consensus upside": (cpt / px - 1) if cpt and px else None,
            "Consensus rating": (s.get("consensus_rating") or "").replace("_", " "), "Analysts": s.get("consensus_n"),
            "DCF perpetuity": s.get("dcf_pgm"), "DCF exit": s.get("dcf_exit"), "Comps": s.get("comps"),
            "WACC": s.get("wacc"), "Peers": s.get("n_peers"), "Checks": s.get("checks"),
            "Warnings": sum(f["severity"] == "WARN" for f in flags), "Note": r.get("message") or ""})
    ok = [x for x in rows if x["Gap vs consensus"] is not None]
    gaps = [abs(x["Gap vs consensus"]) for x in ok]
    same_dir = [x for x in ok if x["Our upside"] is not None and x["Consensus upside"] is not None
                and (x["Our upside"] >= 0) == (x["Consensus upside"] >= 0)]
    summary = [("Companies run", len(rows)), ("Completed with a consensus to compare", len(ok)),
               ("Median absolute gap vs consensus target", statistics.median(gaps) if gaps else None),
               ("Within 15% of consensus target", f"{sum(g <= 0.15 for g in gaps)} of {len(gaps)}"),
               ("Same direction as consensus (upside vs downside)", f"{len(same_dir)} of {len(ok)}"),
               ("Model checks with ERROR", sum(1 for x in rows if x["Checks"] == "ERROR"))]
    wb = Workbook()
    ws = wb.active
    ws.title = "Scorecard"
    ws["B2"] = "Szyller Equity Research: accuracy scorecard vs analyst consensus"
    ws["B2"].font = Font(name="Calibri", bold=True, size=14, color="1B2A47")
    ws["B3"] = f"Run {dt.date.today():%B %d, %Y}. Consensus = Financial Modeling Prep / Yahoo Finance analyst targets and ratings. " \
               "Consensus is a reference point, not the truth: the goal is consistent, explainable gaps."
    ws["B3"].font = Font(name="Calibri", italic=True, color="595959")
    r0 = 5
    for i, (k, v) in enumerate(summary):
        ws.cell(r0 + i, 2, k).font = Font(name="Calibri", bold=True)
        c = ws.cell(r0 + i, 4, v)
        c.font = Font(name="Calibri")
        if isinstance(v, float):
            c.number_format = "0.0%"
    hdr = list(rows[0].keys()) if rows else []
    top = r0 + len(summary) + 2
    for j, h in enumerate(hdr):
        c = ws.cell(top, 2 + j, h)
        c.font = Font(name="Calibri", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B2A47")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    fmts = {"Price": "$#,##0.00", "Our 12m target": "$#,##0.00", "Consensus target": "$#,##0.00", "DCF perpetuity": "$#,##0",
            "DCF exit": "$#,##0", "Comps": "$#,##0", "Gap vs consensus": "+0.0%;-0.0%", "Our upside": "+0.0%;-0.0%",
            "Consensus upside": "+0.0%;-0.0%", "WACC": "0.00%"}
    for i, x in enumerate(rows):
        for j, h in enumerate(hdr):
            c = ws.cell(top + 1 + i, 2 + j, x[h])
            c.font = Font(name="Calibri")
            if h in fmts:
                c.number_format = fmts[h]
            if h == "Gap vs consensus" and isinstance(x[h], float):
                c.fill = PatternFill("solid", fgColor="E2EFDA" if abs(x[h]) <= 0.15 else "FFF2CC" if abs(x[h]) <= 0.30 else "FCE4E4")
    for j in range(len(hdr)):
        ws.column_dimensions[ws.cell(top, 2 + j).column_letter].width = 15
    ws.column_dimensions["B"].width = 26
    ws.row_dimensions[top].height = 32
    out = cfg.OUTPUTS / f"{cfg.AUTHOR_PREFIX}_Accuracy_Scorecard_{dt.date.today().isoformat()}.xlsx"
    cfg.OUTPUTS.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"\nScorecard saved: {out}")
    for k, v in summary:
        print(f"  {k}: {v:.1%}" if isinstance(v, float) else f"  {k}: {v}")
    return out


if __name__ == "__main__":
    main(sys.argv[1:] or DEFAULT)
