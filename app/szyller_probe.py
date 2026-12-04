"""Diagnostics (research): what SEC data exists for edge-case companies. Records replies for offline replay."""
import os, sys, collections, json
os.environ.setdefault("SZYLLER_RECORD", "../cache/rec")
import szyller_config as cfg, szyller_sec as S, logging
logging.basicConfig(level=logging.INFO)
log = logging.getLogger("probe")
sec = S.SecClient(cfg.load_keys().get("SEC_USER_AGENT", ""), log)
for q in sys.argv[1:]:
    try:
        cik, t, title = sec.lookup(q)
        print("\n==", q, cik, t, title)
        fj = sec.company_facts(cik)
        sub = sec.submissions(cik)
        rec = sub["filings"]["recent"]
        print("forms:", collections.Counter(rec["form"]).most_common(12))
        F = S.Facts(fj, cik)
        print("annual ends:", F.annual_period_ends())
        forms = collections.Counter()
        for tax, cs in fj.get("facts", {}).items():
            for c, v in cs.items():
                for u, rows in v.get("units", {}).items():
                    for x in rows:
                        forms[x.get("form")] += 1
        print("fact forms:", forms.most_common(10))
        for c in ("Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax", "NetIncomeLoss"):
            rows = F.rows(c)
            print(c, [(x.get("form"), x.get("fp"), x.get("start"), x.get("end"), round(x["val"] / 1e6)) for x in rows][-12:])
        if not F.annual_period_ends():
            print("predecessor:", sec.predecessor(cik, sub))
    except Exception as e:
        import traceback; traceback.print_exc()
