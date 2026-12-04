"""Quick check of the AI research step: is the Claude key accepted, and can the 10-K reader find the right sections?
Never prints the key. Usage: python szyller_ai_check.py [TICKER]"""
import logging
import sys

import szyller_config as cfg
import szyller_filings as FL
import szyller_sec as S

logging.basicConfig(level=logging.WARNING)
log = logging.getLogger("check")
t = (sys.argv[1] if len(sys.argv) > 1 else "CAT").upper()
keys = cfg.load_keys()
via = "Anthropic key" if keys.get("ANTHROPIC_API_KEY") else ("Portkey key" if keys.get("PORTKEY_API_KEY") else None)
print(f"AI key present: {via or 'NO - add PORTKEY_API_KEY (or ANTHROPIC_API_KEY) to Szyller_API_Keys.env'}")
if not via:
    print("  The PORTKEY_API_KEY= line in Szyller_API_Keys.env is empty. Paste the key right after the = sign, then press Ctrl+S to save.")
print(f"\nReading {t}'s latest 10-K from SEC EDGAR (about 20 seconds)...")
sec = S.SecClient(keys.get("SEC_USER_AGENT", ""), log)
cik, ticker, title = sec.lookup(t)
f = FL.Filings(sec, cfg.ROOT / "cache" / "filings", log).latest(cik, ticker, sec.submissions(cik, ticker))
k = f.get("10-K") or {}
print(f"\n{title} ({ticker}) - {k.get('title', 'no 10-K found')}")
for s in ("business", "officers", "risks", "mdna"):
    txt = k.get(s) or ""
    print(f"  {s:9} {len(txt):>7,} characters   starts: {txt[:70]!r}")
r = f.get("release")
print(f"  earnings release: {r['title'] if r else 'not found'}")
if via:
    import szyller_ai as AIM
    for short in (["claude-haiku-5-5", "claude-sonnet-5-5"] if keys.get("PORTKEY_API_KEY") and not keys.get("ANTHROPIC_API_KEY") else [None]):
        ai = AIM.AI(keys, log, model=short)
        reply, err = ai.ping()
        print(f"\n{ai.model} via {ai.via}: " + (f"answered '{reply}'" if reply else f"FAILED - {err}"))
        if err and ("401" in err or "Invalid API Key" in err or "invalid" in err.lower() and "key" in err.lower()):
            print("  The key in Szyller_API_Keys.env was not accepted. Check that the full key is pasted right after PORTKEY_API_KEY=")
        elif err and ("403" in err or "404" in err):
            print("  This model is not switched on for your key (that is the gateway working as intended).")
