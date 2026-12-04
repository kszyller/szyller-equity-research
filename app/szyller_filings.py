"""Read the text of a company's latest 10-K and latest earnings release (8-K, Item 2.02, exhibit 99.1) from SEC EDGAR.

These excerpts are what the AI research step is allowed to cite: business description, segments, risk factors, MD&A,
executive officers and management's own outlook. Every excerpt keeps its source (form, date, link) so the written
sections can point back to the filing. Results are cached in cache/filings/<TICKER>/ for 30 days.
"""
import datetime as dt
import html
import json
import re
from pathlib import Path

ARCHIVE = "https://www.sec.gov/Archives/edgar/data/{cik}/{accn}/{doc}"
INDEX = "https://www.sec.gov/Archives/edgar/data/{cik}/{accn}/index.json"

LIMITS = {"business": 40000, "risks": 40000, "mdna": 50000, "officers": 6000, "release": 25000}


def html_to_text(raw: str) -> str:
    raw = re.sub(r"(?is)<(script|style|ix:header)[^>]*>.*?</\1>", " ", raw)
    raw = re.sub(r"(?i)<br\s*/?>|</(p|div|tr|li|h[1-6]|table)>", "\n", raw)
    raw = re.sub(r"(?i)</t[dh]>", " | ", raw)
    raw = re.sub(r"<[^>]+>", " ", raw)
    t = html.unescape(raw).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n\s*\n+", "\n\n", t)
    return t.strip()


def _section(text, start_pats, end_pats, limit):
    """Longest span from a start heading to the next end heading (so the table of contents, where headings sit a line
    apart, loses to the real section)."""
    best = ""
    for p in start_pats:
        for m in re.finditer(p, text, flags=re.I):
            s, from_ = m.start(), m.end()
            ends = [e.start() + from_ for q in end_pats for e in re.finditer(q, text[from_:], flags=re.I)]
            e = min(ends) if ends else min(len(text), s + limit)
            if e - s > len(best):
                best = text[s:e]
    return best[:limit].strip()


def split_10k(text):
    item = r"(?:^|\n)\s*item\s*"
    return {
        "business": _section(text, [item + r"1\s*[\.:\-–—]?\s*business"], [item + r"1a\s*[\.:\-–—]", item + r"2\s*[\.:\-–—]"], LIMITS["business"]),
        "risks": _section(text, [item + r"1a\s*[\.:\-–—]?\s*risk\s*factors"], [item + r"1b\s*[\.:\-–—]", item + r"1c\s*[\.:\-–—]", item + r"2\s*[\.:\-–—]"], LIMITS["risks"]),
        "mdna": _section(text, [item + r"7\s*[\.:\-–—]?\s*management"], [item + r"7a\s*[\.:\-–—]", item + r"8\s*[\.:\-–—]"], LIMITS["mdna"]),
        "officers": _section(text, [r"(?:information about (?:our )?|our )?executive officers of (?:the )?(?:registrant|company)",
                                    r"information about (?:our )?executive officers"], [item + r"\d", r"\n\s*part\s+ii"], LIMITS["officers"]),
    }


class Filings:
    def __init__(self, sec, cache_dir, log):
        self.sec, self.log = sec, log
        self.cache = Path(cache_dir) if cache_dir else None

    def _text(self, url):
        r = self.sec.s.get(url, timeout=60)
        r.raise_for_status()
        return html_to_text(r.text)

    def latest(self, cik, ticker, submissions, as_of=None):
        """{'10-K': {...sections, 'link', 'date'}, 'release': {...}} for the filings public on `as_of` (default today)."""
        cut = (as_of or dt.date.today()).isoformat()
        cp = self.cache / ticker / f"filings_{cut[:7]}.json" if self.cache else None
        if cp and cp.exists():
            try:
                return json.loads(cp.read_text(encoding="utf-8"))
            except Exception:
                pass
        rec = (submissions.get("filings") or {}).get("recent") or {}
        rows = [dict(zip(rec.keys(), vals)) for vals in zip(*rec.values())] if rec else []
        rows = [r for r in rows if (r.get("filingDate") or "9999") <= cut]
        out = {}
        tenk = next((r for r in rows if r.get("form") in ("10-K", "10-K405")), None)
        if tenk:
            accn = tenk["accessionNumber"].replace("-", "")
            link = ARCHIVE.format(cik=int(cik), accn=accn, doc=tenk["primaryDocument"])
            try:
                secs = split_10k(self._text(link))
                out["10-K"] = {**secs, "link": link, "date": tenk["filingDate"], "period": tenk.get("reportDate"),
                               "title": f"Form 10-K filed {tenk['filingDate']} (fiscal year ended {tenk.get('reportDate')})"}
            except Exception as e:
                self.log.warning(f"10-K text: {e}")
        er = next((r for r in rows if r.get("form") == "8-K" and "2.02" in (r.get("items") or "")), None)
        if er:
            accn = er["accessionNumber"].replace("-", "")
            try:
                idx = self.sec.s.get(INDEX.format(cik=int(cik), accn=accn), timeout=60).json()
                names = [i["name"] for i in idx.get("directory", {}).get("item", [])]
                ex = next((n for n in names if re.search(r"ex[-_]?99[-_.]?1|ex991|exhibit99", n, re.I) and n.lower().endswith((".htm", ".html", ".txt"))), None)
                if ex:
                    link = ARCHIVE.format(cik=int(cik), accn=accn, doc=ex)
                    out["release"] = {"text": self._text(link)[:LIMITS["release"]], "link": link, "date": er["filingDate"],
                                      "title": f"Earnings release (Form 8-K, exhibit 99.1) filed {er['filingDate']}"}
            except Exception as e:
                self.log.warning(f"Earnings release text: {e}")
        if cp and out:
            cp.parent.mkdir(parents=True, exist_ok=True)
            cp.write_text(json.dumps(out), encoding="utf-8")
        return out
