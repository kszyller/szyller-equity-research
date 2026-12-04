"""AI research step (Claude, by Anthropic): written sections of the report and deck, plus a peer-set review.

Design rules, because accuracy matters more than prose:
  * Claude only sees (a) the numbers from this run's Excel model and data pulls and (b) excerpts from the company's own
    SEC filings (latest 10-K and earnings release). It is told to use nothing else and to cite every factual claim.
  * The output is forced into a fixed JSON structure (tool use), so every section lands in the right place.
  * A number audit then checks every figure in the text against the model numbers and the filing excerpts. Figures
    that can't be traced are sent back once for correction; anything still untraced is listed as a WARN flag in the
    app and the Sources document.
  * The valuation itself is never changed by the AI. The peer review can only remove or reorder candidate peers
    that the data pipeline found, never invent new tickers.
The key is read from Szyller_API_Keys.env (ANTHROPIC_API_KEY) and never written anywhere else.
"""
import json
import re
import time

MODEL = "claude-opus-5-5"
MAX_TOKENS = 32000

SYSTEM = """You are a senior sell-side equity research analyst writing an initiation-of-coverage report.
Absolute rules:
1. Use ONLY the facts in the MODEL block (this run's valuation model and market data) and the FILINGS block (excerpts from the company's SEC filings). Do not use outside knowledge for any number, date, name or event.
2. Every number you write must appear in MODEL or FILINGS (rounding is fine). Never estimate or invent market shares, market sizes, dates or management names. If something is not in the sources, write "not disclosed in the filings" or leave the field as "n/a".
3. Cite sources inline with the bracket ids given in SOURCES, e.g. [S1], [S2]. Every paragraph needs at least one citation.
4. The rating, price target, valuation weights and scenario values are fixed by the model. Explain them; never change them.
5. Write for a professional investor: specific, concise, no hype, no filler. American English. Table cells: at most 25 words each. Paragraph fields: at most 120 words each unless the field says otherwise. Fill EVERY field; finish the whole structure.
6. Theses must be specific to this company and tie to a valuation input (growth, margins, multiple, risk).
7. MODEL.valuation_confidence grades how far the valuation can be trusted. If it is Medium or Low, say so plainly in the valuation discussion and name the main reasons it gives (e.g. methods that disagree, a target outside the analysts' range); never write with more conviction than the grade supports.
"""

REPORT_TOOL = {
    "name": "write_report",
    "description": "Return every written section of the equity research report.",
    "input_schema": {
        "type": "object",
        "properties": {
            "headline": {"type": "string", "description": "One line stating the call, e.g. 'Margin Expansion Not Priced In; Initiate at Buy'."},
            "investment_summary": {"type": "string", "description": "3-4 sentences: what the company does, the recommendation, the price target and how it was derived."},
            "catalysts_summary": {"type": "string", "description": "1-2 sentences for page 1."},
            "key_risks_summary": {"type": "string", "description": "1-2 sentences naming the 2-3 biggest risks."},
            "dcf_explanation": {"type": "string", "description": "One paragraph explaining the forecast and both terminal-value methods using the model's numbers."},
            "theses": {"type": "array", "minItems": 3, "maxItems": 3, "items": {"type": "object", "properties": {
                "headline": {"type": "string"}, "summary": {"type": "string", "description": "2-3 sentences with at least one number, for page 1."},
                "argument": {"type": "string"}, "evidence": {"type": "string"}, "valuation_impact": {"type": "string"},
                "driver_chart": {"type": "string", "enum": ["revenue", "growth", "ebitda_margin", "gross_margin", "eps", "ebitda"],
                                 "description": "Which company series (history and forecast) best supports this thesis on its slide."},
                "peer_chart": {"type": "string", "enum": ["ev_ebitda_ntm", "pe_ntm", "ev_rev_ntm", "growth", "margin", "ev_ebitda_ltm", "pe_ltm"],
                               "description": "Which company-vs-peers metric best supports this thesis."}},
                "required": ["headline", "summary", "argument", "evidence", "valuation_impact"]}},
            "catalysts": {"type": "array", "minItems": 2, "maxItems": 4, "items": {"type": "object", "properties": {
                "event": {"type": "string"}, "timing": {"type": "string", "description": "Only a timing stated in the filings, else 'Next 12 months'."},
                "effect": {"type": "string"}}, "required": ["event", "timing", "effect"]}},
            "business_overview": {"type": "string", "description": "2-3 paragraphs separated by blank lines."},
            "segments": {"type": "array", "maxItems": 5, "items": {"type": "object", "properties": {
                "name": {"type": "string"}, "description": {"type": "string"}, "pct_revenue": {"type": "string", "description": "e.g. '42%' or 'n/a'"},
                "driver": {"type": "string"}}, "required": ["name", "description", "pct_revenue", "driver"]}},
            "management": {"type": "array", "maxItems": 3, "items": {"type": "object", "properties": {
                "name": {"type": "string"}, "title": {"type": "string"}, "since": {"type": "string"}, "background": {"type": "string"}},
                "required": ["name", "title", "since", "background"]}},
            "industry_overview": {"type": "string", "description": "2 paragraphs: structure, demand drivers, competitive position."},
            "competitors": {"type": "array", "maxItems": 4, "items": {"type": "object", "properties": {
                "company": {"type": "string"}, "ticker": {"type": "string"}, "strength": {"type": "string"}, "weakness": {"type": "string"}},
                "required": ["company", "ticker", "strength", "weakness"]}},
            "five_forces": {"type": "object", "properties": {k: {"type": "object", "properties": {
                "intensity": {"type": "string", "enum": ["Low", "Medium", "High"]}, "assessment": {"type": "string"}},
                "required": ["intensity", "assessment"]} for k in ("new_entrants", "suppliers", "buyers", "substitutes", "rivalry")},
                "required": ["new_entrants", "suppliers", "buyers", "substitutes", "rivalry"]},
            "financial_analysis": {"type": "string", "description": "Historical performance and drivers; anything unusual in the filings."},
            "forecast_assumptions": {"type": "string", "description": "One or two sentences per key line: growth, margins, capex, working capital, with the source of each."},
            "scenario_narratives": {"type": "object", "properties": {k: {"type": "string"} for k in ("bear", "base", "bull")},
                                    "required": ["bear", "base", "bull"]},
            "risks": {"type": "array", "minItems": 4, "maxItems": 6, "items": {"type": "object", "properties": {
                "risk": {"type": "string"}, "description": {"type": "string", "description": "What could go wrong and which valuation input it hits."},
                "likelihood": {"type": "string", "enum": ["Low", "Medium", "High"]}, "impact": {"type": "string", "enum": ["Low", "Medium", "High"]},
                "mitigant": {"type": "string"}}, "required": ["risk", "description", "likelihood", "impact", "mitigant"]}},
            "esg": {"type": "string"},
            "peer_rationale": {"type": "string", "description": "One sentence per peer on why it is comparable."},
            "deck_bullets": {"type": "object", "properties": {
                "company_snapshot": {"type": "array", "items": {"type": "string"}, "maxItems": 4},
                "industry": {"type": "array", "items": {"type": "string"}, "maxItems": 4},
                "risks": {"type": "array", "items": {"type": "string"}, "maxItems": 4}},
                "required": ["company_snapshot", "industry", "risks"]},
        },
        "required": ["headline", "investment_summary", "catalysts_summary", "key_risks_summary", "dcf_explanation", "theses", "catalysts", "business_overview", "segments", "management", "industry_overview",
                     "competitors", "five_forces", "financial_analysis", "forecast_assumptions", "scenario_narratives", "risks",
                     "esg", "peer_rationale", "deck_bullets"],
    },
}

PEER_TOOL = {
    "name": "choose_peers",
    "description": "Pick the most comparable companies from the candidate list.",
    "input_schema": {"type": "object", "properties": {
        "keep": {"type": "array", "items": {"type": "object", "properties": {
            "ticker": {"type": "string"}, "reason": {"type": "string"}}, "required": ["ticker", "reason"]}},
        "dropped": {"type": "array", "items": {"type": "object", "properties": {
            "ticker": {"type": "string"}, "reason": {"type": "string"}}, "required": ["ticker", "reason"]}}},
        "required": ["keep", "dropped"]},
}


DECK_TOOL = {
    "name": "fill_slides",
    "description": "Replacement text for each remaining placeholder on the pitch-deck slides.",
    "input_schema": {"type": "object", "properties": {"items": {"type": "array", "items": {"type": "object", "properties": {
        "id": {"type": "integer"}, "text": {"type": "string"}}, "required": ["id", "text"]}}}, "required": ["items"]},
}

DECK_RULES = """Fill each placeholder line of an investor pitch deck. Each item shows its slide, the slide title and the full line of text;
the bracketed parts describe what belongs there. Return the complete finished line (keep any fixed words around the brackets), plus a maximum length in characters. Rules: same sourcing rules as the report (only MODEL
and FILINGS; never invent numbers, dates or names); stay within the maximum length (slides have fixed boxes); no [S#]
citations on slides except in lines that start with 'Sources:'; for a statistic placeholder (like [XX]% with a label next
to it) give a real figure from the sources and a matching short label, or use a different sourced statistic with its label;
for a year or date you cannot source, write '–'. Use the report you already wrote (REPORT) for consistency."""


PORTKEY_URL = "https://api.portkey.ai/v1"
# Notre Dame course workspace (CDT 30750): Claude runs on AWS Bedrock behind Portkey. Names tested by the course (Nov 24, 2026).
PORTKEY_MODELS = {
    "claude-haiku-5-5": "@nd-users-bedrock-1/us.anthropic.claude-haiku-5-5",    # low cost: testing
    "claude-sonnet-5-5": "@nd-users-bedrock-1/us.anthropic.claude-sonnet-5-5",  # medium cost: default
    "claude-opus-5-5": "@nd-users-bedrock-1/us.anthropic.claude-opus-5-5",      # high cost: ask the professor first
}
PORTKEY_DEFAULT = "claude-sonnet-5-5"


def key_present(keys):
    return bool(keys.get("ANTHROPIC_API_KEY") or keys.get("PORTKEY_API_KEY"))


class AI:
    """Claude client. Direct Anthropic key (ANTHROPIC_API_KEY), or the Portkey gateway (PORTKEY_API_KEY) through its
    OpenAI-compatible API, which is the route Notre Dame tested. Optional PORTKEY_MODEL overrides the model name."""

    def __init__(self, keys, log, model=None):
        if isinstance(keys, str):
            keys = {"ANTHROPIC_API_KEY": keys}
        self.log = log
        self.usage = {"input_tokens": 0, "output_tokens": 0, "calls": 0}
        if keys.get("ANTHROPIC_API_KEY"):
            import anthropic
            self.via = "Anthropic"
            self.client = anthropic.Anthropic(api_key=keys["ANTHROPIC_API_KEY"], max_retries=3, timeout=600)
            self.model = model or MODEL
        else:
            from openai import OpenAI
            self.via = "Portkey"
            self.forced_ok = True  # set False below once we know the model (Bedrock-hosted Claude rejects forced tool_choice)
            self.client = OpenAI(api_key=keys["PORTKEY_API_KEY"], base_url=keys.get("PORTKEY_BASE_URL") or PORTKEY_URL,
                                 max_retries=2, timeout=600)
            short = (model or PORTKEY_DEFAULT).split("/")[-1]
            self.model = keys.get("PORTKEY_MODEL") or PORTKEY_MODELS.get(short) or PORTKEY_MODELS[PORTKEY_DEFAULT]
            self.forced_ok = "bedrock" not in self.model

    def ping(self):
        """One tiny call. Returns (reply, error)."""
        try:
            if self.via == "Anthropic":
                m = self.client.messages.create(model=self.model, max_tokens=30, messages=[{"role": "user", "content": "Reply with exactly: Claude connection OK"}])
                return m.content[0].text.strip(), None
            r = self.client.with_options(max_retries=0, timeout=90).chat.completions.create(
                model=self.model, max_completion_tokens=300, messages=[{"role": "user", "content": "Reply with exactly: Claude connection OK"}])
            return (r.choices[0].message.content or "").strip(), None
        except Exception as e:
            return None, f"{type(e).__name__}: {str(e)[:300]}"

    def _tool_call(self, system, content, tool, max_tokens=MAX_TOKENS):
        t0 = time.time()
        if self.via == "Anthropic":
            with self.client.messages.stream(model=self.model, max_tokens=max_tokens, system=system,
                                             tools=[tool], tool_choice={"type": "tool", "name": tool["name"]},
                                             messages=[{"role": "user", "content": content}]) as stream:
                msg = stream.get_final_message()
            i_t, o_t = msg.usage.input_tokens, msg.usage.output_tokens
            block = next((b for b in msg.content if b.type == "tool_use"), None)
            out = block.input if block is not None else None
        else:
            text = content if isinstance(content, str) else "\n\n".join(c["text"] for c in content if c.get("type") == "text")
            fn = {"type": "function", "function": {"name": tool["name"], "description": tool["description"], "parameters": tool["input_schema"]}}
            sys_ = system + (f"\n\nAnswer ONLY by calling the {tool['name']} function exactly once with every required field. "
                             "Do not write any other text.")
            i_t = o_t = 0
            out = None
            for attempt in range(2):
                choice = {"type": "function", "function": {"name": tool["name"]}} if self.forced_ok else "auto"
                try:
                    r = self.client.chat.completions.create(
                        model=self.model, max_completion_tokens=max_tokens, tools=[fn], tool_choice=choice,
                        messages=[{"role": "system", "content": sys_}, {"role": "user", "content": text}])
                except Exception as e:
                    if self.forced_ok and "tool_choice" in str(e):
                        self.forced_ok = False  # Bedrock-hosted Claude here accepts only tool_choice=auto
                        self.log.info("This model only accepts tool_choice=auto; asking for the structured answer instead")
                        continue
                    raise
                i_t += getattr(r.usage, "prompt_tokens", 0) or 0
                o_t += getattr(r.usage, "completion_tokens", 0) or 0
                msg = r.choices[0].message
                if msg.tool_calls:
                    out = json.loads(msg.tool_calls[0].function.arguments)
                    break
                if msg.content and "{" in msg.content:  # fallback: JSON written as text
                    try:
                        out = json.loads(msg.content[msg.content.index("{"): msg.content.rindex("}") + 1])
                        break
                    except ValueError:
                        pass
                text += f"\n\nIMPORTANT: respond only by calling the {tool['name']} function."
        self.usage["calls"] += 1
        self.usage["input_tokens"] += i_t
        self.usage["output_tokens"] += o_t
        self.log.info(f"Claude {tool['name']} ({self.model}): {i_t:,} in / {o_t:,} out tokens, {time.time() - t0:.0f}s")
        if out is None:
            raise RuntimeError("Claude returned no structured output")
        return out

    # ------------------------------------------------------------------ peers
    def review_peers(self, target, candidates, keep_max=8):
        """target: {name, ticker, industry, description}; candidates: [{ticker, name, industry, sic, mcap}]. Returns (tickers, notes)."""
        lines = "\n".join(f"- {c['ticker']}: {c.get('name')} | industry: {c.get('industry') or c.get('sic_desc') or 'n/a'} | "
                          f"market cap ${(c.get('mcap') or 0) / 1e3:,.1f}bn" for c in candidates)
        content = (f"Company being valued: {target['name']} ({target['ticker']}), industry: {target.get('industry')}.\n"
                   f"Business description: {(target.get('description') or '')[:1500]}\n\n"
                   f"Candidate peers found by the data pipeline:\n{lines}\n\n"
                   f"Keep between 4 and {keep_max} candidates that an experienced analyst would use for trading comparables: similar "
                   "business model, end markets and economics (growth, margins, capital intensity). Drop conglomerates or companies whose "
                   "main business differs, even if they share an industry code. You may only choose tickers from the list.")
        out = self._tool_call("You are an equity research analyst choosing a comparable-company set. Be strict and explain briefly.",
                              content, PEER_TOOL, max_tokens=3000)
        allowed = {c["ticker"].upper() for c in candidates}
        keep = [k for k in out.get("keep", []) if k["ticker"].upper() in allowed][:keep_max]
        return keep, out.get("dropped", [])

    # ------------------------------------------------------------------ report
    def write_report(self, facts, filings):
        sources, blocks = sources_and_blocks(filings)
        content = [{"type": "text", "text": "SOURCES\n" + "\n".join(f"[{k}] {v}" for k, v in sources.items())},
                   {"type": "text", "text": "MODEL (this run's numbers; $ in millions unless per share)\n" + json.dumps(facts, default=str)},
                   {"type": "text", "text": "FILINGS\n" + blocks,
                    "cache_control": {"type": "ephemeral"}},
                   {"type": "text", "text": "Write every section of the report with the write_report tool, following the rules exactly."}]
        out = self._tool_call(SYSTEM, content, REPORT_TOOL)
        missing = [k for k in REPORT_TOOL["input_schema"]["required"] if not out.get(k)]
        if missing:
            self.log.info(f"Claude left {len(missing)} section(s) empty ({', '.join(missing)}); asking for just those")
            sub = {"name": "write_report", "description": "Return only the missing sections of the report.",
                   "input_schema": {"type": "object", "properties": {k: REPORT_TOOL["input_schema"]["properties"][k] for k in missing},
                                    "required": missing}}
            more = self._tool_call(SYSTEM, content[:-1] + [{"type": "text", "text": "Sections already written (for consistency):\n" +
                                   json.dumps(out) + f"\n\nNow write ONLY these sections with the write_report tool: {', '.join(missing)}."}], sub)
            out.update({k: v for k, v in more.items() if k in missing and v})
        allowed = allowed_numbers(facts, blocks)
        bad = audit(out, allowed)
        if bad:
            self.log.info(f"Number audit: {len(bad)} figure(s) not traceable; asking Claude to correct them")
            fix = content[:-1] + [{"type": "text", "text": (
                "Your draft (JSON):\n" + json.dumps(out) + "\n\nThese figures in the draft do not appear in MODEL or FILINGS: "
                + ", ".join(sorted(bad)[:60]) + ". Return the full corrected report with the write_report tool: replace each with the "
                "exact sourced figure, or remove the figure. Change nothing else.")}]
            out = self._tool_call(SYSTEM, fix, REPORT_TOOL)
            bad = audit(out, allowed)
        out["_audit"] = {"untraced_numbers": sorted(bad), "sources": sources, "model": self.model, "usage": dict(self.usage)}
        return out


    # ------------------------------------------------------------------ deck
    def fill_deck(self, facts, filings, report, items):
        """items: [{id, slide, title, text, max}] -> {id: text}"""
        sources, blocks = sources_and_blocks(filings)
        content = [{"type": "text", "text": "SOURCES\n" + "\n".join(f"[{k}] {v}" for k, v in sources.items())},
                   {"type": "text", "text": "MODEL\n" + json.dumps(facts, default=str)},
                   {"type": "text", "text": "REPORT (already written from the filings; use it as your source for anything from the filings)\n" + json.dumps({k: v for k, v in report.items() if not str(k).startswith("_")}, default=str)},
                   {"type": "text", "text": DECK_RULES + "\n\nPLACEHOLDERS\n" + json.dumps(items)}]
        out = self._tool_call(SYSTEM, content, DECK_TOOL)
        res = {int(x["id"]): x["text"] for x in out.get("items", []) if isinstance(x.get("id"), int)}
        allowed = allowed_numbers(facts, blocks + json.dumps({k: v for k, v in report.items() if not str(k).startswith("_")}, default=str))
        lim = {i["id"]: i["max"] for i in items}
        return {k: v[: lim.get(k, 200)] for k, v in res.items()}, audit(res, allowed)


# ------------------------------------------------------------------ helpers
def sources_and_blocks(filings):
    sources, parts = {}, []
    k = filings.get("10-K") or {}
    if k:
        sources["S1"] = f"{k.get('title')}, {k.get('link')}"
        for key, label in (("business", "Item 1. Business"), ("officers", "Executive officers"), ("risks", "Item 1A. Risk Factors"),
                           ("mdna", "Item 7. MD&A")):
            if k.get(key):
                parts.append(f"=== [S1] 10-K {label} ===\n{k[key]}")
    r = filings.get("release") or {}
    if r:
        sources["S2"] = f"{r.get('title')}, {r.get('link')}"
        parts.append(f"=== [S2] Latest earnings release ===\n{r['text']}")
    sources["S3"] = "Szyller valuation model for this run (Excel), built from SEC XBRL financial data and market data"
    return sources, "\n\n".join(parts)


_NUM = re.compile(r"(?<![\w.])[-−]?\$?\d[\d,]*(?:\.\d+)?(?:%|x\b|\s?(?:bn|billion|mm|million)\b|m\b)?", re.I)


def _norm(tok, with_tol=False):
    """'$67.6bn' -> 67600.0 (in $mm); with_tol also returns half a unit of the last written digit (the rounding tolerance)."""
    t = tok.lower().replace("−", "-").replace("$", "").replace(",", "").strip()
    mult = 1.0
    for suf, m in (("billion", 1e3), ("bn", 1e3), ("million", 1.0), ("mm", 1.0), ("x", 1.0), ("%", 1.0), ("m", 1.0)):
        if t.endswith(suf):
            t, mult = t[: -len(suf)].strip(), m
            break
    try:
        v = float(t) * mult
    except ValueError:
        return (None, None) if with_tol else None
    if not with_tol:
        return v
    dec = len(t.split(".")[1]) if "." in t else 0
    return v, 0.5 * 10 ** (-dec) * mult + 1e-9


def allowed_numbers(facts, text):
    vals = set()

    def walk(x):
        if isinstance(x, bool):
            return
        if isinstance(x, (int, float)):
            for v in (x, x * 100, x / 1e3, x * 1e3, x / 1e6):
                vals.add(round(v, 6))
        elif isinstance(x, dict):
            for v in x.values():
                walk(v)
        elif isinstance(x, (list, tuple)):
            for v in x:
                walk(v)
        elif isinstance(x, str):
            for t in _NUM.findall(x):
                n = _norm(t)
                if n is not None:
                    vals.add(round(n, 6))
    walk(facts)
    for t in _NUM.findall(text):
        n = _norm(t)
        if n is not None:
            for v in (n, n / 1e3, n * 1e3):
                vals.add(round(v, 6))
    return sorted(vals)


def _traceable(n, allowed, tol=0.051):
    import bisect
    if abs(n) <= 12 and float(n).is_integer():  # counts like '3 segments', '5-year'
        return True
    if 1990 <= n <= 2040 and float(n).is_integer():  # years
        return True
    tol = max(tol, abs(n) * 1e-6)
    i = bisect.bisect_left(allowed, n - tol)
    return i < len(allowed) and allowed[i] <= n + tol


def audit(out, allowed):
    bad = set()

    def walk(x):
        if isinstance(x, str):
            for t in _NUM.findall(re.sub(r"\[S\d+\]", "", x)):
                n, tol = _norm(t, True)
                if n is not None and not _traceable(n, allowed, tol) and not _traceable(-n, allowed, tol):
                    bad.add(t.strip())
        elif isinstance(x, dict):
            for k, v in x.items():
                if not str(k).startswith("_"):
                    walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
    walk(out)
    return bad


def facts_for_ai(m, run, flags):
    """Compact, labeled numbers from the run for the prompt (no raw sheets)."""
    c, rec, w = m["company"], m["rec"], m["wacc"]
    yrs = m["years"]
    IS = m["is"]
    series = {k: dict(zip(yrs, v)) for k, v in IS.items() if isinstance(v, list)}
    return {
        "company": c,
        "recommendation": {k: rec.get(k) for k in ("rating", "pt", "price", "total_return", "price_upside", "fair_value_today", "method_text")},
        "price_target_build": m.get("pt_build"),
        "wacc": w,
        "dcf": {"perpetuity": m["dcf"]["pgm"], "exit": m["dcf"]["exit"]},
        "reverse_dcf": m.get("reverse"),
        "valuation_confidence": ({"grade": (m.get("quality") or {}).get("grade"), "reasons": (m.get("quality") or {}).get("reasons")}
                                 if m.get("quality") else None),
        "scenarios": m.get("scenarios"),
        "income_statement_by_fiscal_year": series,
        "years_note": "years ending in A are reported, E are the model's forecasts",
        "forecast_method": ("Revenue: FY1 and FY2 growth from analyst consensus (Financial Modeling Prep / Yahoo Finance) when available, "
                            "then held near the FY2 rate (capped at 12%) through year 5; years 6-10 fade to the terminal growth rate. "
                            "Without consensus: growth from reported history, fading to half the sustained rate by year 5. "
                            "Margins: 3-year weighted average (20/30/50) of reported margins, excluding one-off years. Capex, D&A and "
                            "working capital: historical ratios to revenue. Terminal growth: risk-free rate capped at 4% and at least 3 "
                            "points below WACC. Terminal free cash flow uses the value-driver formula NOPAT x (1 - g / RONIC)."),
        "comps_basis": m.get("comps_basis"), "peers": m.get("peers"), "peer_stats": m.get("peer_stats"),
        "company_multiples": m.get("target_multiples"), "comps_implied": m.get("comps_implied"),
        "historical_extra": m.get("hist_extra"), "return_on_capital": m.get("ronic"), "forecast_drivers": m.get("assumptions"),
        "market": {k: m["market"].get(k) for k in ("market_cap", "ev", "low52", "high52", "pt_low", "pt_high", "div_yield", "beta_used")},
        "flags": [f"{f.get('severity')} {f.get('item')}: {f.get('message')}" if isinstance(f, dict) else str(f) for f in flags][:25],
    }


# ------------------------------------------------------------------ independent fact check
VERIFY_TOOL = {
    "name": "verdicts",
    "description": "Return a verdict for every claim.",
    "input_schema": {"type": "object", "properties": {"items": {"type": "array", "items": {"type": "object", "properties": {
        "id": {"type": "integer"},
        "verdict": {"type": "string", "enum": ["supported", "partly", "unsupported"]},
        "note": {"type": "string", "description": "If not fully supported: what the filing actually says, in one short sentence."}},
        "required": ["id", "verdict", "note"]}}}, "required": ["items"]},
}
VERIFY_SYSTEM = """You are a meticulous fact checker at an equity research firm. For each numbered claim, decide whether the FILINGS
text supports it. 'supported' = every fact in the claim is stated in or directly follows from the filings (rounding is fine);
'partly' = the main point is supported but a detail is not (wrong number, date, name or overstatement); 'unsupported' = the
filings do not support it or contradict it. Opinions and valuation conclusions are fine as long as the facts they rest on are
supported. Judge only against the FILINGS text, not your own knowledge. Claims carry source tags: judge only the facts tagged
[S1] (10-K) or [S2] (earnings release). Facts tagged [S3] come from the valuation model and market data, which are checked
separately, so ignore them (do not mark a claim down because an [S3] fact is not in the filings). The choice of peer
companies is the analyst's, not a filing fact. Return the verdicts tool with one item per claim."""
VERIFIER_PORTKEY = "@nd-users-openai-1/gpt-4.1-mini"   # a different company's model, low cost on the course list
VERIFIER_ANTHROPIC = "claude-haiku-5-5"


def claims_from_report(report, max_claims=140):
    """Sentences that cite the filings ([S1] 10-K, [S2] earnings release), with where they live in the report."""
    out = []

    def walk(x, path):
        if isinstance(x, str):
            for sent in re.split(r"(?<=[.!?])\s+(?=[A-Z(])", x):
                if re.search(r"\[S[12]\]", sent) and len(sent) > 15:
                    out.append({"id": len(out) + 1, "path": path, "text": sent.strip()})
        elif isinstance(x, dict):
            for k, v in x.items():
                if not str(k).startswith("_") and k not in ("deck_bullets",):
                    walk(v, f"{path}.{k}" if path else k)
        elif isinstance(x, list):
            for i, v in enumerate(x):
                walk(v, f"{path}[{i}]")
    walk(report, "")
    return out[:max_claims]


class Verifier:
    def __init__(self, keys, log):
        self.log = log
        self.usage = {"input_tokens": 0, "output_tokens": 0, "calls": 0}
        if keys.get("PORTKEY_API_KEY") and not keys.get("ANTHROPIC_API_KEY"):
            from openai import OpenAI
            self.client = OpenAI(api_key=keys["PORTKEY_API_KEY"], base_url=keys.get("PORTKEY_BASE_URL") or PORTKEY_URL, max_retries=2, timeout=300)
            self.model, self.kind = keys.get("PORTKEY_VERIFIER_MODEL") or VERIFIER_PORTKEY, "openai"
        else:
            import anthropic
            self.client = anthropic.Anthropic(api_key=keys["ANTHROPIC_API_KEY"], max_retries=2, timeout=300)
            self.model, self.kind = VERIFIER_ANTHROPIC, "anthropic"

    def check(self, claims, filings_text):
        if not claims:
            return []
        lines = "\n".join(f"{c['id']}. {c['text'].strip()}" for c in claims)
        user = f"FILINGS\n{filings_text}\n\nCLAIMS\n{lines}"
        t0 = time.time()
        if self.kind == "openai":
            fn = {"type": "function", "function": {"name": "verdicts", "description": VERIFY_TOOL["description"], "parameters": VERIFY_TOOL["input_schema"]}}
            r = self.client.chat.completions.create(model=self.model, max_completion_tokens=12000, tools=[fn],
                                                    tool_choice={"type": "function", "function": {"name": "verdicts"}},
                                                    messages=[{"role": "system", "content": VERIFY_SYSTEM}, {"role": "user", "content": user}])
            self.usage["input_tokens"] += getattr(r.usage, "prompt_tokens", 0) or 0
            self.usage["output_tokens"] += getattr(r.usage, "completion_tokens", 0) or 0
            msg = r.choices[0].message
            data = json.loads(msg.tool_calls[0].function.arguments) if msg.tool_calls else json.loads(msg.content[msg.content.index("{"):msg.content.rindex("}") + 1])
        else:
            m = self.client.messages.create(model=self.model, max_tokens=12000, system=VERIFY_SYSTEM, tools=[VERIFY_TOOL],
                                            tool_choice={"type": "tool", "name": "verdicts"}, messages=[{"role": "user", "content": user}])
            self.usage["input_tokens"] += m.usage.input_tokens
            self.usage["output_tokens"] += m.usage.output_tokens
            data = next(b.input for b in m.content if b.type == "tool_use")
        self.usage["calls"] += 1
        self.log.info(f"Fact check ({self.model}): {len(claims)} claims, {time.time() - t0:.0f}s")
        by_id = {c["id"]: c for c in claims}
        res = []
        for v in data.get("items", []):
            c = by_id.get(v.get("id"))
            if c:
                res.append({**c, "verdict": v.get("verdict"), "note": v.get("note", "")})
        return res


def revise_report(ai, facts, filings, report, problems):
    """One correction pass by the writer for sentences the independent check could not support."""
    sources, blocks = sources_and_blocks(filings)
    probs = "\n".join(f"- [{p['verdict']}] \"{p['text']}\" (checker: {p['note']})" for p in problems)
    content = [{"type": "text", "text": "SOURCES\n" + "\n".join(f"[{k}] {v}" for k, v in sources.items())},
               {"type": "text", "text": "MODEL\n" + json.dumps(facts, default=str)},
               {"type": "text", "text": "FILINGS\n" + blocks},
               {"type": "text", "text": "YOUR DRAFT (JSON)\n" + json.dumps({k: v for k, v in report.items() if not str(k).startswith("_")}, default=str)
                + "\n\nAn independent fact checker could not confirm these sentences against the filings:\n" + probs +
                "\n\nReturn the full report with the write_report tool. Fix each listed sentence so it states only what the filings "
                "say (use the checker's note), or remove it. Change nothing else."}]
    out = ai._tool_call(SYSTEM, content, REPORT_TOOL)
    return {k: v for k, v in out.items() if v} if out else report
