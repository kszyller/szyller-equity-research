"""Put the AI research step's written sections into the report (Word) and the pitch deck (PowerPoint).
Only used when the Claude key is present and the AI step succeeded; otherwise the templates keep their marked placeholders."""
import copy
import re

from docx.shared import RGBColor

from szyller_docx_util import all_paragraphs, find_table, resize_rows, set_cell

BODY = RGBColor(0x1A, 0x1A, 0x1A)


def _clean_run(r):
    r.font.italic = False
    r.font.color.rgb = BODY


def set_para(p, text, keep_label=False):
    """Replace a paragraph's text with `text` (keeps the first run's formatting; optional bold label run kept)."""
    runs = p.runs
    if not runs:
        p.add_run(text)
        return p
    start = 1 if keep_label and len(runs) > 1 else 0
    runs[start].text = (" " if start else "") + text
    _clean_run(runs[start])
    for r in runs[start + 1:]:
        r._r.getparent().remove(r._r)
    return p


def add_after(p, text):
    """Insert a copy of paragraph p after it with new text; returns the new paragraph."""
    from docx.text.paragraph import Paragraph
    new = copy.deepcopy(p._p)
    p._p.addnext(new)
    np_ = Paragraph(new, p._parent)
    return set_para(np_, text)


def set_paras(p, text):
    parts = [t.strip() for t in re.split(r"\n\s*\n", text or "") if t.strip()] or [""]
    set_para(p, parts[0])
    last = p
    for t in parts[1:]:
        last = add_after(last, t)
    return last


def remove(p_or_t):
    el = getattr(p_or_t, "_p", None) or getattr(p_or_t, "_tbl", None)
    el.getparent().remove(el)


def _starts(doc, prefix):
    return [p for p in all_paragraphs(doc) if p.text.strip().startswith(prefix)]


def apply_report(doc, ai, m, peers_mcap=None):
    th = ai.get("theses") or []
    # ---- page 1
    for p in _starts(doc, "Investment Summary."):
        set_para(p, ai.get("investment_summary", ""), keep_label=True)
    for i, t in enumerate(th[:3], 1):
        for p in _starts(doc, f"[Thesis {i} headline]"):
            runs = p.runs
            runs[0].text = t["headline"].rstrip(".") + ". "
            runs[0].font.bold = True
            _clean_run(runs[0])
            if len(runs) > 1:
                runs[1].text = t["summary"]
                _clean_run(runs[1])
                for r in runs[2:]:
                    r._r.getparent().remove(r._r)
            else:
                p.add_run(t["summary"])
    for p in _starts(doc, "Catalysts. ["):
        set_para(p, ai.get("catalysts_summary", ""), keep_label=True)
    for p in _starts(doc, "Key Risks. ["):
        set_para(p, ai.get("key_risks_summary", ""), keep_label=True)

    # ---- 1. Investment thesis
    paras = _starts(doc, "[Paragraph 1: the argument")
    for i, t in enumerate(th[:3], 1):
        for p in _starts(doc, f"Thesis {i}: [Headline]"):
            set_para(p, f"Thesis {i}: {t['headline']}")
            for r in p.runs:
                r.font.bold = True
        if i - 1 < len(paras):
            set_paras(paras[i - 1], "\n\n".join([t["argument"], t["evidence"], t["valuation_impact"]]))
    t = find_table(doc, "[Chart: key driver metric")
    if t is not None:
        remove(t)
    for p in _starts(doc, "Source: [Source]"):
        remove(p)
    t = find_table(doc, "Catalyst")
    cats = ai.get("catalysts") or []
    if t is not None and cats:
        resize_rows(t, len(cats))
        for i, c in enumerate(cats, 1):
            cells = t.rows[i].cells
            set_cell(cells[0], c["event"]); set_cell(cells[1], c["timing"]); set_cell(cells[2], c["effect"])

    # ---- 2. Business overview
    for p in _starts(doc, "[What the company sells"):
        set_paras(p, ai.get("business_overview", ""))
    segs = ai.get("segments") or []
    t = find_table(doc, "Segment")
    if t is not None:
        if segs:
            resize_rows(t, len(segs))
            for i, s in enumerate(segs, 1):
                cells = t.rows[i].cells
                for j, k in enumerate(("name", "description", "pct_revenue", "driver")):
                    set_cell(cells[j], s[k])
        else:
            remove(t)
    fy = next((re.search(r"(19|20)\d\d", y).group(0) for y in reversed(m.get("years") or []) if y.endswith("A") and re.search(r"(19|20)\d\d", y)), "")
    for p in _starts(doc, "Source: Company 10-K for fiscal year [YYYY]"):
        set_para(p, f"Source: Company 10-K for fiscal year {fy} [S1]")
    mg = ai.get("management") or []
    t = find_table(doc, "Name")
    if t is not None:
        if mg:
            resize_rows(t, len(mg))
            for i, x in enumerate(mg, 1):
                cells = t.rows[i].cells
                for j, k in enumerate(("name", "title", "since", "background")):
                    set_cell(cells[j], x[k])
        else:
            remove(t)

    # ---- 3. Industry
    for p in _starts(doc, "[Industry size, growth rate"):
        set_paras(p, ai.get("industry_overview", ""))
    t = find_table(doc, "[Chart: industry market size")
    if t is not None:
        remove(t)
    for p in _starts(doc, "Source: [Industry source]"):
        remove(p)
    comp = ai.get("competitors") or []
    t = find_table(doc, "Company")
    if t is not None and len(t.rows[0].cells) >= 5 and "strength" in t.rows[0].cells[3].text.lower():
        set_cell(t.rows[0].cells[2], "Mkt cap ($bn)")
        c = m["company"]
        rows = [{"company": c.get("name"), "ticker": c.get("ticker"), "strength": "", "weakness": ""}] + comp
        own = next((x for x in comp if x["ticker"].upper() == (c.get("ticker") or "").upper()), None)
        if own:
            rows = comp
        resize_rows(t, len(rows))
        caps = peers_mcap or {}
        for i, x in enumerate(rows, 1):
            cells = t.rows[i].cells
            set_cell(cells[0], x["company"]); set_cell(cells[1], x["ticker"])
            mc = caps.get((x["ticker"] or "").upper())
            set_cell(cells[2], f"{mc / 1e3:,.1f}" if isinstance(mc, (int, float)) and mc else "–")
            set_cell(cells[3], x["strength"] or "–"); set_cell(cells[4], x["weakness"] or "–")
        if not own and rows and not rows[0]["strength"]:
            t._tbl.remove(t.rows[1]._tr)  # no AI view of the company itself: drop the empty row
    ff = ai.get("five_forces") or {}
    t = find_table(doc, "Force")
    if t is not None and ff:
        order = ["new_entrants", "suppliers", "buyers", "substitutes", "rivalry"]
        for i, k in enumerate(order, 1):
            if i < len(t.rows) and k in ff:
                set_cell(t.rows[i].cells[1], ff[k]["intensity"]); set_cell(t.rows[i].cells[2], ff[k]["assessment"])

    # ---- 4-7
    for p in _starts(doc, "[Historical performance over"):
        set_paras(p, ai.get("financial_analysis", ""))
    for p in _starts(doc, "[For each major line"):
        set_paras(p, ai.get("forecast_assumptions", ""))
    for p in _starts(doc, "[Explain the 5-year unlevered"):
        set_paras(p, ai.get("dcf_explanation", ""))
    for p in _starts(doc, "[List the peer set"):
        set_paras(p, ai.get("peer_rationale", ""))
    sn = ai.get("scenario_narratives") or {}
    for tbl in _all_tables(doc):
        for row in tbl.rows:
            if row.cells[0].text.strip().startswith("What has to happen") and sn:
                for j, k in enumerate(("bear", "base", "bull"), 1):
                    if j < len(row.cells):
                        set_cell(row.cells[j], sn.get(k, ""))
    rk = ai.get("risks") or []
    t = next((tb for tb in _all_tables(doc) if tb.rows[0].cells[0].text.strip() == "Risk"
              and any("likelihood" in c.text.lower() for c in tb.rows[0].cells)), None)
    if t is not None and rk:
        resize_rows(t, len(rk))
        for i, x in enumerate(rk, 1):
            cells = t.rows[i].cells
            for j, k in enumerate(("risk", "description", "likelihood", "impact", "mitigant")):
                set_cell(cells[j], x[k])
    for p in _starts(doc, "[One short paragraph each on environmental"):
        set_paras(p, ai.get("esg", ""))

    # ---- sources for the [S#] citations, then drop leftover instruction paragraphs
    srcs = (ai.get("_audit") or {}).get("sources") or {}
    for p in _starts(doc, "[Numbered list of every source used"):
        set_para(p, "Citations in the text: " + "; ".join(f"[{k}] {v}" for k, v in srcs.items()) + ". Numbered data sources below.")
    for p in list(all_paragraphs(doc)):
        t_ = p.text.strip()
        if t_.startswith("[") and t_.endswith("]") and len(t_) > 60:
            remove(p)


def _all_tables(doc):
    def walk(container):
        for t in container.tables:
            yield t
            for row in t.rows:
                for cell in row.cells:
                    yield from walk(cell)
    yield from walk(doc)


def apply_deck(prs, ai):
    """Replace bracketed placeholders on the slides with AI text where a matching field exists."""
    th = ai.get("theses") or []
    db = ai.get("deck_bullets") or {}
    repl = {}
    for i, t in enumerate(th[:3], 1):
        repl[f"[Thesis {i} headline]"] = t["headline"]
        repl[f"[Thesis {i}]"] = t["headline"]
        repl[f"[Thesis {i} supporting point]"] = t["summary"]
    for k, lst in (("snapshot", db.get("company_snapshot")), ("industry", db.get("industry")), ("risk", db.get("risks"))):
        for i, v in enumerate(lst or [], 1):
            repl[f"[{k} {i}]"] = v
    if ai.get("headline"):
        repl["[Headline]"] = ai["headline"]
    n = 0
    for slide in prs.slides:
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    for k, v in repl.items():
                        if k.lower() in r.text.lower():
                            r.text = re.sub(re.escape(k), v, r.text, flags=re.I)
                            n += 1
    return n


def deck_placeholders(prs):
    """Remaining lines with [placeholders] on the slides (text boxes and table cells) after the numeric fill.
    Returns ([{id, slide, title, text, max}], {id: paragraph}); the AI rewrites whole lines so split runs like '[XX]' + '%' work."""
    items, where = [], {}
    n = 0
    for si, slide in enumerate(prs.slides, 1):
        title = ""
        try:
            title = slide.shapes.title.text_frame.text if slide.shapes.title is not None else ""
        except Exception:
            pass
        for p in _slide_paragraphs(slide):
            t = "".join(r.text for r in p.runs)
            if "[" in t and "]" in t:
                n += 1
                items.append({"id": n, "slide": si, "title": title[:80], "text": t, "max": max(30, int(len(t) * 1.3))})
                where[n] = p
    return items, where


def _slide_paragraphs(slide):
    for sh in _iter_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            yield from sh.text_frame.paragraphs
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield from cell.text_frame.paragraphs


def _iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def apply_deck_items(where, repl):
    n = 0
    for i, text in repl.items():
        p = where.get(i)
        if p is None or not text or not p.runs:
            continue
        p.runs[0].text = text
        p.runs[0].font.italic = False
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
        n += 1
    return n
