"""Power BI component.

1. export_dataset(): after every run, writes a star-schema dataset (one CSV per table + one Excel workbook)
   into  outputs/Szyller_<TICKER>_<date>/PowerBI/ .
2. build_project(): writes a Power BI Project (PBIP: TMDL semantic model + PBIR report) into  <root>/PowerBI/ .
   Its Power Query reads every run's CSVs from the outputs folder, so one dashboard covers every company
   analysed; a slicer picks the run, and with nothing picked it shows the latest run.
Open  PowerBI/Szyller_Equity_Dashboard.pbip  in Power BI Desktop and press Refresh."""
import csv
import datetime as dt
import json
import math
import shutil
import uuid
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

PROJECT = "Szyller_Equity_Dashboard"
PROJECT_VERSION = "1.2"
NAVY, GOLD = "#1B2A47", "#C9A227"


def _num(x):
    if isinstance(x, bool) or x is None:
        return None
    if isinstance(x, (int, float)):
        return None if (isinstance(x, float) and (math.isnan(x) or math.isinf(x))) else x
    return None


# ================================================================== dataset
TABLES = {  # table -> ordered columns (the TMDL model is generated from the same definition)
    "Company": [("RunID", "string"), ("RunLabel", "string"), ("RunSeq", "int64"), ("Ticker", "string"), ("Company", "string"),
                ("Exchange", "string"), ("Sector", "string"), ("Industry", "string"), ("CompanyType", "string"),
                ("ValuationDate", "dateTime"), ("Rating", "string"), ("Price", "double"), ("PriceTarget", "double"),
                ("TotalReturn", "double"), ("PriceUpside", "double"), ("FairValueToday", "double"), ("MarketCap", "double"),
                ("EnterpriseValue", "double"), ("WACC", "double"), ("CostOfEquity", "double"), ("Beta", "double"),
                ("RiskFree", "double"), ("ERP", "double"), ("TerminalGrowth", "double"), ("ExitMultiple", "double"),
                ("Low52", "double"), ("High52", "double"), ("AnalystLow", "double"), ("AnalystHigh", "double"),
                ("CompsBasis", "string"), ("PrimaryMethod", "string"), ("ChecksStatus", "string"), ("Author", "string")],
    "Financials": [("RunID", "string"), ("FiscalYear", "string"), ("YearNum", "int64"), ("Type", "string"),
                   ("Metric", "string"), ("MetricOrder", "int64"), ("Value", "double")],
    "Valuation": [("RunID", "string"), ("Method", "string"), ("SortOrder", "int64"), ("Low", "double"), ("High", "double"),
                  ("Detail", "string")],
    "PTBuild": [("RunID", "string"), ("Method", "string"), ("SortOrder", "int64"), ("Value", "double"), ("Weight", "double"),
                ("Contribution", "double")],
    "Scenarios": [("RunID", "string"), ("Scenario", "string"), ("SortOrder", "int64"), ("RevenueCAGR", "double"),
                  ("EBITDAMarginFY5", "double"), ("TerminalGrowth", "double"), ("ExitMultiple", "double"),
                  ("PricePerpetuity", "double"), ("PriceExit", "double"), ("PriceTarget", "double"), ("TotalReturn", "double")],
    "SensitivityPerpetuity": [("RunID", "string"), ("WACC", "string"), ("WACCOrder", "double"), ("Growth", "string"),
                              ("GrowthOrder", "double"), ("SharePrice", "double")],
    "SensitivityExit": [("RunID", "string"), ("WACC", "string"), ("WACCOrder", "double"), ("Multiple", "string"),
                        ("MultipleOrder", "double"), ("SharePrice", "double")],
    "Peers": [("RunID", "string"), ("Ticker", "string"), ("Name", "string"), ("IsTarget", "boolean"), ("MarketCap", "double"),
              ("EnterpriseValue", "double"), ("EV_Revenue", "double"), ("EV_EBITDA", "double"), ("PE", "double"),
              ("RevenueGrowth", "double"), ("EBITDAMargin", "double"), ("Beta", "double")],
    "PriceHistory": [("RunID", "string"), ("Date", "dateTime"), ("Close", "double"), ("SP500Rebased", "double")],
    "DataQuality": [("RunID", "string"), ("FlagNo", "int64"), ("Severity", "string"), ("SeverityOrder", "int64"), ("Topic", "string"), ("Message", "string")],
    "Checks": [("RunID", "string"), ("Check", "string"), ("Result", "string")],
    "Sources": [("RunID", "string"), ("SourceID", "int64"), ("Title", "string"), ("Provider", "string"), ("UsedFor", "string"),
                ("Link", "string"), ("Accessed", "string")],
}

FIN_METRICS = [("Revenue", "revenue"), ("Revenue growth", "growth"), ("Gross profit", "gross_profit"), ("Gross margin", "gross_margin"),
               ("EBITDA", "ebitda"), ("EBITDA margin", "ebitda_margin"), ("EBIT", "ebit"), ("EBIT margin", "ebit_margin"),
               ("Net income", "net_income"), ("Diluted EPS", "eps"), ("D&A", "da"), ("CapEx", "capex"), ("Net working capital", "nwc")]


def dataset_rows(m, run_info, result):
    c, rec, mk, w = m["company"], m["rec"], m["market"], m["wacc"]
    tk, vdate = c["ticker"], str(c["valuation_date"])[:10]
    run_id = f"{tk}_{vdate}"
    now = dt.datetime.now()
    pt_rows = m.get("pt_build") or []
    primary = max(pt_rows, key=lambda r: r.get("weight") or 0)["method"] if pt_rows else ""
    summary = (result or {}).get("summary", {})
    R = {k: [] for k in TABLES}
    R["Company"].append({
        "RunID": run_id, "RunLabel": f"{tk} · {vdate}", "RunSeq": int(vdate.replace("-", "")) * 10000 + now.hour * 100 + now.minute,
        "Ticker": tk, "Company": c.get("name"), "Exchange": c.get("exchange"), "Sector": c.get("sector"), "Industry": c.get("industry"),
        "CompanyType": summary.get("company_type"), "ValuationDate": vdate, "Rating": rec.get("rating"), "Price": _num(rec.get("price")),
        "PriceTarget": _num(rec.get("pt")), "TotalReturn": _num(rec.get("total_return")), "PriceUpside": _num(rec.get("price_upside")),
        "FairValueToday": _num(rec.get("fair_value_today")), "MarketCap": _num(mk.get("market_cap")), "EnterpriseValue": _num(mk.get("ev")),
        "WACC": _num(w.get("wacc")), "CostOfEquity": _num(w.get("ke")), "Beta": _num(w.get("beta")), "RiskFree": _num(w.get("rf")),
        "ERP": _num(w.get("erp")), "TerminalGrowth": _num(m["dcf"]["pgm"].get("g_or_mult")),
        "ExitMultiple": _num(m["dcf"]["exit"].get("g_or_mult")), "Low52": _num(mk.get("low52")), "High52": _num(mk.get("high52")),
        "AnalystLow": _num(mk.get("pt_low")), "AnalystHigh": _num(mk.get("pt_high")), "CompsBasis": m.get("comps_basis"),
        "PrimaryMethod": primary, "ChecksStatus": m["checks"]["status"], "Author": c.get("author")})
    years = m["years"]
    for j, label in enumerate(years):
        yn = int("".join(ch for ch in label if ch.isdigit())[:4])
        typ = "Actual" if label.endswith("A") else "Forecast"
        for k, (name, key) in enumerate(FIN_METRICS):
            vals = m["is"].get(key) or []
            v = _num(vals[j]) if j < len(vals) else None
            if v is not None:
                R["Financials"].append({"RunID": run_id, "FiscalYear": label, "YearNum": yn, "Type": typ, "Metric": name,
                                        "MetricOrder": k + 1, "Value": v})
    n_hist = sum(1 for y in years if y.endswith("A"))
    for j, v in enumerate(m["dcf"].get("ufcf") or []):
        if n_hist + j < len(years) and _num(v) is not None:
            label = years[n_hist + j]
            R["Financials"].append({"RunID": run_id, "FiscalYear": label, "YearNum": int(label[2:6]), "Type": "Forecast",
                                    "Metric": "Unlevered free cash flow", "MetricOrder": 99, "Value": _num(v)})
    for i, f in enumerate(m.get("football") or []):
        lo, hi = _num(f.get("low")), _num(f.get("high"))
        if lo is None or hi is None or (lo == 0 and hi == 0):
            continue
        R["Valuation"].append({"RunID": run_id, "Method": f["method"], "SortOrder": i + 1, "Low": min(lo, hi), "High": max(lo, hi),
                               "Detail": f.get("detail")})
    for i, p in enumerate(pt_rows):
        R["PTBuild"].append({"RunID": run_id, "Method": p["method"], "SortOrder": i + 1, "Value": _num(p.get("value")),
                             "Weight": _num(p.get("weight")), "Contribution": _num(p.get("contribution"))})
    for i, s in enumerate(("Bear", "Base", "Bull")):
        x = m["scenarios"].get(s) or {}
        R["Scenarios"].append({"RunID": run_id, "Scenario": s, "SortOrder": i + 1, "RevenueCAGR": _num(x.get("rev_cagr")),
                               "EBITDAMarginFY5": _num(x.get("ebitda_margin_fy5")), "TerminalGrowth": _num(x.get("g")),
                               "ExitMultiple": _num(x.get("multiple")), "PricePerpetuity": _num(x.get("price_pgm")),
                               "PriceExit": _num(x.get("price_exit")), "PriceTarget": _num(x.get("pt")), "TotalReturn": _num(x.get("total_return"))})
    # labels sort by their own rounded value, so a label always maps to one sort key across runs
    for tab, key, col, fmt, nd in (("SensitivityPerpetuity", "pgm", "Growth", lambda v: f"{v:.2%}", 4),
                                   ("SensitivityExit", "exit", "Multiple", lambda v: f"{v:.1f}x", 1)):
        s = m["sens"][key]
        for i, wv in enumerate(s["rows"]):
            for j, cv in enumerate(s["cols"]):
                v = _num(s["grid"][i][j]) if i < len(s["grid"]) and j < len(s["grid"][i]) else None
                if v is not None and _num(wv) is not None and _num(cv) is not None:
                    R[tab].append({"RunID": run_id, "WACC": f"WACC {wv:.2%}", "WACCOrder": round(wv, 4), col: fmt(cv),
                                   f"{col}Order": round(cv, nd), "SharePrice": v})
    basis = (m.get("comps_basis") or "LTM").lower()
    pick = lambda p, a, b: _num(p.get(a)) if _num(p.get(a)) is not None else _num(p.get(b))
    tm = m.get("target_multiples") or {}
    R["Peers"].append({"RunID": run_id, "Ticker": tk, "Name": c.get("name"), "IsTarget": True, "MarketCap": _num(mk.get("market_cap")),
                       "EnterpriseValue": _num(mk.get("ev")), "EV_Revenue": _num(tm.get(f"ev_rev_{basis}")),
                       "EV_EBITDA": _num(tm.get(f"ev_ebitda_{basis}")), "PE": _num(tm.get(f"pe_{basis}")),
                       "RevenueGrowth": _num(tm.get("growth")), "EBITDAMargin": _num(tm.get("margin")), "Beta": _num(w.get("beta"))})
    for p in m.get("peers") or []:
        R["Peers"].append({"RunID": run_id, "Ticker": p["ticker"], "Name": p["name"], "IsTarget": False,
                           "MarketCap": _num(p.get("market_cap")), "EnterpriseValue": _num(p.get("ev")),
                           "EV_Revenue": pick(p, f"ev_rev_{basis}", "ev_rev_ltm"), "EV_EBITDA": pick(p, f"ev_ebitda_{basis}", "ev_ebitda_ltm"),
                           "PE": pick(p, f"pe_{basis}", "pe_ltm"), "RevenueGrowth": _num(p.get("growth")),
                           "EBITDAMargin": _num(p.get("margin")), "Beta": _num(p.get("beta"))})
    hist, bench = run_info.get("price_history") or [], run_info.get("bench_history") or []
    if hist:
        bmap = {d: v for d, v in bench}
        base_b = next((bmap[d] for d, _ in hist if d in bmap), None)
        p0 = hist[0][1]
        for d, v in hist:
            b = bmap.get(d)
            R["PriceHistory"].append({"RunID": run_id, "Date": d.isoformat() if hasattr(d, "isoformat") else str(d), "Close": v,
                                      "SP500Rebased": (b / base_b * p0) if (b and base_b) else None})
    order = {"ERROR": 1, "WARN": 2, "INFO": 3}
    for n, f in enumerate((result or {}).get("flags", []), 1):
        R["DataQuality"].append({"RunID": run_id, "FlagNo": n, "Severity": f.get("severity"), "SeverityOrder": order.get(f.get("severity"), 4),
                                 "Topic": f.get("item") or f.get("topic") or "", "Message": f.get("message")})
    for x in m["checks"]["items"]:
        R["Checks"].append({"RunID": run_id, "Check": x["check"], "Result": str(x["result"])})
    q = (result or {}).get("quality") or {}
    if q.get("grade"):
        R["Checks"].append({"RunID": run_id, "Check": "Valuation confidence",
                            "Result": f"{q['grade']} ({q['passed']} of {q['total']} reasonableness checks passed)"})
        for c in q.get("checks", []):
            R["Checks"].append({"RunID": run_id, "Check": f"Reasonableness: {c['name']}",
                                "Result": f"{c['status'].upper()}: {c['detail']}"})
    for s in run_info.get("sources") or []:
        R["Sources"].append({"RunID": run_id, "SourceID": s["id"], "Title": s.get("title"), "Provider": s.get("provider") or "",
                             "UsedFor": s.get("used_for") or "", "Link": s.get("link") or "", "Accessed": s.get("accessed") or ""})
    return run_id, R


def export_dataset(m, run_info, result, out_dir, prefix):
    """prefix e.g. 'Szyller_CAT' and suffix date -> Szyller_CAT_PBI_Company_2026-11-30.csv"""
    run_id, R = dataset_rows(m, run_info, result)
    vdate = run_id.split("_")[-1]
    d = Path(out_dir) / "PowerBI"
    d.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for name, cols in TABLES.items():
        keys = [k for k, _ in cols]
        with open(d / f"{prefix}_PBI_{name}_{vdate}.csv", "w", newline="", encoding="utf-8") as fh:
            wr = csv.writer(fh)
            wr.writerow(keys)
            for r in R[name]:
                wr.writerow(["" if r.get(k) is None else ("TRUE" if r.get(k) is True else "FALSE" if r.get(k) is False else r.get(k))
                             for k in keys])
        ws = wb.create_sheet(name)
        ws.append(keys)
        for r in R[name]:
            ws.append([r.get(k) for k in keys])
        for cell in ws[1]:
            cell.font = Font(name="Arial", bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1B2A47")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col) + 2))
    xlsx = Path(out_dir) / f"{prefix}_PowerBI_Data_{vdate}.xlsx"
    wb.save(xlsx)
    return xlsx


# ================================================================== semantic model (TMDL)
def _q(name):
    return f"'{name}'" if any(ch in name for ch in " -&/()·%") else name


def _m_type(t):
    return {"string": "type text", "int64": "Int64.Type", "double": "type number", "dateTime": "type date", "boolean": "type logical"}[t]


SORT_BY = {("Financials", "FiscalYear"): "YearNum", ("Financials", "Metric"): "MetricOrder", ("Valuation", "Method"): "SortOrder",
           ("PTBuild", "Method"): "SortOrder", ("Scenarios", "Scenario"): "SortOrder", ("SensitivityPerpetuity", "WACC"): "WACCOrder",
           ("SensitivityPerpetuity", "Growth"): "GrowthOrder", ("SensitivityExit", "WACC"): "WACCOrder",
           ("SensitivityExit", "Multiple"): "MultipleOrder", ("DataQuality", "Severity"): "SeverityOrder"}

CR = "VAR r = [Current Run] RETURN "
MEASURES = {
    "Company": [
        ("Current Run", "MAXX(TOPN(1, Company, Company[RunSeq], DESC), Company[RunID])", None),
        ("Current Company", "VAR r = [Current Run] RETURN MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[Company] & \" (\" & Company[Ticker] & \")\")", None),
        ("Recommendation", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[Rating])", None),
        ("Share Price", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[Price])", r"\$#,##0.00"),
        ("12-Month Price Target", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[PriceTarget])", r"\$#,##0.00"),
        ("Expected Total Return", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[TotalReturn])", "0.0%"),
        ("Market Cap ($mm)", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[MarketCap])", r"\$#,##0"),
        ("Discount Rate (WACC)", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[WACC])", "0.00%"),
        ("Primary Method", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[PrimaryMethod])", None),
        ("Valuation Date", CR + "MAXX(FILTER(ALL(Company), Company[RunID] = r), Company[ValuationDate])", "mmm d, yyyy"),
    ],
    "Financials": [
        ("Revenue ($mm)", CR + "CALCULATE(SUM(Financials[Value]), Financials[RunID] = r, Financials[Metric] = \"Revenue\")", r"\$#,##0"),
        ("EBITDA ($mm)", CR + "CALCULATE(SUM(Financials[Value]), Financials[RunID] = r, Financials[Metric] = \"EBITDA\")", r"\$#,##0"),
        ("EBITDA Margin", CR + "CALCULATE(SUM(Financials[Value]), Financials[RunID] = r, Financials[Metric] = \"EBITDA margin\")", "0.0%"),
        ("Unlevered FCF ($mm)", CR + "CALCULATE(SUM(Financials[Value]), Financials[RunID] = r, Financials[Metric] = \"Unlevered free cash flow\")", r"\$#,##0"),
        ("Financial Value", CR + "CALCULATE(SUM(Financials[Value]), Financials[RunID] = r)", "#,##0.0"),
    ],
    "Valuation": [
        ("Range Low", CR + "CALCULATE(SUM(Valuation[Low]), Valuation[RunID] = r)", r"\$#,##0"),
        ("Range Width", CR + "CALCULATE(SUM(Valuation[High]) - SUM(Valuation[Low]), Valuation[RunID] = r)", r"\$#,##0"),
        ("Range High", CR + "CALCULATE(SUM(Valuation[High]), Valuation[RunID] = r)", r"\$#,##0"),
    ],
    "PTBuild": [
        ("Method Value", CR + "CALCULATE(SUM(PTBuild[Value]), PTBuild[RunID] = r)", r"\$#,##0.00"),
        ("Method Weight", CR + "CALCULATE(SUM(PTBuild[Weight]), PTBuild[RunID] = r)", "0%"),
        ("PT Contribution", CR + "CALCULATE(SUM(PTBuild[Contribution]), PTBuild[RunID] = r)", r"\$#,##0.00"),
    ],
    "Scenarios": [
        ("Scenario Price Target", CR + "CALCULATE(SUM(Scenarios[PriceTarget]), Scenarios[RunID] = r)", r"\$#,##0"),
        ("Scenario Total Return", CR + "CALCULATE(SUM(Scenarios[TotalReturn]), Scenarios[RunID] = r)", "0.0%"),
        ("Scenario Revenue CAGR", CR + "CALCULATE(SUM(Scenarios[RevenueCAGR]), Scenarios[RunID] = r)", "0.0%"),
    ],
    "SensitivityPerpetuity": [("Price (Perpetuity)", CR + "CALCULATE(SUM(SensitivityPerpetuity[SharePrice]), SensitivityPerpetuity[RunID] = r)", r"\$#,##0")],
    "SensitivityExit": [("Price (Exit Multiple)", CR + "CALCULATE(SUM(SensitivityExit[SharePrice]), SensitivityExit[RunID] = r)", r"\$#,##0")],
    "Peers": [
        ("EV / EBITDA", CR + "CALCULATE(AVERAGE(Peers[EV_EBITDA]), Peers[RunID] = r)", "0.0x"),
        ("EV / Revenue", CR + "CALCULATE(AVERAGE(Peers[EV_Revenue]), Peers[RunID] = r)", "0.0x"),
        ("P / E", CR + "CALCULATE(AVERAGE(Peers[PE]), Peers[RunID] = r)", "0.0x"),
        ("Peer Market Cap ($mm)", CR + "CALCULATE(SUM(Peers[MarketCap]), Peers[RunID] = r)", r"\$#,##0"),
        ("EBITDA Margin (peers)", CR + "CALCULATE(AVERAGE(Peers[EBITDAMargin]), Peers[RunID] = r)", "0.0%"),
        ("Revenue Growth (peers)", CR + "CALCULATE(AVERAGE(Peers[RevenueGrowth]), Peers[RunID] = r)", "0.0%"),
    ],
    "PriceHistory": [
        ("Close Price", CR + "CALCULATE(SUM(PriceHistory[Close]), PriceHistory[RunID] = r)", r"\$#,##0.00"),
        ("S&P 500 (rebased)", CR + "CALCULATE(SUM(PriceHistory[SP500Rebased]), PriceHistory[RunID] = r)", r"\$#,##0.00"),
    ],
    "DataQuality": [("Flags", CR + "CALCULATE(COUNTROWS(DataQuality), DataQuality[RunID] = r)", "0")],
    "Checks": [("Check Count", CR + "CALCULATE(COUNTROWS(Checks), Checks[RunID] = r)", "0")],
    "Sources": [("Source Count", CR + "CALCULATE(COUNTROWS(Sources), Sources[RunID] = r)", "0")],
}
# text columns shown in tables need a matching filter, so tables use these "row" measures
TEXT_MEASURES = {
    "DataQuality": [("Flag Message", CR + "CALCULATE(MAX(DataQuality[Message]), DataQuality[RunID] = r)")],
    "Checks": [("Check Result", CR + "CALCULATE(MAX(Checks[Result]), Checks[RunID] = r)")],
    "Sources": [("Source Title", CR + "CALCULATE(MAX(Sources[Title]), Sources[RunID] = r)"),
                ("Source Provider", CR + "CALCULATE(MAX(Sources[Provider]), Sources[RunID] = r)"),
                ("Source Link", CR + "CALCULATE(MAX(Sources[Link]), Sources[RunID] = r)")],
    "Peers": [("Peer Name", CR + "CALCULATE(MAX(Peers[Name]), Peers[RunID] = r)")],
}


def _table_tmdl(name, cols):
    L = [f"table {name}", f"\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/' + name)}", ""]
    for mname, expr, fmt in MEASURES.get(name, []):
        L.append(f"\tmeasure {_q(mname)} = {expr}")
        if fmt:
            L.append(f"\t\tformatString: {fmt}")
        L.append(f"\t\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/' + name + '/m/' + mname)}")
        L.append("")
    for mname, expr in TEXT_MEASURES.get(name, []):
        L.append(f"\tmeasure {_q(mname)} = {expr}")
        L.append(f"\t\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/' + name + '/m/' + mname)}")
        L.append("")
    for col, typ in cols:
        L.append(f"\tcolumn {_q(col)}")
        L.append(f"\t\tdataType: {typ}")
        if typ == "dateTime":
            L.append("\t\tformatString: Short Date")
        elif typ == "double":
            L.append("\t\tformatString: #,##0.00")
        L.append(f"\t\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/' + name + '/c/' + col)}")
        L.append("\t\tsummarizeBy: none")
        L.append(f"\t\tsourceColumn: {col}")
        if (name, col) in SORT_BY:
            L.append(f"\t\tsortByColumn: {SORT_BY[(name, col)]}")
        if col.endswith("Order") or col in ("RunSeq", "YearNum"):
            L.append("\t\tisHidden")
        L.append("")
    types = ", ".join(f'{{"{c}", {_m_type(t)}}}' for c, t in cols)
    m = [
        "let",
        "    Source = Folder.Files(OutputsFolder),",
        f'    Files = Table.SelectRows(Source, each Text.Contains([Name], "_PBI_{name}_") and Text.Lower([Extension]) = ".csv"),',
        '    Parsed = Table.AddColumn(Files, "Data", each Table.PromoteHeaders(Csv.Document([Content], [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]), [PromoteAllScalars = true])),',
        f'    Empty = #table({{{", ".join(chr(34) + c + chr(34) for c, _ in cols)}}}, {{}}),',
        "    Combined = if Table.RowCount(Parsed) = 0 then Empty else Table.Combine(Parsed[Data]),",
        f"    Typed = Table.TransformColumnTypes(Combined, {{{types}}}, \"en-US\")",
        "in",
        "    Typed",
    ]
    L.append(f"\tpartition {name} = m")
    L.append("\t\tmode: import")
    L.append("\t\tsource =")
    L += ["\t\t\t\t" + x for x in m]
    L.append("")
    return "\n".join(L) + "\n"


def _semantic_model(d, outputs_folder):
    defn = d / "definition"
    (defn / "tables").mkdir(parents=True, exist_ok=True)
    (d / "definition.pbism").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2", "settings": {}}, indent=2), encoding="utf-8")
    (defn / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1601\n", encoding="utf-8")
    refs = "\n".join(f"ref table {t}" for t in TABLES)
    (defn / "model.tmdl").write_text(
        "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tdiscourageImplicitMeasures\n"
        "\tsourceQueryCulture: en-US\n\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n"
        "annotation __PBI_TimeIntelligenceEnabled = 0\n\n" + refs + "\n", encoding="utf-8")
    folder = str(outputs_folder).replace('"', '""')
    (defn / "expressions.tmdl").write_text(
        f'/// Folder that holds the app\'s run folders (outputs). Change it under Transform data > Manage parameters.\n'
        f'expression OutputsFolder = "{folder}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
        f"\tlineageTag: {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/param')}\n", encoding="utf-8")
    rel = []
    for t in TABLES:
        if t != "Company":
            rel += [f"relationship {uuid.uuid5(uuid.NAMESPACE_URL, 'szyller/rel/' + t)}", f"\tfromColumn: {t}.RunID",
                    "\ttoColumn: Company.RunID", ""]
    (defn / "relationships.tmdl").write_text("\n".join(rel), encoding="utf-8")
    for t, cols in TABLES.items():
        (defn / "tables" / f"{t}.tmdl").write_text(_table_tmdl(t, cols), encoding="utf-8")


# ================================================================== report (PBIR)
VC = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.4.0/schema.json"


def _lit(v):
    if isinstance(v, bool):
        return {"expr": {"Literal": {"Value": "true" if v else "false"}}}
    if isinstance(v, (int, float)):
        return {"expr": {"Literal": {"Value": f"{v}D"}}}
    return {"expr": {"Literal": {"Value": "'" + str(v).replace("'", "''") + "'"}}}


def _field(table, prop, measure=True):
    kind = "Measure" if measure else "Column"
    return {kind: {"Expression": {"SourceRef": {"Entity": table}}, "Property": prop}}


def _proj(table, prop, measure=True, display=None):
    p = {"field": _field(table, prop, measure), "queryRef": f"{table}.{prop}", "nativeQueryRef": display or prop}
    if display:
        p["displayName"] = display
    return p


def _container(title=None, border=True):
    o = {"title": [{"properties": {"show": _lit(bool(title)), **({"text": _lit(title)} if title else {})}}],
         "border": [{"properties": {"show": _lit(border)}}]}
    if title:
        o["title"][0]["properties"]["fontColor"] = {"solid": {"color": _lit(NAVY)}}
        o["title"][0]["properties"]["bold"] = _lit(True)
    return o


class _Page:
    def __init__(self, name, display):
        self.name, self.display, self.visuals, self.n = name, display, [], 0

    def add(self, vtype, x, y, w, h, roles=None, title=None, objects=None, border=True, sort=None, sync=None, extra=None):
        self.n += 1
        if vtype in ("tableEx", "pivotTable"):  # totals of prices, weights and returns are meaningless
            objects = dict(objects or {})
            objects["total"] = [{"properties": {"totals": _lit(False)}}]
            if vtype == "pivotTable":
                objects["subTotals"] = [{"properties": {"rowSubtotals": _lit(False), "columnSubtotals": _lit(False)}}]
                objects.pop("total")
        vis = {"visualType": vtype}
        if roles:
            vis["query"] = {"queryState": {r: {"projections": p} for r, p in roles.items()}}
            if sort:
                vis["query"]["sortDefinition"] = {"sort": [{"field": sort[0], "direction": sort[1]}]}
        if objects:
            vis["objects"] = objects
        vis["visualContainerObjects"] = _container(title, border)
        if sync:
            vis["syncGroup"] = {"groupName": sync, "fieldChanges": True, "filterChanges": True}
        vis["drillFilterOtherVisuals"] = True
        if extra:
            vis.update(extra)
        self.visuals.append({"$schema": VC, "name": f"{self.name}_v{self.n:02d}",
                             "position": {"x": x, "y": y, "z": self.n * 1000, "width": w, "height": h, "tabOrder": self.n * 1000},
                             "visual": vis})

    def text(self, x, y, w, h, runs):
        self.n += 1
        paras = [{"textRuns": [{"value": t, "textStyle": st}]} for t, st in runs]
        self.visuals.append({"$schema": VC, "name": f"{self.name}_v{self.n:02d}",
                             "position": {"x": x, "y": y, "z": self.n * 1000, "width": w, "height": h},
                             "visual": {"visualType": "textbox", "objects": {"general": [{"properties": {"paragraphs": paras}}]},
                                        "visualContainerObjects": _container(None, False), "drillFilterOtherVisuals": True}})

    def header(self, subtitle):
        self.text(20, 8, 900, 70, [("Szyller Equity Research  |  " + self.display, {"fontSize": "20pt", "fontWeight": "bold", "color": NAVY}),
                                   (subtitle, {"fontSize": "10pt", "color": "#5A6475"})])
        self.add("slicer", 960, 10, 300, 66, roles={"Values": [_proj("Company", "RunLabel", False, "Company / run")]},
                 objects={"data": [{"properties": {"mode": _lit("Dropdown")}}],
                          "selection": [{"properties": {"singleSelect": _lit(True)}}],
                          "header": [{"properties": {"show": _lit(True), "text": _lit("Company / run (blank = latest)")}}]},
                 sync="RunSlicer")


def _card(p, x, y, measure, table="Company", label=None, w=200):
    p.add("card", x, y, w, 96, roles={"Values": [_proj(table, measure)]},
          objects={"labels": [{"properties": {"fontSize": _lit(20), "color": {"solid": {"color": _lit(NAVY)}}}}],
                   "categoryLabels": [{"properties": {"show": _lit(True)}}]})


CARDS = [("Current Company", 300), ("Recommendation", 150), ("Share Price", 180), ("12-Month Price Target", 200),
         ("Expected Total Return", 200), ("Discount Rate (WACC)", 150)]


def check_names():
    """Power BI refuses a measure named like any column or another measure; check before writing."""
    cols = {c.lower() for t in TABLES.values() for c, _ in t} | {t.lower() for t in TABLES}
    seen = set()
    for t in dict.fromkeys(list(MEASURES) + list(TEXT_MEASURES)):
        for item in MEASURES.get(t, []) + TEXT_MEASURES.get(t, []):
            n = item[0].lower()
            if n in cols or n in seen:
                raise ValueError(f"Power BI name clash: measure '{item[0]}'")
            seen.add(n)


def _pages():
    sub = "Created by Kacper Szyller using AI (Claude, Anthropic). Data: SEC EDGAR, Financial Modeling Prep, Yahoo Finance, FRED, Damodaran."
    P = []
    # 1 overview
    p = _Page("overview", "Valuation Overview"); p.header(sub)
    for i, (mname, w) in enumerate(CARDS):
        x = 20 + sum(ww + 10 for _, ww in CARDS[:i])
        _card(p, x, 92, mname, w=w)
    p.add("barChart", 20, 200, 760, 300, title="Football field: value per share by method ($)",
          roles={"Category": [_proj("Valuation", "Method", False)],
                 "Y": [_proj("Valuation", "Range Low", True, "Low"), _proj("Valuation", "Range Width", True, "Range")]},
          objects={"dataPoint": [{"properties": {"fill": {"solid": {"color": _lit("#FFFFFF")}}}, "selector": {"metadata": "Valuation.Range Low"}},
                                 {"properties": {"fill": {"solid": {"color": _lit(NAVY)}}}, "selector": {"metadata": "Valuation.Range Width"}}],
                   "legend": [{"properties": {"show": _lit(False)}}]},
          sort=(_field("Valuation", "Method", False), "Ascending"))
    p.add("clusteredColumnChart", 800, 200, 460, 300, title="Bear / Base / Bull price target ($)",
          roles={"Category": [_proj("Scenarios", "Scenario", False)], "Y": [_proj("Scenarios", "Scenario Price Target")]},
          objects={"labels": [{"properties": {"show": _lit(True)}}]},
          sort=(_field("Scenarios", "Scenario", False), "Ascending"))
    p.add("tableEx", 20, 515, 760, 190, title="How the price target is built",
          roles={"Values": [_proj("PTBuild", "Method", False), _proj("PTBuild", "Method Value", True, "Value / share"),
                            _proj("PTBuild", "Method Weight", True, "Weight"), _proj("PTBuild", "PT Contribution", True, "Contribution")]})
    p.add("tableEx", 800, 515, 460, 190, title="Scenario detail",
          roles={"Values": [_proj("Scenarios", "Scenario", False), _proj("Scenarios", "Scenario Revenue CAGR", True, "Revenue CAGR"),
                            _proj("Scenarios", "Scenario Price Target", True, "Price target"),
                            _proj("Scenarios", "Scenario Total Return", True, "Total return")]})
    P.append(p)
    # 2 financials
    p = _Page("financials", "Financials and Forecast"); p.header(sub)
    p.add("clusteredColumnChart", 20, 92, 620, 300, title="Revenue, actual and forecast ($mm)",
          roles={"Category": [_proj("Financials", "FiscalYear", False, "Fiscal year")], "Series": [_proj("Financials", "Type", False)],
                 "Y": [_proj("Financials", "Revenue ($mm)")]},
          sort=(_field("Financials", "FiscalYear", False), "Ascending"))
    p.add("lineChart", 650, 92, 610, 300, title="EBITDA margin",
          roles={"Category": [_proj("Financials", "FiscalYear", False, "Fiscal year")], "Y": [_proj("Financials", "EBITDA Margin")]},
          sort=(_field("Financials", "FiscalYear", False), "Ascending"))
    p.add("pivotTable", 20, 405, 1240, 300, title="Income statement and cash flow summary ($mm; margins and growth in %)",
          roles={"Rows": [_proj("Financials", "Metric", False)], "Columns": [_proj("Financials", "FiscalYear", False, "Fiscal year")],
                 "Values": [_proj("Financials", "Financial Value", True, "Value")]})
    P.append(p)
    # 3 DCF
    p = _Page("dcf", "DCF and Sensitivity"); p.header(sub)
    p.add("pivotTable", 20, 92, 620, 250, title="DCF (perpetuity growth): price per share by WACC and terminal growth",
          roles={"Rows": [_proj("SensitivityPerpetuity", "WACC", False)], "Columns": [_proj("SensitivityPerpetuity", "Growth", False)],
                 "Values": [_proj("SensitivityPerpetuity", "Price (Perpetuity)", True, "Price")]})
    p.add("pivotTable", 650, 92, 610, 250, title="DCF (exit multiple): price per share by WACC and EV/EBITDA exit multiple",
          roles={"Rows": [_proj("SensitivityExit", "WACC", False)], "Columns": [_proj("SensitivityExit", "Multiple", False)],
                 "Values": [_proj("SensitivityExit", "Price (Exit Multiple)", True, "Price")]})
    p.add("clusteredColumnChart", 20, 355, 620, 350, title="Unlevered free cash flow forecast ($mm)",
          roles={"Category": [_proj("Financials", "FiscalYear", False, "Fiscal year")], "Y": [_proj("Financials", "Unlevered FCF ($mm)")]},
          sort=(_field("Financials", "FiscalYear", False), "Ascending"))
    p.add("lineChart", 650, 355, 610, 350, title="Share price vs S&P 500 (rebased), last 12 months",
          roles={"Category": [_proj("PriceHistory", "Date", False)],
                 "Y": [_proj("PriceHistory", "Close Price"), _proj("PriceHistory", "S&P 500 (rebased)")]})
    P.append(p)
    # 4 comps
    p = _Page("comps", "Comparable Companies"); p.header(sub)
    p.add("clusteredBarChart", 20, 92, 620, 300, title="EV / EBITDA by company (target included)",
          roles={"Category": [_proj("Peers", "Ticker", False)], "Y": [_proj("Peers", "EV / EBITDA")]},
          objects={"labels": [{"properties": {"show": _lit(True)}}]},
          sort=(_field("Peers", "EV / EBITDA", True), "Descending"))
    p.add("clusteredBarChart", 650, 92, 610, 300, title="P / E by company (target included)",
          roles={"Category": [_proj("Peers", "Ticker", False)], "Y": [_proj("Peers", "P / E")]},
          objects={"labels": [{"properties": {"show": _lit(True)}}]},
          sort=(_field("Peers", "P / E", True), "Descending"))
    p.add("tableEx", 20, 405, 1240, 300, title="Trading comparables",
          roles={"Values": [_proj("Peers", "Ticker", False), _proj("Peers", "Peer Name", True, "Company"),
                            _proj("Peers", "Peer Market Cap ($mm)", True, "Market cap ($mm)"), _proj("Peers", "EV / Revenue"),
                            _proj("Peers", "EV / EBITDA"), _proj("Peers", "P / E"),
                            _proj("Peers", "Revenue Growth (peers)", True, "Revenue growth"),
                            _proj("Peers", "EBITDA Margin (peers)", True, "EBITDA margin")]})
    P.append(p)
    # 5 quality
    p = _Page("quality", "Data Quality and Sources"); p.header(sub)
    p.add("tableEx", 20, 92, 760, 300, title="Data-quality flags (ERROR, WARN, INFO)",
          roles={"Values": [_proj("DataQuality", "FlagNo", False, "#"), _proj("DataQuality", "Severity", False), _proj("DataQuality", "Topic", False),
                            _proj("DataQuality", "Flag Message", True, "Message")]})
    p.add("tableEx", 790, 92, 470, 300, title="Model integrity checks",
          roles={"Values": [_proj("Checks", "Check", False), _proj("Checks", "Check Result", True, "Result")]})
    p.add("tableEx", 20, 405, 1240, 300, title="Sources",
          roles={"Values": [_proj("Sources", "SourceID", False, "#"), _proj("Sources", "Source Title", True, "Source"),
                            _proj("Sources", "Source Provider", True, "Provider"), _proj("Sources", "UsedFor", False, "Used for"),
                            _proj("Sources", "Source Link", True, "Link")]})
    P.append(p)
    return P


THEME = {"name": "Szyller Navy", "dataColors": [NAVY, GOLD, "#5B7DB1", "#8FA9D6", "#7F8C8D", "#2E8B57", "#B03A2E", "#D4AC0D"],
         "background": "#FFFFFF", "foreground": NAVY, "tableAccent": NAVY,
         "good": "#2E8B57", "neutral": "#D4AC0D", "bad": "#B03A2E"}


def _report(d, model_folder_name, base_theme_file):
    defn = d / "definition"
    if defn.exists():  # files are overwritten in place; removal can fail while OneDrive or Power BI holds them
        shutil.rmtree(defn, ignore_errors=True)
    (defn / "pages").mkdir(parents=True, exist_ok=True)
    (d / "definition.pbir").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{model_folder_name}"}}}, indent=2), encoding="utf-8")
    (defn / "version.json").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
        "version": "2.0.0"}, indent=2), encoding="utf-8")
    rv = {"visual": "1.8.95", "report": "2.0.95", "page": "1.3.95"}
    report = {"$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.0.0/schema.json",
              "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport": rv, "type": "SharedResources"},
                                  "customTheme": {"name": "SzyllerNavy.json", "reportVersionAtImport": rv, "type": "RegisteredResources"}},
              "resourcePackages": [
                  {"name": "SharedResources", "type": "SharedResources",
                   "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]},
                  {"name": "RegisteredResources", "type": "RegisteredResources",
                   "items": [{"name": "SzyllerNavy.json", "path": "SzyllerNavy.json", "type": "CustomTheme"}]}],
              "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                           "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True, "useEnhancedTooltips": True,
                           "useDefaultAggregateDisplayName": True}}
    (defn / "report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    sr = d / "StaticResources"
    (sr / "SharedResources" / "BaseThemes").mkdir(parents=True, exist_ok=True)
    (sr / "RegisteredResources").mkdir(parents=True, exist_ok=True)
    shutil.copy(base_theme_file, sr / "SharedResources" / "BaseThemes" / "CY24SU10.json")
    (sr / "RegisteredResources" / "SzyllerNavy.json").write_text(json.dumps(THEME, indent=2), encoding="utf-8")
    pages = _pages()
    (defn / "pages" / "pages.json").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.0.0/schema.json",
        "pageOrder": [p.name for p in pages], "activePageName": pages[0].name}, indent=2), encoding="utf-8")
    for p in pages:
        pd = defn / "pages" / p.name
        (pd / "visuals").mkdir(parents=True, exist_ok=True)
        (pd / "page.json").write_text(json.dumps({
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.0.0/schema.json",
            "name": p.name, "displayName": p.display, "displayOption": "FitToPage", "height": 720, "width": 1280}, indent=2),
            encoding="utf-8")
        for v in p.visuals:
            (pd / "visuals" / v["name"]).mkdir(exist_ok=True)
            (pd / "visuals" / v["name"] / "visual.json").write_text(json.dumps(v, indent=2), encoding="utf-8")


def build_project(root_dir, outputs_folder, base_theme_file):
    """Write (or refresh) the Power BI project under root_dir. Returns the .pbip path.
    The semantic model is rewritten each time (it only holds definitions and the outputs-folder path);
    cached data (.pbi/cache.abf) and local settings are left alone."""
    check_names()
    root = Path(root_dir)
    root.mkdir(parents=True, exist_ok=True)
    model_name, report_name = f"{PROJECT}.SemanticModel", f"{PROJECT}.Report"
    md = root / model_name
    if (md / "definition").exists():
        shutil.rmtree(md / "definition", ignore_errors=True)
    _semantic_model(md, outputs_folder)
    _report(root / report_name, model_name, base_theme_file)
    pbip = root / f"{PROJECT}.pbip"
    pbip.write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": report_name}}], "settings": {"enableAutoRecovery": True}}, indent=2),
        encoding="utf-8")
    (root / ".gitignore").write_text("**/.pbi/localSettings.json\n**/.pbi/cache.abf\n", encoding="utf-8")
    (root / "PROJECT_VERSION.txt").write_text(f"{PROJECT_VERSION}\n", encoding="utf-8")
    return pbip


def ensure_project(root_dir, outputs_folder, base_theme_file):
    """Create the project the first time (or after an app upgrade); otherwise leave the user's edits alone
    and only make sure the outputs-folder path is right."""
    root = Path(root_dir)
    ver = root / "PROJECT_VERSION.txt"
    pbip = root / f"{PROJECT}.pbip"
    if not pbip.exists() or not ver.exists() or ver.read_text().strip() != PROJECT_VERSION:
        return build_project(root, outputs_folder, base_theme_file)
    ex = root / f"{PROJECT}.SemanticModel" / "definition" / "expressions.tmdl"
    want = str(outputs_folder).replace('"', '""')
    if ex.exists() and f'"{want}"' not in ex.read_text(encoding="utf-8"):
        txt = ex.read_text(encoding="utf-8")
        import re
        txt = re.sub(r'expression OutputsFolder = ".*?" meta', lambda _m: f'expression OutputsFolder = "{want}" meta', txt)
        ex.write_text(txt, encoding="utf-8")
    return pbip
