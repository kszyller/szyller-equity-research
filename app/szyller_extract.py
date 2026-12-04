"""Read a recalculated valuation model into a plain dictionary. Every document, chart and export reads from this,
so all outputs show identical numbers."""
import datetime as dt
from openpyxl import load_workbook

HIST = ["D", "E", "F", "G", "H"]
FC = ["I", "J", "K", "L", "M"]


def _v(x):
    if isinstance(x, dt.datetime):
        return x.date()
    return x


def read_model(path):
    wb = load_workbook(path, data_only=True)
    S, I, D, W, Mo, Co, Sc, Se, Ck, H, A = (wb[n] for n in ["Summary", "Inputs", "DCF", "WACC", "Model", "Comps",
                                                            "Scenarios", "Sensitivity", "Checks", "Historicals", "Assumptions"])
    g = lambda ws, c: _v(ws[c].value)
    m = {}
    m["company"] = {"name": g(I, "D5"), "ticker": g(I, "D6"), "exchange": g(I, "D7"), "sector": g(I, "D8"), "industry": g(I, "D9"),
                    "currency": g(I, "D10"), "fy0": g(I, "D12"), "fy0_end": g(I, "D13"), "valuation_date": g(I, "D14"),
                    "scenario": g(I, "D16"), "author": g(I, "D74"), "credentials": g(I, "D75"), "purpose": g(I, "D76")}
    m["rec"] = {"rating": g(S, "C5"), "pt": g(S, "C6"), "price": g(S, "C7"), "total_return": g(S, "C9"), "price_upside": g(S, "C10"),
                "fair_value_today": g(S, "F19"), "growth_to_target": g(S, "F20"), "dividends": g(S, "F21"), "method_text": g(I, "D73"),
                "checks": g(S, "C12")}
    m["pt_build"] = [{"method": g(S, f"B{r}"), "value": g(S, f"D{r}"), "weight": g(S, f"E{r}"), "contribution": g(S, f"F{r}")} for r in (16, 17, 18)]
    m["football"] = [{"method": g(S, f"B{r}"), "low": g(S, f"C{r}"), "high": g(S, f"D{r}"), "detail": g(S, f"F{r}")} for r in range(27, 35)]
    m["market"] = {"price": g(I, "D19"), "low52": g(I, "D25"), "high52": g(I, "D26"), "pt_low": g(I, "D27"), "pt_high": g(I, "D28"),
                   "adv": g(I, "D29"), "dps": g(I, "D30"), "beta_reported": g(I, "D31"), "market_cap": g(S, "C39"), "ev": g(S, "C40"),
                   "fdso": g(S, "C41"), "beta_used": g(S, "C43"), "div_yield": g(S, "C44"), "net_claims": g(S, "C46"),
                   "basic_shares": g(I, "D20"), "bs_date": g(I, "D34"), "cash": g(I, "D35"), "sti": g(I, "D36"), "debt": g(I, "D37"),
                   "leases": g(I, "D38"), "nci": g(I, "D41"), "eq_inv": g(I, "D42")}
    m["wacc"] = {"rf": g(W, "D5"), "beta": g(W, "D8"), "erp": g(W, "D9"), "premium": g(W, "D10"), "ke": g(W, "D11"), "kd": g(W, "D14"),
                 "tax": g(W, "D16"), "kd_after": g(W, "D17"), "debt_weight": g(W, "D24"), "equity_weight": g(W, "D25"), "wacc": g(W, "D28"),
                 "beta_choice": g(I, "D49")}
    yrs = [g(Mo, f"{c}4") for c in HIST + FC]
    row = lambda ws, r, cols=HIST + FC: [g(ws, f"{c}{r}") for c in cols]
    m["years"] = yrs
    m["is"] = {k: row(Mo, r) for k, r in {"revenue": 7, "growth": 8, "gross_profit": 10, "gross_margin": 11, "sga": 12, "rd": 13,
                                         "ebit": 15, "ebit_margin": 16, "da": 17, "ebitda": 18, "ebitda_margin": 19, "interest": 20,
                                         "net_income": 23, "shares": 24, "eps": 25, "ar": 29, "inventory": 30, "other_ca": 31, "ap": 32,
                                         "other_cl": 33, "nwc": 34, "capex": 38}.items()}
    m["hist_extra"] = {k: row(H, r, HIST) for k, r in {"debt": 29, "cfo": 32, "fcf": 35, "sbc": 34, "fcf_conversion": 55,
                                                     "interest_over_debt": 54}.items()}
    m["dcf"] = {"ufcf": row(D, 15, FC), "nopat": row(D, 11, FC), "pv": row(D, 25, FC), "periods": row(D, 23, FC), "stub": g(D, "I21")}
    for key, col in (("pgm", "D"), ("exit", "F")):
        m["dcf"][key] = {k: g(D, f"{col}{r}") for k, r in {"wacc": 27, "g_or_mult": 28, "tv": 30, "pv_tv": 32, "sum_pv": 33, "ev": 34,
                                                          "tv_share": 35, "equity": 42, "price": 44, "upside": 46, "cross": 49,
                                                          "ev_ltm_ebitda": 50, "ev_ntm_ebitda": 51}.items()}
    m["dcf"]["fdso"] = g(D, "D58"); m["dcf"]["net_claims"] = g(D, "D60")
    m["reverse"] = {"implied_g": g(D, "D72"), "implied_exit": g(D, "D73"), "horizon": g(I, "D89")}
    m["ronic"] = {"roic": g(I, "D98"), "ronic": g(I, "D100"), "on": g(I, "D101"), "rr10": g(D, "M70")}
    m["comps_adj"] = [{"multiple": g(Co, f"B{r}"), "median": g(Co, f"F{r}"), "adj": g(Co, f"L{r}"), "adjusted": g(Co, f"M{r}")}
                      for r in range(39, 45) if g(Co, f"K{r}")]
    m["sens"] = {}
    for key, left, cols in (("pgm", "B", "CDEFG"), ("exit", "I", "JKLMN")):
        m["sens"][key] = {"cols": [g(Se, f"{c}6") for c in cols], "rows": [g(Se, f"{left}{r}") for r in range(7, 12)],
                          "grid": [[g(Se, f"{c}{r}") for c in cols] for r in range(7, 12)]}
    peers = []
    for r in range(7, 15):
        if g(Co, f"B{r}"):
            mr = r + 12
            peers.append({"name": g(Co, f"B{r}"), "ticker": g(Co, f"C{r}"), "market_cap": g(Co, f"F{r}"), "ev": g(Co, f"J{r}"),
                          "ev_rev_ltm": g(Co, f"D{mr}"), "ev_rev_ntm": g(Co, f"E{mr}"), "ev_ebitda_ltm": g(Co, f"F{mr}"),
                          "ev_ebitda_ntm": g(Co, f"G{mr}"), "pe_ntm": g(Co, f"H{mr}"), "growth": g(Co, f"I{mr}"),
                          "margin": g(Co, f"J{mr}"), "beta": g(Co, f"K{mr}"), "pe_ltm": g(Co, f"L{mr}")})
    m["peers"] = peers
    stat_cols = {"ev_rev_ltm": "D", "ev_rev_ntm": "E", "ev_ebitda_ltm": "F", "ev_ebitda_ntm": "G", "pe_ntm": "H", "growth": "I", "margin": "J", "pe_ltm": "L"}
    m["peer_stats"] = {name: {k: g(Co, f"{c}{r}") for k, c in stat_cols.items()}
                       for name, r in (("max", 28), ("p75", 29), ("mean", 30), ("median", 31), ("p25", 32), ("min", 33))}
    m["target_multiples"] = {k: g(Co, f"{c}35") for k, c in stat_cols.items()}
    m["comps_implied"] = [{"multiple": g(Co, f"B{r}"), "metric": g(Co, f"D{r}"), "p25": g(Co, f"E{r}"), "median": g(Co, f"F{r}"),
                           "p75": g(Co, f"G{r}"), "price_p25": g(Co, f"H{r}"), "price_median": g(Co, f"I{r}"), "price_p75": g(Co, f"J{r}")}
                          for r in range(39, 45)]
    m["comps_price"] = g(Co, "I46")
    m["own_history_price"] = g(Co, "I48"); m["relative_price"] = g(Co, "I49")
    m["comps_basis"] = "LTM" if g(I, "D77") == 2 else "NTM"
    m["scenarios"] = {}
    for name, col in (("Bear", "H"), ("Base", "I"), ("Bull", "J")):
        m["scenarios"][name] = {k: g(Sc, f"{col}{r}") for k, r in {"rev_cagr": 89, "ebitda_margin_fy5": 90, "g": 91, "multiple": 92,
                                                                  "price_pgm": 93, "price_exit": 94, "pt": 95, "total_return": 96}.items()}
    m["checks"] = {"status": g(Ck, "D4"),
                   "items": [{"check": g(Ck, f"B{r}"), "result": g(Ck, f"D{r}")} for r in list(range(7, 22)) + list(range(23, 27)) if g(Ck, f"B{r}")]}
    m["assumptions"] = {"tax": g(A, "I49"), "capex_pct": g(A, "I48"), "da_pct": g(A, "I47"), "dso": g(A, "I50"), "dio": g(A, "I51"), "dpo": g(A, "I52")}
    return m
