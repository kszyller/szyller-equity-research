"""SEC EDGAR data layer (v2).

ticker -> CIK -> XBRL company facts -> standardized annual financials, latest balance sheet, LTM figures,
company-type classification and data-quality flags.

Rules:
  * Every value records the XBRL concept, period, form, filing date and accession number used.
  * A missing value is never silently replaced by zero: fallbacks are labelled and every gap raises a flag.
"""
import datetime as dt
import gzip
import json
import time
from pathlib import Path
import requests

TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
FACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json"
SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik:010d}.json"
FILING_URL = "https://www.sec.gov/Archives/edgar/data/{cik}/{acc_nodash}/{acc}-index.htm"
ANNUAL_FORMS = {"10-K", "10-K/A", "10-KT", "20-F", "20-F/A", "40-F", "40-F/A"}  # 20-F/40-F: foreign filers reporting in U.S. GAAP (e.g. Arm)


# ----------------------------------------------------------------------------------------------- client
class SecClient:
    """Fetches from SEC, or from a local cache folder (cache/raw/<TICKER>/...) when one is given."""

    def __init__(self, user_agent: str, log, cache_dir=None):
        if "@" not in user_agent:
            raise ValueError("SEC_USER_AGENT must include an email address (SEC rule).")
        self.s = requests.Session()
        self.s.headers.update({"User-Agent": user_agent, "Accept-Encoding": "gzip, deflate"})
        self.log = log
        self.cache = Path(cache_dir) if cache_dir else None
        self._tickers = None

    def _cached(self, name):
        if self.cache:
            p = self.cache / (name + ".json.gz")
            if p.exists():
                with gzip.open(p, "rt", encoding="utf-8") as f:
                    return json.load(f)
        return None

    def _get(self, url):
        for attempt in range(3):
            r = self.s.get(url, timeout=60)
            if r.status_code == 200:
                time.sleep(0.12)  # SEC asks for at most 10 requests per second
                return r.json()
            if r.status_code in (404, 599):  # not filed with XBRL (or not recorded in an offline replay): retrying cannot help
                break
            self.log.warning(f"SEC returned {r.status_code} for {url} (attempt {attempt + 1})")
            time.sleep(1.5)
        r.raise_for_status()

    def same_industry(self, sic, pages=3):
        """CIKs of companies filing 10-Ks under the same SIC industry code (EDGAR company browse).
        A peer source that does not depend on any market-data plan."""
        import re
        if self.cache or not sic:
            return []
        ciks = []
        for start in range(0, pages * 100, 100):
            url = (f"https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&SIC={int(sic):04d}&type=10-K"
                   f"&dateb=&owner=include&start={start}&count=100")
            try:
                r = self.s.get(url, timeout=60)
                time.sleep(0.12)
                if r.status_code != 200:
                    break
                found = [int(x) for x in re.findall(r"(?:<cik>|CIK=)(\d{4,10})", r.text)]
                new = [c for c in dict.fromkeys(found) if c not in ciks]
                ciks += new
                if len(new) < 50:
                    break
            except Exception as e:
                self.log.warning(f"EDGAR industry list for SIC {sic}: {e}")
                break
        return ciks

    def tickers(self):
        if self._tickers is None:
            self._tickers = self._cached("_sec_company_tickers") or self._get(TICKERS_URL)
        return self._tickers

    def lookup(self, query: str):
        """Return (cik, ticker, title). Accepts a ticker or part of a company name."""
        rows = list(self.tickers().values())
        q = query.strip().upper()
        for cand in (q, q.replace(".", "-"), q.replace("-", ".")):
            for row in rows:
                if row["ticker"].upper() == cand:
                    return int(row["cik_str"]), row["ticker"].upper(), row["title"]
        # company name: only for 4+ characters, matched at the start of a word ("apple" -> Apple Inc.), so a short or
        # delisted ticker never lands on an unrelated company whose name merely contains those letters
        import re as _re
        if len(q) >= 4:
            pat = _re.compile(r"(^|[^A-Z0-9])" + _re.escape(q))
            matches = [r for r in rows if pat.search(r["title"].upper())]
            if matches:
                r = min(matches, key=lambda r: (not r["title"].upper().startswith(q), len(r["title"])))
                return int(r["cik_str"]), r["ticker"].upper(), r["title"]
        if _re.fullmatch(r"[A-Z][A-Z0-9.\-]{0,5}", q):
            raise ValueError(f"No company currently trades under the ticker '{query.strip()}' in SEC records. It may have been "
                             "delisted, acquired or renamed; try the company name.")
        raise ValueError(f"No SEC registrant found for '{query}'. Try the ticker or the company's legal name.")

    def predecessor(self, cik: int, sub: dict):
        """A new holding company (e.g. ExxonMobil Holdings Corp, 2026) has no 10-K history of its own: its history sits
        under the predecessor registrant. Found by EDGAR company-name search, confirmed by the same business address
        or phone number and a recent 10-K. Returns (cik, name) or None."""
        import re
        name = (sub or {}).get("name") or ""
        stem = re.sub(r"\b(holdings?|group|corp(oration)?|inc(orporated)?|co(mpany)?|ltd|limited|plc|new|the)\b\.?", " ", name, flags=re.I)
        stem = re.sub(r"[^A-Za-z0-9& ]", " ", stem).split()
        if not stem:
            return None
        queries = list(dict.fromkeys([" ".join(stem), stem[0][:5]]))
        addr = lambda s_: (((s_ or {}).get("addresses") or {}).get("business") or {}).get("street1") or ""
        my_addr, my_phone = addr(sub).upper().strip(), re.sub(r"\D", "", (sub or {}).get("phone") or "")
        seen = set()
        for qq in queries:
            if len(qq) < 3:
                continue
            url = ("https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&company=" + requests.utils.quote(qq)
                   + "&type=10-K&dateb=&owner=include&count=40")
            try:
                r = self.s.get(url, timeout=60)
                time.sleep(0.12)
                if r.status_code != 200:
                    continue
                found = [int(x) for x in re.findall(r"(?:<cik>|CIK=)(\d{4,10})", r.text)]
            except Exception as e:
                self.log.warning(f"EDGAR name search '{qq}': {e}")
                continue
            for c in dict.fromkeys(found):
                if c == cik or c in seen or len(seen) >= 10:
                    continue
                seen.add(c)
                try:
                    s2 = self.submissions(c)
                except Exception:
                    continue
                rec = (s2.get("filings") or {}).get("recent") or {}
                tenk = [d for f, d in zip(rec.get("form", []), rec.get("filingDate", [])) if f in ("10-K", "10-K/A")]
                same = (my_addr and addr(s2).upper().strip() == my_addr) or (
                    my_phone and re.sub(r"\D", "", s2.get("phone") or "") == my_phone)
                if tenk and same and max(tenk) >= (dt.date.today() - dt.timedelta(days=800)).isoformat():
                    return c, s2.get("name")
        return None


    def company_facts(self, cik: int, ticker: str = None):
        return (ticker and self._cached(f"{ticker}/sec_companyfacts")) or self._get(FACTS_URL.format(cik=cik))

    def submissions(self, cik: int, ticker: str = None):
        return (ticker and self._cached(f"{ticker}/sec_submissions")) or self._get(SUBMISSIONS_URL.format(cik=cik))


def merge_facts(old, new):
    """Company facts of a predecessor and its successor in one set (the successor's own filings win on the same period,
    as the newest 'filed' date is used)."""
    out = {"cik": new.get("cik"), "entityName": new.get("entityName"), "facts": {}}
    for src in (old, new):
        for tax, concepts in (src.get("facts") or {}).items():
            T = out["facts"].setdefault(tax, {})
            for name, c in concepts.items():
                C = T.setdefault(name, {"label": c.get("label"), "units": {}})
                for u, rows in (c.get("units") or {}).items():
                    C["units"].setdefault(u, []).extend(rows)
    return out


# ----------------------------------------------------------------------------------------------- facts
def _d(s):
    return dt.date.fromisoformat(s)


def _days(f):
    return (_d(f["end"]) - _d(f["start"])).days if f.get("start") else None


class Facts:
    def __init__(self, facts: dict, cik: int):
        self.f = facts.get("facts", {})
        self.cik = cik
        self.name = facts.get("entityName", "")

    def rows(self, concept, unit="USD", taxonomy="us-gaap"):
        c = self.f.get(taxonomy, {}).get(concept)
        return c.get("units", {}).get(unit, []) if c else []

    def has(self, concept, taxonomy="us-gaap"):
        return concept in self.f.get(taxonomy, {})

    def fiscal_year_labels(self, ends):
        """Company's own fiscal-year label for each period end (from the 10-K that first reported it)."""
        labels = {}
        for concept in ["NetIncomeLoss", "Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax", "OperatingIncomeLoss", "ProfitLoss"]:
            for x in self.rows(concept):
                e = x.get("end")
                if e in ends and x.get("form") in ANNUAL_FORMS and x.get("fp") == "FY" and x.get("fy") and x.get("start") \
                        and 350 <= _days(x) <= 380:
                    cur = labels.get(e)
                    if cur is None or x.get("filed", "") < cur[0]:
                        labels[e] = (x.get("filed", ""), int(x["fy"]))
        out = {}
        for e in ends:
            out[e] = labels[e][1] if e in labels else (_d(e) - dt.timedelta(days=45)).year
        return out

    def annual_period_ends(self, n=5):
        ends = set()
        for concept in ["NetIncomeLoss", "Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax",
                        "OperatingIncomeLoss", "ProfitLoss", "NetCashProvidedByUsedInOperatingActivities"]:
            for x in self.rows(concept):
                if x.get("form") in ANNUAL_FORMS and x.get("start") and 350 <= _days(x) <= 380:
                    ends.add(x["end"])
        return sorted(ends)[-n:]

    def _pick(self, rows, end, kind, start=None):
        """kind: 'annual' (~1 year duration), 'instant', or 'ytd' (duration from `start`)."""
        cands = []
        for x in rows:
            if x.get("end") != end:
                continue
            if kind == "annual" and not (x.get("start") and 350 <= _days(x) <= 380):
                continue
            if kind == "instant" and x.get("start"):
                continue
            if kind == "ytd" and x.get("start") != start:
                continue
            cands.append(x)
        if not cands:
            return None
        cands.sort(key=lambda x: x.get("filed", ""))
        return cands[-1]

    def get(self, concepts, end, kind, unit="USD", taxonomy="us-gaap", start=None):
        for c in concepts:
            x = self._pick(self.rows(c, unit, taxonomy), end, kind, start)
            if x is not None:
                return x["val"], {"concept": f"{taxonomy}:{c}", "end": end, "form": x.get("form"),
                                  "filed": x.get("filed"), "accn": x.get("accn")}
        return None, None

    def instant_dates(self, concepts, unit="USD", not_before=None):
        out = set()
        for c in concepts:
            for x in self.rows(c, unit):
                if not x.get("start") and (not not_before or x["end"] >= not_before):
                    out.add(x["end"])
        return sorted(out)

    def filing_link(self, accn):
        if not accn:
            return ""
        return FILING_URL.format(cik=self.cik, acc_nodash=accn.replace("-", ""), acc=accn)


# ----------------------------------------------------------------------------------------------- concept maps
C = {
    "revenue": ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues", "SalesRevenueNet",
                "RevenueFromContractWithCustomerIncludingAssessedTax", "SalesRevenueGoodsNet", "RevenuesNetOfInterestExpense"],
    "cogs": ["CostOfRevenue", "CostOfGoodsAndServicesSold", "CostOfGoodsSold", "CostOfServices",
             "CostOfGoodsAndServiceExcludingDepreciationDepletionAndAmortization"],
    "gross_profit": ["GrossProfit"],
    "sga": ["SellingGeneralAndAdministrativeExpense"],
    "sm": ["SellingAndMarketingExpense"], "ga": ["GeneralAndAdministrativeExpense"],
    "rd": ["ResearchAndDevelopmentExpense", "ResearchAndDevelopmentExpenseExcludingAcquiredInProcessCost"],
    "ebit": ["OperatingIncomeLoss"],
    "da": ["DepreciationDepletionAndAmortization", "DepreciationAmortizationAndAccretionNet", "DepreciationAndAmortization",
           "DepreciationAmortizationAndOther"],
    "dep": ["Depreciation", "DepreciationNonproduction"], "amort": ["AmortizationOfIntangibleAssets"],
    "interest": ["InterestExpense", "InterestExpenseNonoperating", "InterestExpenseDebt", "InterestAndDebtExpense"],
    "interest_paid": ["InterestPaidNet", "InterestPaid"],
    "pretax": ["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
               "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
               "IncomeLossFromContinuingOperationsBeforeIncomeTaxesDomestic"],
    "tax": ["IncomeTaxExpenseBenefit"],
    "net_income": ["NetIncomeLoss", "NetIncomeLossAvailableToCommonStockholdersBasic", "ProfitLoss"],
    "dil_shares": ["WeightedAverageNumberOfDilutedSharesOutstanding"],
    "cash": ["CashAndCashEquivalentsAtCarryingValue", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents", "Cash"],
    "sti": ["ShortTermInvestments", "MarketableSecuritiesCurrent", "AvailableForSaleSecuritiesDebtSecuritiesCurrent"],
    "ar": ["AccountsReceivableNetCurrent", "ReceivablesNetCurrent"],
    "inventory": ["InventoryNet"],
    "current_assets": ["AssetsCurrent"], "assets": ["Assets"],
    "ap": ["AccountsPayableCurrent", "AccountsPayableAndAccruedLiabilitiesCurrent"],
    "current_liabs": ["LiabilitiesCurrent"],
    "liab_equity": ["LiabilitiesAndStockholdersEquity"],
    "debt_total": ["LongTermDebt", "DebtLongtermAndShorttermCombinedAmount"],
    "debt_lt": ["LongTermDebtNoncurrent", "LongTermDebtAndCapitalLeaseObligations"],
    "debt_cur": ["LongTermDebtCurrent", "DebtCurrent", "LongTermDebtAndCapitalLeaseObligationsCurrent"],
    "debt_next12": ["LongTermDebtMaturitiesRepaymentsOfPrincipalInNextTwelveMonths"],
    "debt_maturities": ["LongTermDebtMaturitiesRepaymentsOfPrincipalInNextTwelveMonths", "LongTermDebtMaturitiesRepaymentsOfPrincipalInYearTwo",
                        "LongTermDebtMaturitiesRepaymentsOfPrincipalInYearThree", "LongTermDebtMaturitiesRepaymentsOfPrincipalInYearFour",
                        "LongTermDebtMaturitiesRepaymentsOfPrincipalInYearFive", "LongTermDebtMaturitiesRepaymentsOfPrincipalAfterYearFive"],
    "st_borrow": ["ShortTermBorrowings"], "cp": ["CommercialPaper"],
    "op_lease_total": ["OperatingLeaseLiability"], "op_lease_cur": ["OperatingLeaseLiabilityCurrent"],
    "op_lease_lt": ["OperatingLeaseLiabilityNoncurrent"],
    "equity": ["StockholdersEquity", "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest"],
    "preferred": ["PreferredStockValue"], "nci": ["MinorityInterest"], "eq_inv": ["EquityMethodInvestments"],
    "cfo": ["NetCashProvidedByUsedInOperatingActivities", "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations"],
    "capex": ["PaymentsToAcquirePropertyPlantAndEquipment", "PaymentsToAcquireProductiveAssets"],
    "sbc": ["ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"],
    "fin_receivables": ["NotesAndLoansReceivableNetNoncurrent", "NotesAndLoansReceivableNetCurrent",
                        "LoansAndLeasesReceivableNetOfDeferredIncome", "LoansAndLeasesReceivableNetReportedAmount",
                        "FinancingReceivableExcludingAccruedInterestAfterAllowanceForCreditLoss"],
}
SHARES_OUT = [("dei", "EntityCommonStockSharesOutstanding"), ("us-gaap", "CommonStockSharesOutstanding")]
OPTIONS_N = ["ShareBasedCompensationArrangementByShareBasedPaymentAwardOptionsOutstandingNumber"]
OPTIONS_K = ["ShareBasedCompensationArrangementByShareBasedPaymentAwardOptionsOutstandingWeightedAverageExercisePrice"]
RSU_N = ["ShareBasedCompensationArrangementByShareBasedPaymentAwardEquityInstrumentsOtherThanOptionsNonvestedNumber"]


def _mm(v):
    return None if v is None else v / 1e6


class Flags(list):
    def add(self, severity, item, message):
        self.append({"severity": severity, "item": item, "message": message})


def _meta(m, note):
    m = dict(m or {})
    m["concept"] = (m.get("concept", "") + f" [{note}]").strip()
    return m


# ----------------------------------------------------------------------------------------------- debt
def debt_at(F, end, kind="instant"):
    """Total debt = long-term (incl. current portion) + short-term borrowings + commercial paper.
    Returns (value or None, meta, note). Returns None unless a long-term debt figure is available
    (a balance sheet with only current debt tagged is treated as incomplete)."""
    v, m = F.get(C["debt_total"], end, kind)
    note = None
    cur_extra = 0.0
    if v is None:
        v1, m1 = F.get(C["debt_lt"], end, kind)
        v2, m2 = F.get(C["debt_cur"], end, kind)
        if v1 is not None and v2 is None:
            v2, m2 = F.get(C["debt_next12"], end, kind)
            if v2 is not None:
                note = "current portion taken from debt maturities due within 12 months"
        if v1 is not None:
            v, m = v1 + (v2 or 0), m1
    if v is None:
        # maturity schedule: principal due in years 1-5 and after (reported in each 10-K debt note)
        parts = [F.get([c], end, kind) for c in C["debt_maturities"]]
        if sum(1 for val, _ in parts if val is not None) >= 3:
            v = sum(val for val, _ in parts if val is not None)
            m = next(mm for val, mm in parts if mm)
            note = "long-term debt from the maturity schedule (principal due by year)"
            if parts[-1][0] is None:
                note += "; amount due after year five is not tagged, so total debt may be understated"
            dc, _ = F.get(["DebtCurrent"], end, kind)
            n12 = parts[0][0] or 0
            if dc and dc > n12:
                cur_extra = dc - n12  # short-term borrowings beyond current maturities
    if v is None:
        return None, None, None
    v += cur_extra
    for key in ("st_borrow", "cp"):
        vv, _ = F.get(C[key], end, kind)
        if vv:
            v += vv
    return v, m, note


# ----------------------------------------------------------------------------------------------- annual statements
def build_financials(F: Facts, log, years=5):
    ends = F.annual_period_ends(years)
    if not ends:
        raise ValueError("No annual report data (10-K, or a U.S. GAAP 20-F/40-F) was found for this registrant in SEC XBRL. "
                         "Typical reasons: it went public recently and has not filed an annual report yet; it reorganized under a "
                         "new holding company whose predecessor could not be identified; or it is a foreign filer reporting under "
                         "IFRS or in a currency other than U.S. dollars, which this model does not cover.")
    out = {"period_ends": ends, "rows": {}, "meta": {}, "flags": Flags(), "fy_labels": F.fiscal_year_labels(ends)}
    flags = out["flags"]

    for end in ends:
        row, meta = {}, {}
        fy = out["fy_labels"][end]

        def put(name, val, m, scale=_mm):
            row[name] = scale(val) if val is not None else None
            meta[name] = m

        A = lambda key, unit="USD": F.get(C[key], end, "annual", unit)
        I = lambda key: F.get(C[key], end, "instant")

        rev, m = A("revenue"); put("revenue", rev, m)
        pretax, m_pt = A("pretax"); put("pretax", pretax, m_pt)
        tax, m = A("tax"); put("tax", tax, m)
        ni, m = A("net_income"); put("net_income", ni, m)
        sh, m = A("dil_shares", "shares"); put("dil_shares", sh, m)

        # interest: reported expense -> cash interest paid (flagged) -> missing
        it, m = A("interest")
        if it is None:
            it, m = A("interest_paid")
            if it is not None:
                m = _meta(m, "cash interest paid used; income statement interest not tagged")
                flags.add("INFO", "interest", f"FY{fy}: interest expense not tagged in XBRL; used cash interest paid")
        put("interest", it, m)

        # EBIT: reported operating income -> pre-tax income + interest expense (flagged)
        ebit, m = A("ebit")
        if ebit is None and pretax is not None:
            ebit = pretax + (it or 0)
            m = _meta(m_pt, "EBIT derived as pre-tax income + interest expense; no operating income line reported")
            flags.add("WARN", "ebit", f"FY{fy}: no operating income line; EBIT = pre-tax income + interest (includes other income)")
        put("ebit", ebit, m)

        sga, m = A("sga")
        if sga is None:
            (sm, m1), (ga, m2) = A("sm"), A("ga")
            if sm is not None or ga is not None:
                sga, m = (sm or 0) + (ga or 0), _meta(m1 or m2, "S&M + G&A")
        rd, m_rd = A("rd")
        put("rd", rd if rd is not None else 0.0, m_rd)

        cogs, m = A("cogs")
        if cogs is None:
            gp, gm = A("gross_profit")
            if gp is not None and rev is not None:
                cogs, m = rev - gp, _meta(gm, "cost = revenue - gross profit")
        if cogs is None and rev is not None and ebit is not None:
            cogs = rev - ebit - (sga or 0) - (rd or 0)
            m = {"concept": "derived: revenue - EBIT - SG&A - R&D (no cost of revenue reported)"}
            flags.add("INFO", "cogs", f"FY{fy}: no cost-of-revenue line; all non-SG&A operating costs treated as cost of revenue")
        put("cogs", cogs, m)
        put("sga", sga if sga is not None else 0.0, m if sga is None else meta.get("sga") or m)
        if sga is None:
            meta["sga"] = {"concept": "not reported (included in cost of revenue)"}

        da, m = A("da")
        if da is None:
            (dep, m1), (am, m2) = A("dep"), A("amort")
            if dep is not None or am is not None:
                da, m = (dep or 0) + (am or 0), _meta(m1 or m2, "Depreciation + amortization")
        put("da", da, m)

        ar, m = I("ar"); put("ar", ar if ar is not None else 0.0, m)
        inv, m = I("inventory"); put("inventory", inv if inv is not None else 0.0, m)
        ca, m_ca = I("current_assets")
        cash, m_cash = I("cash"); sti, _ = I("sti")
        if cash is not None:
            put("cash_sti", cash + (sti or 0), m_cash)
        if ca is not None:
            put("other_ca", ca - (cash or 0) - (sti or 0) - (ar or 0) - (inv or 0),
                _meta(m_ca, "AssetsCurrent - cash - ST investments - AR - inventory"))
        else:
            put("other_ca", 0.0, None)
            flags.add("WARN", "working capital", f"FY{fy}: no classified balance sheet (current assets); working capital incomplete")
        ap, m = I("ap"); put("ap", ap if ap is not None else 0.0, m)
        cl, m_cl = I("current_liabs")
        dcur, _ = I("debt_cur"); stb, _ = I("st_borrow"); cp, _ = I("cp"); olc, _ = I("op_lease_cur")
        if dcur is None:
            dcur, _ = I("debt_next12")
        if cl is not None:
            put("other_cl", cl - (ap or 0) - (dcur or 0) - (stb or 0) - (cp or 0) - (olc or 0),
                _meta(m_cl, "LiabilitiesCurrent - AP - current debt - ST borrowings - CP - current op. leases"))
        else:
            put("other_cl", 0.0, None)
        dbt, m, note = debt_at(F, end)
        put("debt", dbt, _meta(m, note) if note else m)
        if note:
            flags.add("WARN" if "understated" in note else "INFO", "debt", f"FY{fy}: {note}")

        cfo, m = A("cfo"); put("cfo", cfo, m)
        cx, m = A("capex"); put("capex", abs(cx) if cx is not None else None, m)
        sbc, m = A("sbc"); put("sbc", sbc if sbc is not None else 0.0, m)
        eq, _ = I("equity"); row["_equity"] = _mm(eq) if eq is not None else None
        assets, _ = I("assets"); le, _ = I("liab_equity")
        row["_assets"], row["_liab_equity"] = _mm(assets), _mm(le)
        out["rows"][end] = row
        out["meta"][end] = meta

    _fix_share_scale(F, out)
    _quality_checks(out)
    return out


def _fix_share_scale(F, out):
    """Some filers tag share counts already in millions (e.g. 712.2 instead of 712,200,000). Compare the diluted weighted
    average with shares outstanding on the cover page / balance sheet and rescale by 1,000 or 1,000,000 when they are
    clearly in different units; otherwise EPS comes out a million times too large."""
    refs = []
    for tax_, c in SHARES_OUT:
        refs += [x["val"] / 1e6 for x in F.rows(c, "shares", tax_) if not x.get("start") and x.get("val")]
    refs = sorted(r for r in refs if r >= 1)  # a real share count is at least 1 million
    if not refs:
        return
    ref = refs[len(refs) // 2]
    for end, row in out["rows"].items():
        sh = row.get("dil_shares")
        if not sh or sh <= 0 or 0.3 <= sh / ref <= 3:
            continue
        for k in (1e3, 1e6, 1e-3, 1e-6):
            if 0.3 <= sh * k / ref <= 3:
                row["dil_shares"] = sh * k
                out["flags"].add("WARN", "share count", f"FY{out['fy_labels'][end]}: diluted shares reported as {sh:,.4g}m look mis-scaled "
                                 f"vs {ref:,.0f}m shares outstanding; rescaled to {sh * k:,.1f}m")
                break


def _quality_checks(out):
    flags = out["flags"]
    required = ["revenue", "ebit", "da", "pretax", "tax", "net_income", "dil_shares", "cfo", "capex", "debt"]
    for end in out["period_ends"]:
        r, fy = out["rows"][end], out["fy_labels"][end]
        miss = [k for k in required if r.get(k) is None]
        if miss:
            flags.add("ERROR", "missing", f"FY{fy}: no XBRL value for {', '.join(miss)}; left blank, check the 10-K")
        if r.get("debt") and r["debt"] > 100 and not r.get("interest"):
            flags.add("WARN", "interest", f"FY{fy}: ${r['debt']:,.0f}mm of debt but no interest expense found")
        if r.get("debt") and r.get("interest") and r["interest"] / r["debt"] > 0.15:
            flags.add("WARN", "debt", f"FY{fy}: interest is {r['interest'] / r['debt']:.0%} of debt; the debt total is probably incomplete")
        if r.get("revenue") and r.get("cogs") is not None and r.get("ebit") is not None:
            plug = r["revenue"] - r["cogs"] - (r.get("sga") or 0) - (r.get("rd") or 0) - r["ebit"]
            if abs(plug) > 0.05 * r["revenue"]:
                flags.add("WARN", "ebit", f"FY{fy}: other operating items are {plug / r['revenue']:.0%} of revenue; check expense mapping")
        if r.get("pretax") is not None and r.get("tax") is not None and r.get("net_income") is not None:
            gap = r["pretax"] - r["tax"] - r["net_income"]
            if r.get("revenue") and abs(gap) > 0.02 * r["revenue"]:
                flags.add("INFO", "net income", f"FY{fy}: net income differs from pre-tax - tax by ${gap:,.0f}mm "
                                                 "(minority interest, equity income or discontinued operations)")
        if r.get("_assets") and r.get("_liab_equity") and abs(r["_assets"] - r["_liab_equity"]) > 1:
            flags.add("ERROR", "balance sheet", f"FY{fy}: assets do not equal liabilities + equity in the filing data")
    ends = out["period_ends"]
    for p, e in zip(ends[:-1], ends[1:]):
        a, b = out["rows"][p].get("revenue"), out["rows"][e].get("revenue")
        if a and b and (b / a - 1 > 1.0 or b / a - 1 < -0.5):
            flags.add("WARN", "revenue", f"Revenue changed {b / a - 1:+.0%} from FY{out['fy_labels'][p]} to FY{out['fy_labels'][e]} "
                                         "(rapid growth, acquisition, divestiture or restatement?)")


# ----------------------------------------------------------------------------------------------- latest balance sheet
def latest_balance_sheet(F: Facts, fy0_end, flags=None):
    flags = flags if flags is not None else Flags()
    dates = F.instant_dates(C["cash"] + C["current_assets"] + C["assets"], not_before=fy0_end)
    bs_date = dates[-1] if dates else fy0_end
    res = {"date": bs_date, "meta": {}}

    def latest_value(concepts, label):
        """Value at bs_date, else the most recent earlier date >= FY0 (flagged as carried forward)."""
        for d in reversed(F.instant_dates(concepts, not_before=fy0_end) or []):
            v, m = F.get(concepts, d, "instant")
            if v is not None:
                if d != bs_date:
                    flags.add("INFO", label, f"{label}: not tagged on the {bs_date} balance sheet; using {d} value")
                    m = _meta(m, f"carried forward from {d}")
                return v, m
        return None, None

    for k, label in (("cash", "cash"), ("sti", "short-term investments"), ("preferred", "preferred stock"),
                     ("nci", "noncontrolling interest"), ("eq_inv", "equity investments")):
        v, m = latest_value(C[k], label)
        res[k] = _mm(v) if v is not None else 0.0
        res["meta"][k] = m
    # debt: try each balance-sheet date from newest back to FY0
    dbt = None
    for d in reversed(F.instant_dates(C["debt_total"] + C["debt_lt"] + C["debt_cur"] + C["st_borrow"], not_before=fy0_end)):
        dbt, m, note = debt_at(F, d)
        if dbt is not None:
            if d != bs_date:
                flags.add("WARN", "debt", f"Total debt is not tagged on the {bs_date} balance sheet; using {d} (${dbt / 1e6:,.0f}mm)")
                m = _meta(m, f"from {d}")
            if note:
                m = _meta(m, note)
            res["meta"]["debt"] = m
            break
    if dbt is None:
        flags.add("ERROR", "debt", "No total debt found on any balance sheet since FY0; enter it manually")
        res["meta"]["debt"] = None
    res["debt"] = _mm(dbt) if dbt is not None else 0.0
    v, m = F.get(C["op_lease_total"], bs_date, "instant")
    if v is None:
        (v1, m1), (v2, m2) = F.get(C["op_lease_cur"], bs_date, "instant"), F.get(C["op_lease_lt"], bs_date, "instant")
        v = (v1 or 0) + (v2 or 0) if (v1 is not None or v2 is not None) else None
        m = m1 or m2
    res["op_leases"] = _mm(v) if v is not None else 0.0
    res["meta"]["op_leases"] = m
    # shares outstanding: dei cover page -> balance sheet -> latest diluted weighted average
    res["basic_shares"] = None
    best = None
    for tax_, c in SHARES_OUT:
        for x in F.rows(c, "shares", tax_):
            if not x.get("start") and x["end"] >= fy0_end:
                key = (x["end"], x.get("filed", ""))
                if best is None or key > best[0]:
                    best = (key, x, f"{tax_}:{c}")
        if best:
            break
    if best:
        res["basic_shares"] = best[1]["val"] / 1e6
        res["meta"]["basic_shares"] = {"concept": best[2], "end": best[1]["end"], "form": best[1].get("form"),
                                       "filed": best[1].get("filed"), "accn": best[1].get("accn")}
    else:
        rows = [x for x in F.rows(C["dil_shares"][0], "shares") if x.get("start")]
        if rows:
            x = max(rows, key=lambda x: (x["end"], x.get("filed", "")))
            res["basic_shares"] = x["val"] / 1e6
            res["meta"]["basic_shares"] = {"concept": "us-gaap:WeightedAverageNumberOfDilutedSharesOutstanding [fallback]", "end": x["end"],
                                           "form": x.get("form"), "filed": x.get("filed"), "accn": x.get("accn")}
            flags.add("WARN", "shares", "Shares outstanding not on the cover page (multiple share classes?); used diluted weighted average")
        else:
            flags.add("ERROR", "shares", "No share count found; enter shares outstanding manually")
    # scale check: a cover-page count tagged in thousands (e.g. 27,962 for 27,962,000 shares) would make per-share values
    # 1,000x too large; compare with the latest diluted weighted average from the income statement
    dil = [x for x in F.rows(C["dil_shares"][0], "shares") if x.get("start") and x.get("val")]
    if res["basic_shares"] and dil:
        ref = max(dil, key=lambda x: (x["end"], x.get("filed", "")))["val"] / 1e6
        bsh = res["basic_shares"]
        if ref > 0 and not 0.3 <= bsh / ref <= 3:
            for k in (1e3, 1e6, 1e-3, 1e-6):
                if 0.5 <= bsh * k / ref <= 2:
                    res["basic_shares"] = bsh * k
                    flags.add("WARN", "shares", f"Shares outstanding on the cover page ({bsh:,.4g}m) look mis-scaled vs the "
                                                f"{ref:,.1f}m diluted weighted average; rescaled to {bsh * k:,.1f}m")
                    break
    n, m = F.get(OPTIONS_N, fy0_end, "instant", "shares"); res["options"] = _mm(n) if n else 0.0; res["meta"]["options"] = m
    k, m = F.get(OPTIONS_K, fy0_end, "instant", "USD/shares"); res["option_strike"] = k or 0.0; res["meta"]["option_strike"] = m
    r, m = F.get(RSU_N, fy0_end, "instant", "shares"); res["rsus"] = _mm(r) if r else 0.0; res["meta"]["rsus"] = m
    return res


# ----------------------------------------------------------------------------------------------- LTM (for peers)
def _year_back(d):
    """Same calendar day one year earlier (29 February -> 28 February)."""
    try:
        return d.replace(year=d.year - 1)
    except ValueError:
        return d.replace(year=d.year - 1, day=28)


def _ytd_adjustment(F, concept, fy0_end):
    """(current YTD - prior-year YTD) from the latest 10-Q after FY0, for one XBRL concept. None if unavailable."""
    y0 = _d(fy0_end)
    rows = [x for x in F.rows(concept) if x.get("form") == "10-Q" and x.get("start") and _d(x["start"]) > y0]
    if not rows:
        return None, None
    cur = max(rows, key=lambda x: (x["end"], _days(x), x.get("filed", "")))
    s_, e_ = _d(cur["start"]), _d(cur["end"])
    ps, pe = _year_back(s_), _year_back(e_)
    prior = [x for x in F.rows(concept) if x.get("start") and abs((_d(x["start"]) - ps).days) <= 7 and abs((_d(x["end"]) - pe).days) <= 7]
    if not prior:
        return None, None
    return (cur["val"] - prior[-1]["val"]) / 1e6, cur["end"]


def ltm(F: Facts, fin: dict):
    """Last twelve months = FY0 + current YTD - prior YTD, using the same concept (and fallbacks) as the annual figure."""
    fy0 = fin["period_ends"][-1]
    row, meta = fin["rows"][fy0], fin["meta"][fy0]
    out, through = {"as_of": fy0}, fy0

    def one(key):
        nonlocal through
        base = row.get(key)
        m = meta.get(key) or {}
        concept = (m.get("concept") or "").split(" ")[0]
        if base is None or not concept.startswith("us-gaap:"):
            return base
        adj, end = _ytd_adjustment(F, concept.split(":", 1)[1], fy0)
        if adj is None:
            return base
        through = max(through, end)
        return base + adj

    for key in ("revenue", "da", "net_income", "pretax", "interest"):
        out[key] = one(key)
    ebit_meta = (meta.get("ebit") or {}).get("concept", "")
    if "derived" in ebit_meta and out.get("pretax") is not None:
        out["ebit"] = out["pretax"] + (out.get("interest") or 0)
    else:
        out["ebit"] = one("ebit")
    out["as_of"] = through
    return out


# ----------------------------------------------------------------------------------------------- classification
FINANCIAL_SIC = [(6000, 6199, "bank / lender"), (6200, 6299, "broker / asset manager"), (6300, 6411, "insurer"), (6798, 6798, "REIT")]


def classify(F: Facts, submissions: dict, fin: dict):
    sic = int(submissions.get("sic") or 0)
    out = {"sic": sic, "sic_description": submissions.get("sicDescription"), "type": "operating company",
           "supported": True, "note": ""}
    for lo, hi, label in FINANCIAL_SIC:
        if lo <= sic <= hi:
            out.update(type=label, supported=False,
                       note=f"{label.title()}: debt and interest are part of operations, so an EBITDA/DCF model on enterprise value "
                            "does not apply. Use a dividend discount or price-to-book approach instead (not built yet).")
            return out
    fy0 = fin["period_ends"][-1]
    assets = fin["rows"][fy0].get("_assets")
    fr = 0.0
    cutoff = (_d(fy0) - dt.timedelta(days=4 * 365)).isoformat()
    def latest(c):
        rows = [x for x in F.rows(c) if not x.get("start") and cutoff <= x["end"] <= fy0]
        return max(rows, key=lambda x: (x["end"], x.get("filed", "")))["val"] / 1e6 if rows else 0.0
    notes = latest("NotesAndLoansReceivableNetNoncurrent") + latest("NotesAndLoansReceivableNetCurrent")
    loans = max(latest(c) for c in C["fin_receivables"][2:])
    fr = max(notes, loans)
    if not assets:
        rows = [x for x in F.rows("Assets") if not x.get("start") and x["end"] <= fy0]
        assets = max(rows, key=lambda x: x["end"])["val"] / 1e6 if rows else None
    out["fin_receivables"] = fr
    if assets and fr / assets > 0.15:
        out.update(type="industrial with captive finance arm", supported=True,
                   note=(f"Customer financing receivables are {fr / assets:.0%} of assets, so most debt funds loans to customers, "
                         "not operations. Consolidated net debt overstates leverage; the research step should value the industrial "
                         "business and the finance arm separately."))
    if 3711 <= sic <= 3716:  # motor vehicle makers consolidate large lending arms (GM Financial, Ford Credit)
        out["note"] = ((out["note"] + " ") if out["note"] else "") + (
            "Automakers consolidate large finance arms (e.g. GM Financial, Ford Credit): reported EBITDA includes lending income "
            "and leased-vehicle depreciation, so enterprise-value multiples and the DCF mix manufacturing with lending and can "
            "overstate value. Treat the valuation with caution and check it against P/E and price-to-book.")
    return out


def ytd_growth(F: Facts, fin: dict):
    """Revenue growth in the current fiscal year to date vs the same period last year (latest 10-Q).
    Returns (growth, months_covered, period_end) or (None, 0, None)."""
    fy0 = fin["period_ends"][-1]
    concept = ((fin["meta"][fy0].get("revenue") or {}).get("concept") or "").split(" ")[0]
    if not concept.startswith("us-gaap:"):
        return None, 0, None
    c = concept.split(":", 1)[1]
    y0 = _d(fy0)
    rows = [x for x in F.rows(c) if x.get("form") == "10-Q" and x.get("start") and _d(x["start"]) > y0]
    if not rows:
        return None, 0, None
    cur = max(rows, key=lambda x: (x["end"], _days(x)))
    s_, e_ = _d(cur["start"]), _d(cur["end"])
    if (s_ - y0).days > 10:  # not a year-to-date figure
        return None, 0, None
    ps, pe = _year_back(s_), _year_back(e_)
    prior = [x for x in F.rows(c) if x.get("start") and abs((_d(x["start"]) - ps).days) <= 7 and abs((_d(x["end"]) - pe).days) <= 7]
    if not prior or not prior[-1]["val"]:
        return None, 0, None
    return cur["val"] / prior[-1]["val"] - 1, round(_days(cur) / 30.4), cur["end"]
