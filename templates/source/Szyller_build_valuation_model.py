"""Integrated equity valuation template: DCF (perpetuity growth + exit multiple), trading comps,
scenarios, sensitivity and football field. All outputs are live formulas driven by blue input cells."""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

# ---------------- style ----------------
FONT = "Calibri"  # Excel's standard font
NAVY, BLUE_IN, GREEN, TINT, GRAYF = "1B2A47", "0000FF", "008000", "E8EEF7", "F2F2F2"
F_MONEY = '#,##0;(#,##0);"-"'
F_MONEY1 = '#,##0.0;(#,##0.0);"-"'
F_PS = '$#,##0.00;($#,##0.00);"-"'
F_PCT = '0.0%;(0.0%);"-"'
F_PCT2 = '0.00%;(0.00%);"-"'
F_MULT = '0.0"x";(0.0"x");"-"'
F_DAYS = '0.0;(0.0);"-"'
F_NUM2 = '0.00;(0.00);"-"'
F_DATE = 'mmm d, yyyy'
thin = Side(style="thin", color="BFBFBF")
med = Side(style="medium", color=NAVY)

def font(color="000000", bold=False, italic=False, size=10):
    return Font(name=FONT, color=color, bold=bold, italic=italic, size=size)

def put(ws, ref, value, fmt=None, kind=None, bold=False, italic=False, fill=None, align=None, size=10, color=None):
    c = ws[ref]
    c.value = value
    if kind is None:
        if isinstance(value, str) and value.startswith("="):
            kind = "link" if "!" in value else "calc"
        else:
            kind = "label"
    col = {"input": BLUE_IN, "link": GREEN, "calc": "000000", "label": "000000"}[kind]
    if color: col = color
    c.font = font(col, bold, italic, size)
    if fmt: c.number_format = fmt
    if fill: c.fill = PatternFill("solid", fgColor=fill)
    if align: c.alignment = Alignment(horizontal=align, vertical="center")
    return c

def inp(ws, ref, value, fmt=None, key=False):
    return put(ws, ref, value, fmt, kind="input", fill="FFFF00" if key else None)

def header_bar(ws, row, c1, c2, text=None):
    for ci in range(c1, c2 + 1):
        cell = ws.cell(row=row, column=ci)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = font("FFFFFF", True)
    if text:
        ws.cell(row=row, column=c1).value = text

def section(ws, ref, text):
    put(ws, ref, text, bold=True, color=NAVY, size=11)

def title(ws, text, sub=None):
    put(ws, "B1", text, bold=True, color=NAVY, size=14)
    put(ws, "B2", sub or '=Inputs!$D$5&" ("&Inputs!$D$6&")  |  "&Inputs!$D$11', italic=True, color="595959")
    ws.sheet_view.showGridLines = True

def widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v

def topline(ws, row, c1, c2):
    for ci in range(c1, c2 + 1):
        cell = ws.cell(row=row, column=ci)
        cell.border = Border(top=thin)

HIST = ["D", "E", "F", "G", "H"]      # FY-4 .. FY0 (actuals)
FC = ["I", "J", "K", "L", "M"]        # FY1 .. FY5 (forecast)
ALL = HIST + FC
def prev(col): return chr(ord(col) - 1)

wb = Workbook()
names = ["Cover", "Summary", "Inputs", "Historicals", "Assumptions", "Model", "WACC", "DCF",
         "Sensitivity", "Comps", "Scenarios", "Checks", "Sources"]
ws0 = wb.active; ws0.title = names[0]
S = {names[0]: ws0}
for n in names[1:]:
    S[n] = wb.create_sheet(n)
for ws in S.values():
    ws.sheet_properties.tabColor = NAVY if ws.title in ("Cover", "Summary") else ("0000FF" if ws.title in ("Inputs", "Historicals", "Assumptions", "Comps") else "7F7F7F")

def year_headers(ws, row, cols=ALL, c1=2, c2=13):
    header_bar(ws, row, c1, c2)
    ws.cell(row=row, column=c1).value = "Fiscal year"
    for i, col in enumerate(cols):
        if col in HIST:
            k = HIST.index(col)
            f = f'="FY"&(Inputs!$D$12-{4 - k})&"A"' if k < 4 else '="FY"&Inputs!$D$12&"A"'
        else:
            k = FC.index(col)
            f = f'="FY"&(Inputs!$D$12+{k + 1})&"E"'
        c = ws[f"{col}{row}"]; c.value = f
        c.font = font("FFFFFF", True); c.alignment = Alignment(horizontal="right")

# =====================================================================================
# INPUTS
# =====================================================================================
ws = S["Inputs"]
title(ws, "Inputs", "Blue cells are inputs. Yellow cells are key assumptions. Units: $ in millions, except per-share data.")
widths(ws, {"A": 2, "B": 46, "C": 2, "D": 18, "E": 2, "F": 70})
header_bar(ws, 4, 2, 6); ws["B4"] = "Company"; ws["D4"] = "Value"; ws["F4"] = "Notes / source"
rows = [
    (5, "Company name", "Sample Industrial Co.", None, False, "Illustrative sample data. Replace with the company being valued."),
    (6, "Ticker", "SMPL", None, False, ""),
    (7, "Exchange", "NYSE", None, False, ""),
    (8, "Sector", "Industrials", None, False, ""),
    (9, "Industry", "Industrial Machinery", None, False, ""),
    (10, "Currency", "USD", None, False, ""),
    (11, "Units", "$ in millions, except per-share data", None, False, ""),
    (12, "Last completed fiscal year (FY0)", 2025, "0", False, "Most recent fiscal year with a filed 10-K"),
    (13, "FY0 fiscal year-end date", dt.date(2025, 12, 31), F_DATE, False, "From the 10-K cover page"),
    (14, "Valuation date", dt.date(2026, 11, 25), F_DATE, True, "Date of the share price; must fall within the first forecast year"),
    (15, "Scenario (1 = Bear, 2 = Base, 3 = Bull)", 2, "0", True, "Switches every forecast driver on the Assumptions tab"),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")
put(ws, "D16", '=CHOOSE(D15,"Bear case","Base case","Bull case")', bold=True)
put(ws, "B16", "Active scenario")

header_bar(ws, 18, 2, 6, "Market data"); ws["D18"] = "Value"
rows = [
    (19, "Current share price ($)", 58.00, F_PS, True, "Closing price on the valuation date"),
    (20, "Basic shares outstanding (mm)", 200.0, F_MONEY1, False, "Latest 10-Q / 10-K cover page"),
    (21, "Options outstanding (mm)", 8.0, F_MONEY1, False, "Equity compensation note"),
    (22, "Weighted average exercise price ($)", 35.00, F_PS, False, "Equity compensation note"),
    (23, "RSUs / PSUs outstanding (mm)", 3.0, F_MONEY1, False, "Equity compensation note"),
    (24, "Convertible / other dilutive shares (mm)", 0.0, F_MONEY1, False, "If-converted shares for in-the-money convertibles"),
    (25, "52-week low ($)", 44.00, F_PS, False, ""),
    (26, "52-week high ($)", 63.00, F_PS, False, ""),
    (27, "Analyst price target: low ($)", 52.00, F_PS, False, "Consensus range from news or data provider"),
    (28, "Analyst price target: high ($)", 75.00, F_PS, False, ""),
    (29, "Average daily volume (mm shares)", 1.5, F_MONEY1, False, "3-month average"),
    (30, "Annual dividend per share ($)", 0.80, F_PS, False, ""),
    (31, "Beta (reported, levered)", 1.10, F_NUM2, True, "5-year monthly vs. S&P 500 from data provider"),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")

header_bar(ws, 33, 2, 6, "Balance sheet items for the equity bridge (latest balance sheet)"); ws["D33"] = "Value"
rows = [
    (34, "Balance sheet date", dt.date(2026, 9, 30), F_DATE, False, "Latest 10-Q"),
    (35, "Cash and cash equivalents", 450.0, F_MONEY, False, ""),
    (36, "Short-term investments", 50.0, F_MONEY, False, ""),
    (37, "Total debt (short-term + long-term)", 1040.0, F_MONEY, False, "Include current portion and finance leases"),
    (38, "Operating lease liabilities", 150.0, F_MONEY, False, "Current + non-current"),
    (39, "Include operating leases as debt? (1 = yes, 0 = no)", 0, "0", False, "Keep 0 unless lease cost is excluded from EBITDA"),
    (40, "Preferred stock", 0.0, F_MONEY, False, ""),
    (41, "Noncontrolling interest", 20.0, F_MONEY, False, ""),
    (42, "Equity-method & other non-operating investments", 30.0, F_MONEY, False, "Added back because their income is not in EBITDA"),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")
put(ws, "B43", "Less: captive finance debt excluded from net debt")
inp(ws, "D43", 0.0, F_MONEY)
put(ws, "F43", "Finance-arm debt that funds customer loans (e.g. Cat Financial); its interest is already inside EBIT. 0 for normal companies", italic=True, color="595959")
put(ws, "B44", "Net debt & other claims (EV to equity bridge)", bold=True)
put(ws, "D44", "=D37-D43+D38*D39+D40+D41-D35-D36-D42", F_MONEY, bold=True)
put(ws, "F44", "Debt (excl. captive finance) + leases (if included) + preferred + NCI - cash - short-term investments - investments", italic=True, color="595959")

header_bar(ws, 45, 2, 6, "Cost of capital"); ws["D45"] = "Value"
rows = [
    (46, "Risk-free rate (10-year U.S. Treasury)", 0.05, F_PCT2, True, "FRED series DGS10 on the valuation date (approx. 5.0% in Nov 2026)"),
    (47, "Equity risk premium", 0.042, F_PCT2, True, "Damodaran implied ERP, Oct 1, 2026: 4.20%"),
    (48, "Size / company-specific premium", 0.0, F_PCT2, False, "Usually 0% for large caps; justify any premium"),
    (49, "Beta to use (1 = reported, 2 = relevered peer median)", 1, "0", True, "Peer beta build is on the WACC tab"),
    (50, "Pre-tax cost of debt", 0.058, F_PCT2, True, "Yield to maturity on the company's bonds, or interest / average debt (see Historicals)"),
    (51, "Marginal tax rate", 0.21, F_PCT, False, "U.S. federal statutory rate; add state taxes if material"),
    (52, "Capital structure (1 = current market values, 2 = target)", 1, "0", False, ""),
    (53, "Target debt / total capital", 0.15, F_PCT, False, "Used only when option 2 is selected"),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")

header_bar(ws, 55, 2, 6, "DCF settings"); ws["D55"] = "Value"
rows = [
    (56, "Mid-year discounting convention (1 = yes, 0 = no)", 1, "0", False, "Assumes cash arrives evenly through each year"),
    (57, "Days in year (working capital)", 365, "0", False, ""),
    (58, "Sensitivity step: WACC", 0.005, F_PCT2, False, ""),
    (59, "Sensitivity step: terminal growth", 0.0025, F_PCT2, False, ""),
    (60, "Sensitivity step: exit multiple", 1.0, F_MULT, False, ""),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")

header_bar(ws, 62, 2, 6, "Price target weighting and rating"); ws["D62"] = "Value"
rows = [
    (63, "Weight: DCF, perpetuity growth (Gordon Growth)", 0.30, F_PCT, True, "Primary method gets 50-60%; cross-checks share the rest. Must total 100%"),
    (64, "Weight: DCF, exit multiple", 0.20, F_PCT, True, "Both DCFs share one cash flow forecast"),
    (65, "Weight: trading comparables", 0.50, F_PCT, True, "Sample: comps primary (mature industrial with a deep peer set)"),
    (66, "Buy if expected 12-month total return is at least", 0.15, F_PCT, False, "Total return = price change to target + dividends; matches the report's rating definitions"),
    (67, "Sell if expected 12-month total return is at or below", -0.10, F_PCT, False, ""),
    (68, "Comps weight: EV / NTM EBITDA", 0.50, F_PCT, False, "Weights must total 100%"),
    (69, "Comps weight: P / NTM EPS", 0.25, F_PCT, False, ""),
    (70, "Comps weight: EV / NTM revenue", 0.25, F_PCT, False, ""),
]
for r, lab, v, f, key, note in rows:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, f, key); put(ws, f"F{r}", note, italic=True, color="595959")
put(ws, "B71", "Weights check (price target / comps)"); put(ws, "D71", '=TEXT(SUM(D63:D65),"0%")&" / "&TEXT(SUM(D68:D70),"0%")')
put(ws, "B72", "Price target horizon (months)"); inp(ws, "D72", 12, "0"); put(ws, "F72", "Sell-side convention: 12 months", italic=True, color="595959")
put(ws, "B73", "Primary method and weighting rationale"); inp(ws, "D73", "Trading comps (EV/EBITDA) primary: mature industrial with 6 close peers; DCFs as cross-checks")
put(ws, "B74", "Prepared by"); inp(ws, "D74", "Kacper Szyller")
put(ws, "B75", "Author credentials"); inp(ws, "D75", "B.S. Mechanical Engineering (2027), B.A. Economics (2028), University of Notre Dame")
put(ws, "B76", "Purpose of this analysis"); inp(ws, "D76", "Personal research")
put(ws, "F76", "e.g. Personal research, or a course / employer name", italic=True, color="595959")
put(ws, "B77", "Comps basis (1 = NTM consensus, 2 = LTM actuals)"); inp(ws, "D77", 1, "0", key=True)
put(ws, "F77", "Use 2 when consensus estimates are unavailable, so peers and the company are measured on the same basis", italic=True, color="595959")
header_bar(ws, 79, 2, 6, "Company metrics for comps (same basis as peers) and outlier screens"); ws["D79"] = "Value"
for r, lab, f, note in [
    (80, "Company NTM revenue ($mm), consensus", F_MONEY, "Blank = model FY1 forecast. Filled with time-weighted consensus, the same way as for peers"),
    (81, "Company NTM EBITDA ($mm), consensus", F_MONEY, "Blank = model FY1 forecast"),
    (82, "Company NTM EPS ($), consensus", F_PS, "Blank = model FY1 forecast. Same EPS definition as the peers' consensus"),
    (86, "Company LTM revenue ($mm)", F_MONEY, "Blank = last fiscal year. Filled with last-twelve-months from the latest 10-Q, like peers"),
    (87, "Company LTM EBITDA ($mm)", F_MONEY, "Blank = last fiscal year"),
    (88, "Company LTM diluted EPS ($)", F_PS, "Blank = last fiscal year")]:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", None, f); put(ws, f"F{r}", note, italic=True, color="595959")
for r, lab, v, note in [
    (83, "Max meaningful EV / EBITDA (x)", 60, "Peer multiples above this are shown as NM and excluded (outliers distort the percentiles)"),
    (84, "Max meaningful P / E (x)", 80, "Same screen for P/E"),
    (85, "Max meaningful EV / revenue (x)", 30, "Same screen for EV/revenue")]:
    put(ws, f"B{r}", lab); inp(ws, f"D{r}", v, F_MULT); put(ws, f"F{r}", note, italic=True, color="595959")
put(ws, "B89", "DCF horizon for the perpetuity method (5 or 10 years)"); inp(ws, "D89", 10, "0", key=True)
put(ws, "F89", "10 = years 6-10 fade revenue growth from the year-5 rate to the terminal rate before the Gordon Growth value (standard for growing companies); 5 = classic five-year DCF", italic=True, color="595959")
put(ws, "B91", "Own history: median EV / EBITDA at last 5 fiscal year-ends"); inp(ws, "D91", None, F_MULT)
put(ws, "B92", "Own history: median P / E at last 5 fiscal year-ends"); inp(ws, "D92", None, F_MULT)
put(ws, "F91", "Filled by the app from year-end prices and reported 10-K figures, so it is applied to reported LTM EBITDA and EPS; reference bar on the football field (not weighted)", italic=True, color="595959")
put(ws, "B93", "Own-history share of relative valuation"); inp(ws, "D93", 0, F_PCT)
put(ws, "F93", "Set by the app: 35% when the company's year-end multiples were stable over 5 years, 20% when moderately stable, else 0%", italic=True, color="595959")
put(ws, "B94", "Adjust the company regression beta toward 1.0 (Blume: 0.67 x raw + 0.33; 1 = yes, 0 = raw)"); inp(ws, "D94", 1, "0", key=True)
put(ws, "F94", "Applies to the company's own regression beta (Bloomberg practice). The bottom-up peer median is not adjusted again: averaging many betas already removes most of the estimation error (Damodaran)", italic=True, color="595959")
put(ws, "B95", "What-if: WACC adjustment (+/- percentage points)"); inp(ws, "D95", 0, F_PCT2)
put(ws, "F95", "0 in every normal run; the app's what-if panel uses it to test a higher or lower discount rate", italic=True, color="595959")
header_bar(ws, 97, 2, 6, "Return on capital and quality adjustments"); ws["D97"] = "Value"
put(ws, "B98", "Historical return on invested capital (median, last 3 fiscal years)"); inp(ws, "D98", None, F_PCT)
put(ws, "F98", "Filled by the app: NOPAT / average invested capital (equity + debt - cash, excluding captive-finance debt) from 10-K figures", italic=True, color="595959")
put(ws, "B99", "Cap on return on new invested capital (RONIC)"); inp(ws, "D99", 0.40, F_PCT)
put(ws, "F99", "Keeps one-off or buyback-inflated returns (tiny book equity) from implying almost zero reinvestment", italic=True, color="595959")
put(ws, "B100", "RONIC used in steady state", bold=True)
put(ws, "D100", '=IF(ISNUMBER(D98),MAX(WACC!$D$28,MIN(D99,D98)),WACC!$D$28)', F_PCT, bold=True)
put(ws, "F100", "Historical ROIC, floored at WACC (competition can't push returns below the cost of capital forever) and capped at D99", italic=True, color="595959")
put(ws, "B101", "Value-driver reinvestment in stage 2 and terminal value (1 = yes, 0 = hold year-5 FCF margin)"); inp(ws, "D101", 1, "0", key=True)
put(ws, "F101", "McKinsey value-driver formula: free cash flow = NOPAT x (1 - growth / RONIC). High-return businesses need less reinvestment to grow", italic=True, color="595959")
put(ws, "B102", "Adjust peer multiples for growth and margin differences (1 = yes, 0 = plain median)"); inp(ws, "D102", 1, "0", key=True)
put(ws, "F102", "Peer multiple regressed on NTM growth (EV/EBITDA, P/E) or EBITDA margin (EV/revenue); adjustment scaled by R-squared and kept inside the peer range", italic=True, color="595959")
put(ws, "F73", "One sentence quoted in the report: the valuation method must be clearly explained (FINRA Rule 2241)", italic=True, color="595959")

# =====================================================================================
# HISTORICALS
# =====================================================================================
ws = S["Historicals"]
title(ws, "Historical Financials")
widths(ws, {"A": 2, "B": 44, "C": 10, **{c: 12 for c in HIST}, "I": 3, "J": 60})
year_headers(ws, 4, HIST, 2, 8)
put(ws, "C4", "Units", bold=True, color="FFFFFF")
hist_data = {
    7: ("Revenue", [4000, 4320, 4580, 4900, 5250]),
    8: ("Cost of revenue", [2440, 2610, 2740, 2920, 3120]),
    10: ("Selling, general & administrative", [640, 690, 720, 760, 800]),
    11: ("Research & development", [200, 215, 230, 245, 262]),
    12: ("Operating income (EBIT), as reported", [680, 760, 840, 920, 1010]),
    14: ("Depreciation & amortization (cash flow statement)", [160, 170, 180, 190, 205]),
    16: ("Interest expense", [60, 58, 62, 65, 63]),
    17: ("Pre-tax income", [620, 702, 778, 855, 947]),
    18: ("Income tax expense", [136, 154, 171, 188, 208]),
    19: ("Net income attributable to common", [484, 548, 607, 667, 739]),
    20: ("Diluted weighted average shares (mm)", [206, 205, 204, 203, 202]),
    24: ("Accounts receivable", [600, 650, 690, 735, 790]),
    25: ("Inventory", [480, 510, 530, 560, 600]),
    26: ("Other current assets (excl. cash & investments)", [120, 125, 135, 140, 150]),
    27: ("Accounts payable", [330, 350, 365, 390, 415]),
    28: ("Accrued & other current liabilities (excl. debt)", [280, 300, 320, 340, 365]),
    29: ("Total debt (year-end)", [1100, 1050, 1150, 1100, 1050]),
    32: ("Cash from operations", [600, 650, 720, 780, 860]),
    33: ("Capital expenditures (enter as positive)", [200, 215, 225, 240, 260]),
    34: ("Stock-based compensation", [40, 45, 50, 55, 60]),
}
section(ws, "B6", "Income statement")
section(ws, "B23", "Balance sheet (year-end)")
section(ws, "B31", "Cash flow statement")
for r, (lab, vals) in hist_data.items():
    put(ws, f"B{r}", lab); put(ws, f"C{r}", "$mm" if r != 20 else "mm", color="7F7F7F")
    for col, v in zip(HIST, vals):
        inp(ws, f"{col}{r}", v, F_MONEY)
def hrow(r, lab, f, fmt, unit, bold=False, note=None):
    put(ws, f"B{r}", lab, bold=bold); put(ws, f"C{r}", unit, color="7F7F7F")
    for col in HIST:
        put(ws, f"{col}{r}", f(col), fmt, bold=bold)
    if note: put(ws, f"J{r}", note, italic=True, color="595959")
hrow(9, "Gross profit", lambda c: f"={c}7-{c}8", F_MONEY, "$mm", True)
hrow(13, "Other operating expense, net (derived)", lambda c: f"={c}9-{c}10-{c}11-{c}12", F_MONEY, "$mm",
     note="Plug so that gross profit - SG&A - R&D - other = reported EBIT")
hrow(15, "EBITDA", lambda c: f"={c}12+{c}14", F_MONEY, "$mm", True)
hrow(21, "Diluted EPS ($)", lambda c: f'=IF({c}20=0,"",{c}19/{c}20)', F_PS, "$")
hrow(30, "Net working capital (operating)", lambda c: f"={c}24+{c}25+{c}26-{c}27-{c}28", F_MONEY, "$mm", True,
     note="AR + inventory + other current assets - AP - accrued & other current liabilities")
hrow(35, "Free cash flow (CFO - CapEx)", lambda c: f"={c}32-{c}33", F_MONEY, "$mm", True)
section(ws, "B37", "Ratios (used to set forecast assumptions)")
D = "Inputs!$D$57"
ratio_rows = [
    (38, "Revenue growth", lambda c: '=""' if c == "D" else f'=IF(N({prev(c)}7)=0,"",{c}7/{prev(c)}7-1)', F_PCT, "%"),
    (39, "Gross margin", lambda c: f'=IF(N({c}7)=0,"",{c}9/{c}7)', F_PCT, "%"),
    (40, "SG&A % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}10/{c}7)', F_PCT, "%"),
    (41, "R&D % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}11/{c}7)', F_PCT, "%"),
    (42, "Other operating expense % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}13/{c}7)', F_PCT, "%"),
    (43, "EBIT margin", lambda c: f'=IF(N({c}7)=0,"",{c}12/{c}7)', F_PCT, "%"),
    (44, "EBITDA margin", lambda c: f'=IF(N({c}7)=0,"",{c}15/{c}7)', F_PCT, "%"),
    (45, "D&A % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}14/{c}7)', F_PCT, "%"),
    (46, "CapEx % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}33/{c}7)', F_PCT, "%"),
    (47, "Effective tax rate", lambda c: f'=IF(N({c}17)<=0,"",{c}18/{c}17)', F_PCT, "%"),
    (48, "Days sales outstanding (DSO)", lambda c: f'=IF(N({c}7)=0,"",{c}24/{c}7*{D})', F_DAYS, "days"),
    (49, "Days inventory outstanding (DIO)", lambda c: f'=IF(N({c}8)=0,"",{c}25/{c}8*{D})', F_DAYS, "days"),
    (50, "Days payable outstanding (DPO)", lambda c: f'=IF(N({c}8)=0,"",{c}27/{c}8*{D})', F_DAYS, "days"),
    (51, "Other current assets % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}26/{c}7)', F_PCT, "%"),
    (52, "Accrued & other current liabilities % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}28/{c}7)', F_PCT, "%"),
    (53, "Net working capital % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}30/{c}7)', F_PCT, "%"),
    (54, "Interest expense / average debt", lambda c: '=""' if c == "D" else f'=IF(N({prev(c)}29)+N({c}29)=0,"",{c}16/AVERAGE({prev(c)}29,{c}29))', F_PCT, "%"),
    (55, "FCF conversion (FCF / net income)", lambda c: f'=IF(N({c}19)<=0,"",{c}35/{c}19)', F_PCT, "%"),
    (56, "Stock-based compensation % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}34/{c}7)', F_PCT, "%"),
]
for r, lab, f, fmt, unit in ratio_rows:
    hrow(r, lab, f, fmt, unit)
put(ws, "J12", "Enter as reported on the income statement", italic=True, color="595959")
put(ws, "J14", "Use the cash flow statement figure (includes D&A inside COGS and SG&A)", italic=True, color="595959")
put(ws, "J58", "Leave a whole column blank if fewer than 5 years are available; ratios will show blank.", italic=True, color="595959")

# =====================================================================================
# ASSUMPTIONS (scenario drivers)
# =====================================================================================
ws = S["Assumptions"]
title(ws, "Forecast Assumptions")
widths(ws, {"A": 2, "B": 44, "C": 11, **{c: 11 for c in ALL}, "N": 3, "O": 58})
year_headers(ws, 4)
put(ws, "C4", "3-yr avg", bold=True, color="FFFFFF")
put(ws, "B5", '="Active case: "&Inputs!$D$16&"  (change it on the Inputs tab, cell D15)"', bold=True, color="C00000")
# driver rows and their historical source rows
drivers = [  # (offset, label, hist row on Historicals, fmt)
    (0, "Revenue growth", 38, F_PCT),
    (1, "Gross margin", 39, F_PCT),
    (2, "SG&A % of revenue", 40, F_PCT),
    (3, "R&D % of revenue", 41, F_PCT),
]
ACT, BEAR, BASE, BULL = 8, 16, 26, 36   # first row of each block
case_vals = {
    BEAR: [[0.03, 0.03, 0.025, 0.025, 0.02], [0.395] * 5, [0.155] * 5, [0.052] * 5, 0.020, 9.0],
    BASE: [[0.07, 0.065, 0.06, 0.055, 0.05], [0.408, 0.410, 0.412, 0.414, 0.415], [0.151, 0.150, 0.149, 0.148, 0.147], [0.050] * 5, 0.030, 11.0],
    BULL: [[0.10, 0.095, 0.09, 0.08, 0.07], [0.415, 0.418, 0.421, 0.424, 0.425], [0.148, 0.146, 0.144, 0.142, 0.140], [0.048] * 5, 0.035, 13.0],
}
def hist_links(r, hrow_):
    for col in HIST:
        put(ws, f"{col}{r}", f"=Historicals!{col}{hrow_}", F_PCT)
    put(ws, f"C{r}", f'=IFERROR(AVERAGE(F{r}:H{r}),"")', F_PCT, color="595959")

header_bar(ws, ACT - 1, 2, 13, "Active case (feeds the model)")
for off, lab, hr, fmt in drivers:
    r = ACT + off
    put(ws, f"B{r}", lab, bold=True); hist_links(r, hr)
    for col in FC:
        put(ws, f"{col}{r}", f"=CHOOSE(Inputs!$D$15,{col}{BEAR + off},{col}{BASE + off},{col}{BULL + off})", fmt, bold=True)
put(ws, f"B{ACT + 4}", "Terminal growth rate (perpetuity method)", bold=True)
put(ws, f"I{ACT + 4}", f"=CHOOSE(Inputs!$D$15,I{BEAR + 4},I{BASE + 4},I{BULL + 4})", F_PCT2, bold=True)
put(ws, f"B{ACT + 5}", "Exit multiple (EV / final-year EBITDA)", bold=True)
put(ws, f"I{ACT + 5}", f"=CHOOSE(Inputs!$D$15,I{BEAR + 5},I{BASE + 5},I{BULL + 5})", F_MULT, bold=True)
put(ws, f"O{ACT}", "Formulas: pick the Bear, Base or Bull row below. Do not type here.", italic=True, color="595959")

for start, name, rationale in [(BEAR, "Bear case", "[Why growth or margins could disappoint]"),
                               (BASE, "Base case", "[Most likely outcome: guidance, consensus, history]"),
                               (BULL, "Bull case", "[What has to go right]")]:
    header_bar(ws, start - 1, 2, 13, name + " (inputs)")
    g, gm, sga, rd, tg, mult = case_vals[start]
    for off, lab, hr, fmt in drivers:
        r = start + off
        put(ws, f"B{r}", lab)
        for col, v in zip(FC, [g, gm, sga, rd][off]):
            inp(ws, f"{col}{r}", v, fmt)
    put(ws, f"B{start + 4}", "Terminal growth rate"); inp(ws, f"I{start + 4}", tg, F_PCT2, key=True)
    put(ws, f"B{start + 5}", "Exit multiple (EV / EBITDA)"); inp(ws, f"I{start + 5}", mult, F_MULT, key=True)
    put(ws, f"B{start + 6}", "Rationale / source"); inp(ws, f"C{start + 6}", rationale)
    put(ws, f"O{start}", "Each row: one sentence on the source (guidance, consensus, history) in Sources tab", italic=True, color="595959")

OP = 46  # operating drivers (same in every case)
header_bar(ws, OP - 1, 2, 13, "Operating drivers (all cases)")
op_rows = [
    (OP + 0, "Other operating expense % of revenue", 42, F_PCT, [0.011] * 5),
    (OP + 1, "D&A % of revenue", 45, F_PCT, [0.039] * 5),
    (OP + 2, "CapEx % of revenue", 46, F_PCT, [0.049, 0.049, 0.048, 0.047, 0.046]),
    (OP + 3, "Tax rate on EBIT (cash tax rate)", 47, F_PCT, [0.22] * 5),
    (OP + 4, "Days sales outstanding (DSO)", 48, F_DAYS, [55.0] * 5),
    (OP + 5, "Days inventory outstanding (DIO)", 49, F_DAYS, [70.0] * 5),
    (OP + 6, "Days payable outstanding (DPO)", 50, F_DAYS, [48.0] * 5),
    (OP + 7, "Other current assets % of revenue", 51, F_PCT, [0.029] * 5),
    (OP + 8, "Accrued & other current liabilities % of revenue", 52, F_PCT, [0.070] * 5),
]
for r, lab, hr, fmt, vals in op_rows:
    put(ws, f"B{r}", lab)
    for col in HIST:
        put(ws, f"{col}{r}", f"=Historicals!{col}{hr}", fmt)
    put(ws, f"C{r}", f'=IFERROR(AVERAGE(F{r}:H{r}),"")', fmt, color="595959")
    for col, v in zip(FC, vals):
        inp(ws, f"{col}{r}", v, fmt)
r = OP + 9
put(ws, f"B{r}", "Interest expense ($mm, for EPS only)")
for col in HIST: put(ws, f"{col}{r}", f"=Historicals!{col}16", F_MONEY)
for col in FC: inp(ws, f"{col}{r}", 62.0, F_MONEY)
r = OP + 10
put(ws, f"B{r}", "Diluted shares (mm, for EPS only)")
for col in HIST: put(ws, f"{col}{r}", f"=Historicals!{col}20", F_MONEY1)
for col in FC: put(ws, f"{col}{r}", "=DCF!$D$58", F_MONEY1)
put(ws, f"O{r}", "Linked to today's fully diluted shares; overwrite with a buyback forecast if needed", italic=True, color="595959")
put(ws, f"O{OP + 3}", "Interest is excluded: unlevered FCF uses tax on EBIT", italic=True, color="595959")

# =====================================================================================
# MODEL (operating model)
# =====================================================================================
ws = S["Model"]
title(ws, "Operating Model")
widths(ws, {"A": 2, "B": 40, "C": 8, **{c: 11 for c in ALL}})
year_headers(ws, 4)
A = "Assumptions"
def mrow(r, lab, hist_f, fc_f, fmt=F_MONEY, bold=False, unit="$mm"):
    put(ws, f"B{r}", lab, bold=bold); put(ws, f"C{r}", unit, color="7F7F7F")
    for col in HIST:
        v = hist_f(col) if hist_f else None
        if v is not None: put(ws, f"{col}{r}", v, fmt, bold=bold)
    for col in FC:
        put(ws, f"{col}{r}", fc_f(col), fmt, bold=bold, fill=GRAYF if False else None)
    if bold: topline(ws, r, 2, 13)
section(ws, "B6", "Income statement")
mrow(7, "Revenue", lambda c: f"=Historicals!{c}7", lambda c: f"={prev(c)}7*(1+{A}!{c}8)", bold=True)
mrow(8, "  Growth %", lambda c: None if c == "D" else f'=IF(N({prev(c)}7)=0,"",{c}7/{prev(c)}7-1)', lambda c: f'=IF(N({prev(c)}7)=0,"",{c}7/{prev(c)}7-1)', F_PCT, unit="%")
mrow(9, "Cost of revenue", lambda c: f"=Historicals!{c}8", lambda c: f"={c}7*(1-{A}!{c}9)")
mrow(10, "Gross profit", lambda c: f"={c}7-{c}9", lambda c: f"={c}7-{c}9", bold=True)
mrow(11, "  Gross margin %", lambda c: f'=IF(N({c}7)=0,"",{c}10/{c}7)', lambda c: f'=IF(N({c}7)=0,"",{c}10/{c}7)', F_PCT, unit="%")
mrow(12, "SG&A", lambda c: f"=Historicals!{c}10", lambda c: f"={c}7*{A}!{c}10")
mrow(13, "R&D", lambda c: f"=Historicals!{c}11", lambda c: f"={c}7*{A}!{c}11")
mrow(14, "Other operating expense, net", lambda c: f"=Historicals!{c}13", lambda c: f"={c}7*{A}!{c}{OP}")
mrow(15, "EBIT", lambda c: f"={c}10-{c}12-{c}13-{c}14", lambda c: f"={c}10-{c}12-{c}13-{c}14", bold=True)
mrow(16, "  EBIT margin %", lambda c: f'=IF(N({c}7)=0,"",{c}15/{c}7)', lambda c: f'=IF(N({c}7)=0,"",{c}15/{c}7)', F_PCT, unit="%")
mrow(17, "D&A", lambda c: f"=Historicals!{c}14", lambda c: f"={c}7*{A}!{c}{OP + 1}")
mrow(18, "EBITDA", lambda c: f"={c}15+{c}17", lambda c: f"={c}15+{c}17", bold=True)
mrow(19, "  EBITDA margin %", lambda c: f'=IF(N({c}7)=0,"",{c}18/{c}7)', lambda c: f'=IF(N({c}7)=0,"",{c}18/{c}7)', F_PCT, unit="%")
mrow(20, "Interest expense", lambda c: f"=Historicals!{c}16", lambda c: f"={A}!{c}{OP + 9}")
mrow(21, "Pre-tax income", lambda c: f"=Historicals!{c}17", lambda c: f"={c}15-{c}20")
mrow(22, "Income tax expense", lambda c: f"=Historicals!{c}18", lambda c: f"={c}21*{A}!{c}{OP + 3}")
mrow(23, "Net income", lambda c: f"=Historicals!{c}19", lambda c: f"={c}21-{c}22", bold=True)
mrow(24, "Diluted shares (mm)", lambda c: f"=Historicals!{c}20", lambda c: f"={A}!{c}{OP + 10}", F_MONEY1, unit="mm")
mrow(25, "Diluted EPS ($)", lambda c: f'=IF(N({c}24)=0,"",{c}23/{c}24)', lambda c: f'=IF(N({c}24)=0,"",{c}23/{c}24)', F_PS, unit="$")
mrow(26, "  EPS growth %", lambda c: None if c == "D" else f'=IFERROR({c}25/{prev(c)}25-1,"")', lambda c: f'=IFERROR({c}25/{prev(c)}25-1,"")', F_PCT, unit="%")
section(ws, "B28", "Net working capital")
DY = "Inputs!$D$57"
mrow(29, "Accounts receivable", lambda c: f"=Historicals!{c}24", lambda c: f"={A}!{c}{OP + 4}/{DY}*{c}7")
mrow(30, "Inventory", lambda c: f"=Historicals!{c}25", lambda c: f"={A}!{c}{OP + 5}/{DY}*{c}9")
mrow(31, "Other current assets", lambda c: f"=Historicals!{c}26", lambda c: f"={A}!{c}{OP + 7}*{c}7")
mrow(32, "Accounts payable", lambda c: f"=Historicals!{c}27", lambda c: f"={A}!{c}{OP + 6}/{DY}*{c}9")
mrow(33, "Accrued & other current liabilities", lambda c: f"=Historicals!{c}28", lambda c: f"={A}!{c}{OP + 8}*{c}7")
mrow(34, "Net working capital", lambda c: f"={c}29+{c}30+{c}31-{c}32-{c}33", lambda c: f"={c}29+{c}30+{c}31-{c}32-{c}33", bold=True)
mrow(35, "(Increase) / decrease in NWC", lambda c: None if c == "D" else f"={prev(c)}34-{c}34", lambda c: f"={prev(c)}34-{c}34")
section(ws, "B37", "Capital expenditures")
mrow(38, "Capital expenditures", lambda c: f"=Historicals!{c}33", lambda c: f"={c}7*{A}!{c}{OP + 2}")
mrow(39, "  CapEx % of revenue", lambda c: f'=IF(N({c}7)=0,"",{c}38/{c}7)', lambda c: f'=IF(N({c}7)=0,"",{c}38/{c}7)', F_PCT, unit="%")
for col in FC:
    ws[f"{col}5"].value = "Forecast"; ws[f"{col}5"].font = font("7F7F7F", italic=True); ws[f"{col}5"].alignment = Alignment(horizontal="right")
for col in HIST:
    ws[f"{col}5"].value = "Actual"; ws[f"{col}5"].font = font("7F7F7F", italic=True); ws[f"{col}5"].alignment = Alignment(horizontal="right")

# =====================================================================================
# WACC
# =====================================================================================
ws = S["WACC"]
title(ws, "Weighted Average Cost of Capital")
widths(ws, {"A": 2, "B": 40, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 3, "J": 55})
header_bar(ws, 4, 2, 4, "Cost of equity (CAPM)")
w = [
    (5, "Risk-free rate", "=Inputs!$D$46", F_PCT2),
    (6, "Beta: company regression (levered, Blume-adjusted per Inputs D94)", "=IF(Inputs!$D$94=1,0.67*Inputs!$D$31+0.33,Inputs!$D$31)", F_NUM2),
    (7, "Beta: peer median, relevered", "=D40", F_NUM2),
    (8, "Beta used", "=CHOOSE(Inputs!$D$49,D6,D7)", F_NUM2),
    (9, "Equity risk premium", "=Inputs!$D$47", F_PCT2),
    (10, "Size / company-specific premium", "=Inputs!$D$48", F_PCT2),
    (11, "Cost of equity", "=D5+D8*D9+D10", F_PCT2),
]
for r, lab, f, fmt in w: put(ws, f"B{r}", lab, bold=(r == 11)); put(ws, f"D{r}", f, fmt, bold=(r == 11))
put(ws, "J11", "Cost of equity = risk-free rate + beta x equity risk premium + premium", italic=True, color="595959")
header_bar(ws, 13, 2, 4, "Cost of debt")
w = [
    (14, "Pre-tax cost of debt", "=Inputs!$D$50", F_PCT2),
    (15, "Reference: FY0 interest / average debt", "=Historicals!$H$54", F_PCT2),
    (16, "Marginal tax rate", "=Inputs!$D$51", F_PCT),
    (17, "After-tax cost of debt", "=D14*(1-D16)", F_PCT2),
]
for r, lab, f, fmt in w: put(ws, f"B{r}", lab, bold=(r == 17)); put(ws, f"D{r}", f, fmt, bold=(r == 17))
header_bar(ws, 19, 2, 4, "Capital structure")
w = [
    (20, "Market value of equity ($mm)", "=Inputs!$D$19*DCF!$D$58", F_MONEY),
    (21, "Debt incl. leases if selected, excl. captive finance ($mm)", "=Inputs!$D$37-Inputs!$D$43+Inputs!$D$38*Inputs!$D$39", F_MONEY),
    (22, "Current debt / total capital", '=IF(D20+D21=0,0,D21/(D20+D21))', F_PCT),
    (23, "Target debt / total capital", "=Inputs!$D$53", F_PCT),
    (24, "Debt / total capital used", "=CHOOSE(Inputs!$D$52,D22,D23)", F_PCT),
    (25, "Equity / total capital used", "=1-D24", F_PCT),
    (26, "Debt / equity used", '=IF(D25=0,0,D24/D25)', F_PCT),
]
for r, lab, f, fmt in w: put(ws, f"B{r}", lab); put(ws, f"D{r}", f, fmt)
header_bar(ws, 28, 2, 4)
put(ws, "B28", "WACC", bold=True, color="FFFFFF")
put(ws, "D28", "=D25*D11+D24*D17+Inputs!$D$95", F_PCT2, bold=True, color="FFFFFF")
put(ws, "J28", "WACC = E/(D+E) x cost of equity + D/(D+E) x after-tax cost of debt", italic=True, color="595959")
header_bar(ws, 30, 2, 8, "Peer beta (Hamada: unlever at each peer's D/E, relever at the company's D/E)")
for i, h in enumerate(["Company", "Levered beta (raw)", "Debt ($mm)", "Market cap ($mm)", "Debt / equity", "Unlevered beta"]):
    c = ws.cell(row=31, column=2 + i if i == 0 else 3 + i); c.value = h; c.font = font(NAVY, True)
for i in range(8):
    r = 32 + i; cr = 7 + i  # Comps rows 7..14
    put(ws, f"B{r}", f'=IF(Comps!$B${cr}="","",Comps!$B${cr})')
    put(ws, f"D{r}", f'=IF(OR(Comps!$B${cr}="",N(Comps!$P${cr})=0),"",Comps!$P${cr})', F_NUM2)
    put(ws, f"E{r}", f'=IF(Comps!$B${cr}="","",Comps!$G${cr})', F_MONEY)
    put(ws, f"F{r}", f'=IF(Comps!$B${cr}="","",Comps!$F${cr})', F_MONEY)
    put(ws, f"G{r}", f'=IF(OR(B{r}="",N(F{r})=0),"",E{r}/F{r})', F_PCT)
    put(ws, f"H{r}", f'=IF(OR(G{r}="",N(D{r})=0),"",D{r}/(1+(1-$D$16)*G{r}))', F_NUM2)
put(ws, "B40", "Relevered beta at company D/E (peer median unlevered x (1 + (1 - t) x D/E))", bold=True)
put(ws, "D40", '=IFERROR(MEDIAN(H32:H39)*(1+(1-D16)*D26),D6)', F_NUM2, bold=True)
put(ws, "B41", "Peer median unlevered beta"); put(ws, "D41", '=IFERROR(MEDIAN(H32:H39),"")', F_NUM2)

# =====================================================================================
# DCF
# =====================================================================================
ws = S["DCF"]
title(ws, "Discounted Cash Flow Analysis")
widths(ws, {"A": 2, "B": 44, "C": 8, **{c: 12 for c in ALL}, "N": 3, "O": 50})
year_headers(ws, 4, ["H"] + FC, 2, 13)
for col in ["D", "E", "F", "G"]:
    ws[f"{col}4"].value = None
put(ws, "B5", '="Active case: "&Inputs!$D$16', bold=True, color="C00000")
section(ws, "B6", "Unlevered free cash flow ($mm)")
def drow(r, lab, f, fmt=F_MONEY, bold=False, h=None, unit="$mm"):
    put(ws, f"B{r}", lab, bold=bold); put(ws, f"C{r}", unit, color="7F7F7F")
    if h: put(ws, f"H{r}", h, fmt, bold=bold)
    for col in FC: put(ws, f"{col}{r}", f(col), fmt, bold=bold)
    if bold: topline(ws, r, 2, 13)
drow(7, "Revenue", lambda c: f"=Model!{c}7", h="=Model!H7")
drow(8, "EBITDA", lambda c: f"=Model!{c}18", h="=Model!H18")
drow(9, "EBIT", lambda c: f"=Model!{c}15", h="=Model!H15")
drow(10, "Less: taxes on EBIT", lambda c: f"=-{c}9*Assumptions!{c}{OP + 3}")
drow(11, "NOPAT", lambda c: f"={c}9+{c}10", bold=True)
drow(12, "Plus: D&A", lambda c: f"=Model!{c}17")
drow(13, "Less: capital expenditures", lambda c: f"=-Model!{c}38")
drow(14, "Less: increase in net working capital", lambda c: f"=Model!{c}35")
drow(15, "Unlevered free cash flow", lambda c: f"=SUM({c}11:{c}14)", bold=True)
drow(16, "  UFCF margin %", lambda c: f'=IF(N({c}7)=0,"",{c}15/{c}7)', F_PCT, unit="%")
section(ws, "B18", "Discounting")
put(ws, "B19", "Forecast year"); [put(ws, f"{c}19", (f"={prev(c)}19+1" if c != "I" else 1), "0") for c in FC]
put(ws, "B20", "Fiscal year-end date"); put(ws, "H20", "=Inputs!$D$13", F_DATE)
for c in FC: put(ws, f"{c}20", f"=EDATE({prev(c)}20,12)", F_DATE)
put(ws, "B21", "Share of year's cash flow after valuation date")
put(ws, "I21", "=MAX(0,MIN(1,(I20-Inputs!$D$14)/(I20-H20)))", F_PCT)
for c in FC[1:]: put(ws, f"{c}21", "=1", F_PCT)
put(ws, "O21", "Stub period: only the part of FY1 after the valuation date is counted", italic=True, color="595959")
drow(22, "Cash flow counted", lambda c: f"={c}15*{c}21")
put(ws, "B23", "Discount period (years)")
put(ws, "I23", "=IF(Inputs!$D$56=1,I21/2,I21)", F_NUM2)
for c in FC[1:]: put(ws, f"{c}23", f"=$I$21+({c}19-1)-IF(Inputs!$D$56=1,0.5,0)", F_NUM2)
put(ws, "O23", "Mid-year convention: cash assumed to arrive halfway through each period", italic=True, color="595959")
put(ws, "B24", "Discount factor"); [put(ws, f"{c}24", f"=1/(1+$D$27)^{c}23", '0.0000') for c in FC]
drow(25, "Present value of cash flow", lambda c: f"={c}22*{c}24", bold=True)

header_bar(ws, 26, 2, 7)
put(ws, "B26", "Valuation ($mm, except per share)", bold=True, color="FFFFFF")
put(ws, "D26", "Perpetuity growth", bold=True, color="FFFFFF", align="right")
put(ws, "F26", "Exit multiple", bold=True, color="FFFFFF", align="right")
V = [  # row, label, perpetuity formula, exit formula, fmt
    (27, "WACC", "=WACC!$D$28", "=WACC!$D$28", F_PCT2),
    (28, "Terminal growth rate / exit EV/EBITDA multiple", "=Assumptions!$I$12", "=Assumptions!$I$13", None),
    (29, "Final-year FCF at steady-state reinvestment / final-year EBITDA", "=IF(AND(Inputs!$D$101=1,$M$11>0,$M$8>0),IF(Inputs!$D$89=10,$M$11*$M$66/$M$8,$M$11)*(1-D28/Inputs!$D$100),IF(Inputs!$D$89=10,$M$67,$M$15))", "=$M$8", F_MONEY),
    (30, "Terminal value at end of final year", "=D29*(1+D28)/(D27-D28)", "=F29*F28", F_MONEY),
    (31, "Discount period for terminal value (years)", "=IF(Inputs!$D$89=10,$M$68,$M$23)", "=$I$21+4", F_NUM2),
    (32, "PV of terminal value", "=D30/(1+D27)^D31", "=F30/(1+F27)^F31", F_MONEY),
    (33, "Sum of PV of forecast cash flows", "=SUM($I$25:$M$25)+IF(Inputs!$D$89=10,SUM($I$69:$M$69),0)", "=SUM($I$25:$M$25)", F_MONEY),
    (34, "Enterprise value", "=D32+D33", "=F32+F33", F_MONEY),
    (35, "  PV of terminal value % of EV", '=IF(D34=0,"",D32/D34)', '=IF(F34=0,"",F32/F34)', F_PCT),
    (36, "Less: total debt (excl. captive finance)", "=-(Inputs!$D$37-Inputs!$D$43)", "=-(Inputs!$D$37-Inputs!$D$43)", F_MONEY),
    (37, "Less: operating leases (if included)", "=-Inputs!$D$38*Inputs!$D$39", "=-Inputs!$D$38*Inputs!$D$39", F_MONEY),
    (38, "Less: preferred stock", "=-Inputs!$D$40", "=-Inputs!$D$40", F_MONEY),
    (39, "Less: noncontrolling interest", "=-Inputs!$D$41", "=-Inputs!$D$41", F_MONEY),
    (40, "Plus: cash and short-term investments", "=Inputs!$D$35+Inputs!$D$36", "=Inputs!$D$35+Inputs!$D$36", F_MONEY),
    (41, "Plus: non-operating investments", "=Inputs!$D$42", "=Inputs!$D$42", F_MONEY),
    (42, "Equity value", "=SUM(D34,D36:D41)", "=SUM(F34,F36:F41)", F_MONEY),
    (43, "Fully diluted shares (mm)", "=$D$58", "=$D$58", F_MONEY1),
    (44, "Implied share price", '=IF(D43=0,"",D42/D43)', '=IF(F43=0,"",F42/F43)', F_PS),
    (45, "Current share price", "=Inputs!$D$19", "=Inputs!$D$19", F_PS),
    (46, "Upside / (downside)", '=IF(D45=0,"",D44/D45-1)', '=IF(F45=0,"",F44/F45-1)', F_PCT),
]
for r, lab, fp, fe, fmt in V:
    b = r in (34, 42, 44, 46)
    put(ws, f"B{r}", lab, bold=b)
    put(ws, f"D{r}", fp, fmt or F_PCT2, bold=b); put(ws, f"F{r}", fe, fmt or F_MULT, bold=b)
    if r in (34, 42, 44): topline(ws, r, 2, 7)
for r in (44,):
    for col in ("D", "F"): ws[f"{col}{r}"].fill = PatternFill("solid", fgColor=TINT)
put(ws, "O29", "Value driver: NOPAT(final) x (1 - g / RONIC), so reinvestment matches the growth it funds (Inputs D100)", italic=True, color="595959")
put(ws, "O30", "Perpetuity: FCF(final) x (1 + g) / (WACC - g).  Exit: EBITDA(final) x multiple", italic=True, color="595959")
put(ws, "O31", "Perpetuity TV uses the final-year discount period (mid-year if on); exit TV is discounted from year-end", italic=True, color="595959")
put(ws, "O35", "Above 75-80% means the value rests mostly on the terminal assumption", italic=True, color="595959")
section(ws, "B48", "Cross-checks")
put(ws, "B49", "Implied exit multiple (perpetuity) / implied growth (exit)")
put(ws, "D49", '=IF(IF(Inputs!$D$89=10,$M$66,$M$8)=0,"",D30/IF(Inputs!$D$89=10,$M$66,$M$8))', F_MULT)
put(ws, "F49", '=IF(F30+$M$15=0,"",(F30*F27-$M$15)/(F30+$M$15))', F_PCT2)
put(ws, "B50", "Implied EV / FY0 EBITDA"); put(ws, "D50", '=IF($H$8=0,"",D34/$H$8)', F_MULT); put(ws, "F50", '=IF($H$8=0,"",F34/$H$8)', F_MULT)
put(ws, "B51", "Implied EV / FY1 EBITDA"); put(ws, "D51", '=IF($I$8=0,"",D34/$I$8)', F_MULT); put(ws, "F51", '=IF($I$8=0,"",F34/$I$8)', F_MULT)
put(ws, "O49", "If these look unreasonable vs. peers, revisit g or the exit multiple", italic=True, color="595959")
header_bar(ws, 53, 2, 4, "Fully diluted shares (treasury stock method)")
TS = [
    (54, "Basic shares outstanding", "=Inputs!$D$20", F_MONEY1),
    (55, "Net new shares from in-the-money options", "=IF(Inputs!$D$19>Inputs!$D$22,Inputs!$D$21-Inputs!$D$21*Inputs!$D$22/Inputs!$D$19,0)", F_MONEY1),
    (56, "RSUs / PSUs", "=Inputs!$D$23", F_MONEY1),
    (57, "Convertible / other dilutive shares", "=Inputs!$D$24", F_MONEY1),
    (58, "Fully diluted shares outstanding (mm)", "=SUM(D54:D57)", F_MONEY1),
]
for r, lab, f, fmt in TS:
    put(ws, f"B{r}", lab, bold=(r == 58)); put(ws, f"D{r}", f, fmt, bold=(r == 58))
topline(ws, 58, 2, 4)
put(ws, "O55", "Options: shares issued minus shares bought back with exercise proceeds, at the current price", italic=True, color="595959")
put(ws, "B60", "Net debt & other claims ($mm)"); put(ws, "D60", "=-SUM(D36:D41)", F_MONEY)
VD = "AND(Inputs!$D$101=1,$M$11>0,$M$8>0)"
section(ws, "B63", "Stage 2: years 6-10, growth fades from the year-5 rate to the terminal rate (perpetuity method)")
put(ws, "B64", "Forecast year"); [put(ws, f"{c}64", 6 + i, "0") for i, c in enumerate(FC)]
put(ws, "B65", "Revenue growth"); put(ws, "C65", "%", color="7F7F7F")
for i, c in enumerate(FC):
    put(ws, f"{c}65", f"=IF($L$7=0,0,($M$7/$L$7-1)+($D$28-($M$7/$L$7-1))*{i + 1}/5)", F_PCT)
drow(66, "EBITDA (year-5 margin held)", lambda c: f"={'$M$8' if c == 'I' else prev(c) + '66'}*(1+{c}65)")
RR5 = "(1-$M$15/$M$11)"
drow(67, "Unlevered free cash flow", lambda c: (
    f"=IF({VD},$M$11*{c}66/$M$8*(1-({RR5}+({c}65/Inputs!$D$100-{RR5})*{FC.index(c) + 1}/5)),"
    f"{'$M$15' if c == 'I' else prev(c) + '67'}*(1+{c}65))"), bold=True)
put(ws, "B70", "  Reinvestment rate (share of NOPAT reinvested)"); put(ws, "C70", "%", color="7F7F7F")
for i, c in enumerate(FC):
    put(ws, f"{c}70", f'=IF({VD},{RR5}+({c}65/Inputs!$D$100-{RR5})*{i + 1}/5,"")', F_PCT)
put(ws, "O70", "Moves from the year-5 rate to growth / RONIC by year 10", italic=True, color="595959")
put(ws, "B68", "Discount period (years)"); [put(ws, f"{c}68", f"=$M$23+{i + 1}", F_NUM2) for i, c in enumerate(FC)]
drow(69, "Present value of cash flow", lambda c: f"={c}67/(1+$D$27)^{c}68", bold=True)
put(ws, "O65", "Linear fade: year-5 growth to the terminal growth rate by year 10", italic=True, color="595959")
put(ws, "O67", "NOPAT x (1 - reinvestment rate); NOPAT margin held at year 5 (Inputs D101 = 0: year-5 FCF margin held)", italic=True, color="595959")
put(ws, "O69", "Used only when Inputs D89 = 10", italic=True, color="595959")
section(ws, "B71", "Reverse DCF: what today's share price implies")
put(ws, "B72", "Market-implied perpetual growth of FY1 free cash flow"); put(ws, "C72", "%", color="7F7F7F")
put(ws, "D72", '=IF(D61<=0,"",D27-I15/D61)', F_PCT2)
put(ws, "O72", "One-stage Gordon: EV = UFCF(FY1) / (WACC - g), solved for g", italic=True, color="595959")
put(ws, "B73", "Market-implied exit EV/EBITDA multiple (5-year DCF)"); put(ws, "C73", "x", color="7F7F7F")
put(ws, "D73", '=IF($M$8<=0,"",(D61-SUM($I$25:$M$25))*(1+D27)^F31/$M$8)', F_MULT)
put(ws, "O73", "Exit multiple at which the 5-year DCF equals today's enterprise value", italic=True, color="595959")
put(ws, "B61", "Current enterprise value ($mm)"); put(ws, "D61", "=Inputs!$D$19*D58+D60", F_MONEY)

# =====================================================================================
# SENSITIVITY
# =====================================================================================
ws = S["Sensitivity"]
title(ws, "Sensitivity Analysis")
widths(ws, {"A": 2, "B": 18, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 3, "I": 18, "J": 12, "K": 12, "L": 12, "M": 12, "N": 12})
put(ws, "B3", "Implied share price. Center cell = base case. Green = above current price; red = below.", italic=True, color="595959")
PV = "SUMPRODUCT(DCF!$I$22:$M$22,1/(1+{w})^DCF!$I$23:$M$23)"
def grid(top, left, ttl, colhdr_base, colstep, colfmt, cell_f, cellfmt=F_PS):
    # left = column letter of the row-header column; 5 x 5 grid
    lc = ord(left)
    cols = [chr(lc + 1 + i) for i in range(5)]
    header_bar(ws, top, lc - 64, lc - 64 + 5, ttl)
    put(ws, f"{left}{top + 1}", "WACC  /  " + ("g" if "growth" in ttl else "multiple"), bold=True, color=NAVY)
    for i, c in enumerate(cols):
        put(ws, f"{c}{top + 1}", f"={colhdr_base}+({i}-2)*{colstep}", colfmt, bold=True, fill=TINT)
    for j in range(5):
        r = top + 2 + j
        put(ws, f"{left}{r}", f"=DCF!$D$27+({j}-2)*Inputs!$D$58", F_PCT2, bold=True, fill=TINT)
        for c in cols:
            put(ws, f"{c}{r}", cell_f(f"${left}{r}", f"{c}${top + 1}"), cellfmt)
    rng = f"{cols[0]}{top + 2}:{cols[-1]}{top + 6}"
    if cellfmt == F_PS:
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=["Inputs!$D$19"], fill=PatternFill("solid", fgColor="E2EFDA")))
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["Inputs!$D$19"], fill=PatternFill("solid", fgColor="FCE4E4")))
    ctr = ws[f"{cols[2]}{top + 4}"]; ctr.font = font("000000", True)
    ctr.border = Border(left=med, right=med, top=med, bottom=med)
    return cols, top
G5 = "IF(DCF!$L$7=0,0,DCF!$M$7/DCF!$L$7-1)"


SVD = "AND(Inputs!$D$101=1,DCF!$M$11>0,DCF!$M$8>0)"
SRR5 = "(1-DCF!$M$15/DCF!$M$11)"


def stage2(w, g):
    """Years 6-10 PV plus the year-10 Gordon value, rebuilt inline for this grid cell's WACC and g."""
    cols = ["I", "J", "K", "L", "M"]
    terms, terms_old, prods = [], [], []
    for k in range(1, 6):
        gk = f"({G5}+({g}-{G5})*{k}/5)"
        prods.append(f"(1+{gk})")
        rr = f"({SRR5}+({gk}/Inputs!$D$100-{SRR5})*{k}/5)"
        terms.append(f"DCF!$M$11*{'*'.join(prods)}*(1-{rr})/(1+{w})^DCF!${cols[k - 1]}$68")
        terms_old.append(f"DCF!$M$15*{'*'.join(prods)}/(1+{w})^DCF!${cols[k - 1]}$68")
    new = "+".join(terms) + f"+DCF!$M$11*{'*'.join(prods)}*(1-{g}/Inputs!$D$100)*(1+{g})/({w}-{g})/(1+{w})^DCF!$M$68"
    old = "+".join(terms_old) + f"+DCF!$M$15*{'*'.join(prods)}*(1+{g})/({w}-{g})/(1+{w})^DCF!$M$68"
    return f"IF({SVD},{new},{old})"


gpm = lambda w, g: (f'=IF({w}<={g},"n/a",({PV.format(w=w)}+IF(Inputs!$D$89=10,{stage2(w, g)},'
                    f'IF({SVD},DCF!$M$11*(1-{g}/Inputs!$D$100),DCF!$M$15)*(1+{g})/({w}-{g})/(1+{w})^DCF!$M$23)-DCF!$D$60)/DCF!$D$58)')
gem = lambda w, m: f'=({PV.format(w=w)}+DCF!$M$8*{m}/(1+{w})^DCF!$F$31-DCF!$D$60)/DCF!$D$58'
grid(5, "B", "Perpetuity growth method: implied share price", "DCF!$D$28", "Inputs!$D$59", F_PCT2, gpm)
grid(5, "I", "Exit multiple method: implied share price", "DCF!$F$28", "Inputs!$D$60", F_MULT, gem)
gim = lambda w, g: f'=IF({w}<={g},"n/a",IF({SVD},DCF!$M$11*(1-{g}/Inputs!$D$100),DCF!$M$15)*(1+{g})/({w}-{g})/DCF!$M$8)'
gig = lambda w, m: f'=(DCF!$M$8*{m}*{w}-DCF!$M$15)/(DCF!$M$8*{m}+DCF!$M$15)'
grid(14, "B", "Perpetuity growth method: implied exit multiple", "DCF!$D$28", "Inputs!$D$59", F_PCT2, gim, F_MULT)
grid(14, "I", "Exit multiple method: implied perpetuity growth", "DCF!$F$28", "Inputs!$D$60", F_MULT, gig, F_PCT2)
put(ws, "B23", "Range used in the football field (inner 3 x 3 of each price grid)", bold=True, color=NAVY)
put(ws, "B24", "Perpetuity: low / high"); put(ws, "D24", "=MIN(D8:F10)", F_PS); put(ws, "E24", "=MAX(D8:F10)", F_PS)
put(ws, "B25", "Exit multiple: low / high"); put(ws, "D25", "=MIN(K8:M10)", F_PS); put(ws, "E25", "=MAX(K8:M10)", F_PS)

# =====================================================================================
# COMPS
# =====================================================================================
ws = S["Comps"]
title(ws, "Comparable Company Analysis")
widths(ws, {"A": 2, "B": 26, "C": 9, **{chr(c): 11 for c in range(ord("D"), ord("Q") + 1)}, "R": 3, "S": 58})
header_bar(ws, 5, 2, 17, "Peer market data and financials (inputs, $mm except per share)")
hdrs = ["Company", "Ticker", "Share price", "Diluted shares (mm)", "Market cap", "Total debt", "Cash & ST inv.", "Pref. + NCI",
        "Enterprise value", "LTM revenue", "NTM revenue", "LTM EBITDA", "NTM EBITDA", "NTM EPS ($)", "Levered beta", "LTM EPS ($)"]
for i, h in enumerate(hdrs):
    c = ws.cell(row=6, column=2 + i); c.value = h; c.font = font(NAVY, True); c.alignment = Alignment(wrap_text=True, horizontal="center")
ws.row_dimensions[6].height = 42
peers = [
    ("Peer A Industries", "PRA", 72.0, 150, 1500, 400, 0, 6100, 6450, 1050, 1120, 4.10, 1.15),
    ("Peer B Corp.", "PRB", 41.5, 310, 2600, 700, 50, 7400, 7800, 1180, 1260, 2.85, 1.05),
    ("Peer C Holdings", "PRC", 118.0, 85, 900, 350, 0, 4300, 4560, 760, 810, 7.40, 1.20),
    ("Peer D Group", "PRD", 25.0, 400, 1200, 300, 20, 5200, 5400, 820, 870, 1.70, 0.95),
    ("Peer E Technologies", "PRE", 95.0, 120, 800, 600, 0, 3900, 4250, 700, 770, 5.60, 1.30),
    ("Peer F Systems", "PRF", 33.0, 210, 700, 250, 10, 3100, 3250, 480, 505, 2.05, 1.00),
]
for i in range(8):
    r = 7 + i
    p = peers[i] if i < len(peers) else None
    if p:
        inp(ws, f"B{r}", p[0]); inp(ws, f"C{r}", p[1])
        for col, v, fmt in zip(["D", "E", "G", "H", "I", "K", "L", "M", "N", "O", "P"], p[2:], [F_PS, F_MONEY1, F_MONEY, F_MONEY, F_MONEY, F_MONEY, F_MONEY, F_MONEY, F_MONEY, F_PS, F_NUM2]):
            inp(ws, f"{col}{r}", v, fmt)
        inp(ws, f"Q{r}", round(p[11] / 1.08, 2), F_PS)
    else:
        for col in ["B", "C", "D", "E", "G", "H", "I", "K", "L", "M", "N", "O", "P", "Q"]:
            inp(ws, f"{col}{r}", None, F_MONEY)
    put(ws, f"F{r}", f'=IF($B{r}="","",D{r}*E{r})', F_MONEY)
    put(ws, f"J{r}", f'=IF($B{r}="","",F{r}+G{r}-H{r}+I{r})', F_MONEY)
put(ws, "S7", "Fictional illustrative peers. Replace with 5-8 real peers.", italic=True, color="595959")
put(ws, "S8", "NTM = next twelve months consensus; LTM = last twelve months", italic=True, color="595959")

header_bar(ws, 17, 2, 12, "Trading multiples")
mh = ["Company", "Ticker", "EV / LTM revenue", "EV / NTM revenue", "EV / LTM EBITDA", "EV / NTM EBITDA", "P / NTM EPS", "NTM revenue growth", "NTM EBITDA margin", "Levered beta", "P / LTM EPS"]
for i, h in enumerate(mh):
    c = ws.cell(row=18, column=2 + i); c.value = h; c.font = font(NAVY, True); c.alignment = Alignment(wrap_text=True, horizontal="center")
ws.row_dimensions[18].height = 42
def mult(num, den, r, cap=None):  # NM if denominator <= 0 or the multiple is an outlier
    if cap:
        return f'=IF($B{r}="","",IF(N({den})<=0,"NM",IF({num}/{den}>{cap},"NM",{num}/{den})))'
    return f'=IF($B{r}="","",IF(N({den})<=0,"NM",{num}/{den}))'
for i in range(8):
    r, s = 19 + i, 7 + i
    put(ws, f"B{r}", f'=IF(B{s}="","",B{s})'); put(ws, f"C{r}", f'=IF(C{s}="","",C{s})')
    put(ws, f"D{r}", mult(f"J{s}", f"K{s}", s, "Inputs!$D$85"), F_MULT)
    put(ws, f"E{r}", mult(f"J{s}", f"L{s}", s, "Inputs!$D$85"), F_MULT)
    put(ws, f"F{r}", mult(f"J{s}", f"M{s}", s, "Inputs!$D$83"), F_MULT)
    put(ws, f"G{r}", mult(f"J{s}", f"N{s}", s, "Inputs!$D$83"), F_MULT)
    put(ws, f"H{r}", mult(f"D{s}", f"O{s}", s, "Inputs!$D$84"), F_MULT)
    put(ws, f"I{r}", f'=IF($B{s}="","",IF(OR(N(K{s})<=0,N(L{s})<=0),"NM",L{s}/K{s}-1))', F_PCT)
    put(ws, f"J{r}", f'=IF($B{s}="","",IF(OR(N(L{s})<=0,N(N{s})<=0),"NM",N{s}/L{s}))', F_PCT)
    put(ws, f"K{r}", f'=IF($B{s}="","",P{s})', F_NUM2)
    put(ws, f"L{r}", mult(f"D{s}", f"Q{s}", s, "Inputs!$D$84"), F_MULT)
stats = [(28, "Maximum", "MAX({})"), (29, "75th percentile", "PERCENTILE({},0.75)"), (30, "Mean", "AVERAGE({})"),
         (31, "Median", "MEDIAN({})"), (32, "25th percentile", "PERCENTILE({},0.25)"), (33, "Minimum", "MIN({})")]
for r, lab, fn in stats:
    put(ws, f"B{r}", lab, bold=True, fill=TINT); ws[f"C{r}"].fill = PatternFill("solid", fgColor=TINT)
    for col, fmt in zip("DEFGHIJKL", [F_MULT] * 5 + [F_PCT, F_PCT, F_NUM2, F_MULT]):
        put(ws, f"{col}{r}", f'=IFERROR({fn.format(f"{col}19:{col}26")},"")', fmt, bold=True, fill=TINT)
topline(ws, 28, 2, 12)
r = 35
put(ws, f"B{r}", '=Inputs!$D$5', bold=True, fill="2E6DB4", color="FFFFFF"); put(ws, f"C{r}", "=Inputs!$D$6", bold=True, fill="2E6DB4", color="FFFFFF")
NTM_REV = "IF(N(Inputs!$D$80)>0,Inputs!$D$80,Model!$I$7)"
NTM_EBITDA = "IF(N(Inputs!$D$81)>0,Inputs!$D$81,Model!$I$18)"
NTM_EPS = "IF(N(Inputs!$D$82)>0,Inputs!$D$82,Model!$I$25)"
LTM_REV = "IF(N(Inputs!$D$86)>0,Inputs!$D$86,Model!$H$7)"
LTM_EBITDA = "IF(N(Inputs!$D$87)>0,Inputs!$D$87,Model!$H$18)"
LTM_EPS = "IF(N(Inputs!$D$88)>0,Inputs!$D$88,Model!$H$25)"
tgt = {"D": f"=IF({LTM_REV}<=0,\"NM\",DCF!$D$61/{LTM_REV})", "E": f"=IF({NTM_REV}<=0,\"NM\",DCF!$D$61/{NTM_REV})",
       "F": f"=IF({LTM_EBITDA}<=0,\"NM\",DCF!$D$61/{LTM_EBITDA})", "G": f"=IF({NTM_EBITDA}<=0,\"NM\",DCF!$D$61/{NTM_EBITDA})",
       "H": f"=IF(N({NTM_EPS})<=0,\"NM\",Inputs!$D$19/{NTM_EPS})",
       "I": f"=IF(AND(N(Inputs!$D$80)>0,N(Inputs!$D$86)>0),Inputs!$D$80/Inputs!$D$86-1,Model!$I$8)",
       "J": f"=IF({NTM_REV}<=0,\"NM\",{NTM_EBITDA}/{NTM_REV})", "K": "=WACC!$D$8",
       "L": f"=IF(N({LTM_EPS})<=0,\"NM\",Inputs!$D$19/{LTM_EPS})"}
for col, f in tgt.items():
    put(ws, f"{col}{r}", f, F_PCT if col in "IJ" else (F_NUM2 if col == "K" else F_MULT), bold=True, fill="2E6DB4", color="FFFFFF")
put(ws, "S35", "Company at today's price, measured like the peers: LTM from the latest 10-Q and NTM consensus (Inputs D80-D88); model figures when blank", italic=True, color="595959")

header_bar(ws, 37, 2, 13, "Implied share price from peer multiples")
ih = ["Multiple", "", "Company metric ($mm / $)", "25th pct. multiple", "Median multiple", "75th pct. multiple", "Implied price @ 25th", "Implied price @ median", "Implied price @ 75th", "Weight", "Growth / margin adjustment (x)", "Adjusted median multiple"]
for i, h in enumerate(ih):
    c = ws.cell(row=38, column=2 + i); c.value = h; c.font = font(NAVY, True); c.alignment = Alignment(wrap_text=True, horizontal="center")
ws.row_dimensions[38].height = 42
XCOL = {"G": "I", "H": "I", "F": "I", "L": "I", "E": "J", "D": "J"}  # regress on NTM growth, or EBITDA margin for EV/revenue


def adj_f(y, x):
    rng_y, rng_x = f"{y}$19:{y}$26", f"{x}$19:{x}$26"
    n = f"SUMPRODUCT(ISNUMBER({rng_y})*ISNUMBER({rng_x}))"
    xt = f"MAX(MIN({rng_x}),MIN(MAX({rng_x}),{x}$35))"
    return (f'=IF(OR(Inputs!$D$102<>1,{n}<4,NOT(ISNUMBER({x}$35)),NOT(ISNUMBER({y}$31))),0,'
            f'IFERROR(MAX(0,SLOPE({rng_y},{rng_x}))*RSQ({rng_y},{rng_x})*({xt}-{x}$31),0))')


imp = [  # row, label, metric, stat column, is_ev, weight
    (39, "EV / NTM EBITDA", "=" + NTM_EBITDA, "G", True, "=Inputs!$D$68*(Inputs!$D$77=1)"),
    (40, "P / NTM EPS", "=" + NTM_EPS, "H", False, "=Inputs!$D$69*(Inputs!$D$77=1)"),
    (41, "EV / NTM revenue", "=" + NTM_REV, "E", True, "=Inputs!$D$70*(Inputs!$D$77=1)"),
    (42, "EV / LTM EBITDA", "=" + LTM_EBITDA, "F", True, "=Inputs!$D$68*(Inputs!$D$77=2)"),
    (43, "EV / LTM revenue", "=" + LTM_REV, "D", True, "=Inputs!$D$70*(Inputs!$D$77=2)"),
    (44, "P / LTM EPS", "=" + LTM_EPS, "L", False, "=Inputs!$D$69*(Inputs!$D$77=2)"),
]
for r, lab, metric, sc, is_ev, wgt in imp:
    put(ws, f"B{r}", lab, bold=True)
    put(ws, f"D{r}", metric, F_PS if not is_ev else F_MONEY)
    for col, sr in zip("EFG", [32, 31, 29]):
        put(ws, f"{col}{r}", f"={sc}{sr}", F_MULT)
    put(ws, f"L{r}", adj_f(sc, XCOL[sc]), '+0.0"x";-0.0"x";0.0"x"')
    put(ws, f"M{r}", f'=IF({"F"}{r}="","",MAX(0.1,F{r}+L{r}))', F_MULT, bold=True)
    for col, mc in zip("HIJ", "EFG"):
        mm = f"MAX(0.1,{mc}{r}+$L{r})"
        if is_ev:
            put(ws, f"{col}{r}", f'=IF(OR({mc}{r}="",N($D{r})<=0),"",({mm}*$D{r}-DCF!$D$60)/DCF!$D$58)', F_PS)
        else:
            put(ws, f"{col}{r}", f'=IF(OR({mc}{r}="",N($D{r})<=0),"",{mm}*$D{r})', F_PS)
    if wgt: put(ws, f"K{r}", wgt, F_PCT)
    else: put(ws, f"K{r}", "reference", italic=True, color="7F7F7F")
put(ws, "B46", "Comps implied share price (weighted, at median multiples)", bold=True)
put(ws, "I46", '=IF(SUMPRODUCT(--ISNUMBER(I39:I44),K39:K44)=0,"",SUMPRODUCT(I39:I44,K39:K44)/SUMPRODUCT(--ISNUMBER(I39:I44),K39:K44))', F_PS, bold=True, fill=TINT)
put(ws, "B47", "Comps implied price range (weighted, 25th to 75th)")
put(ws, "H47", '=IF(SUMPRODUCT(--ISNUMBER(H39:H44),K39:K44)=0,"",SUMPRODUCT(H39:H44,K39:K44)/SUMPRODUCT(--ISNUMBER(H39:H44),K39:K44))', F_PS); put(ws, "J47", '=IF(SUMPRODUCT(--ISNUMBER(J39:J44),K39:K44)=0,"",SUMPRODUCT(J39:J44,K39:K44)/SUMPRODUCT(--ISNUMBER(J39:J44),K39:K44))', F_PS)
put(ws, "B48", "Own 5-year history: implied price (midpoint of EV/EBITDA and P/E)")
put(ws, "I48", '=IF(AND(ISNUMBER(Summary!$C$34),ISNUMBER(Summary!$D$34)),(Summary!$C$34+Summary!$D$34)/2,"")', F_PS)
put(ws, "B49", "Relative valuation: peers blended with own history", bold=True)
put(ws, "I49", '=IF(AND(N(Inputs!$D$93)>0,ISNUMBER(I48)),IF(ISNUMBER(I46),(1-Inputs!$D$93)*I46+Inputs!$D$93*I48,I48),I46)', F_PS, bold=True, fill=TINT)
put(ws, "S49", "Own-history share = Inputs D93 (set only when the company's multiples have been stable; 0 = peers only)", italic=True, color="595959")
put(ws, "S39", "EV-based: (multiple x metric - net debt & other claims) / fully diluted shares", italic=True, color="595959")
put(ws, "S40", "P/E: multiple x company NTM EPS", italic=True, color="595959")
put(ws, "S41", "Adjustment = slope of peer multiple vs. growth (EBITDA margin for EV/revenue) x R-squared x (company - peer median); company value kept inside the peer range (Inputs D102)", italic=True, color="595959")
put(ws, "S42", "Weights apply to the NTM rows or the LTM rows depending on the comps basis (Inputs D77)", italic=True, color="595959")

# =====================================================================================
# SCENARIOS (compact engine that values all three cases at once)
# =====================================================================================
ws = S["Scenarios"]
title(ws, "Scenario Analysis (Bear / Base / Bull)")
widths(ws, {"A": 2, "B": 40, "C": 8, "D": 3, "E": 3, "F": 3, "G": 3, "H": 12, **{c: 12 for c in FC}})
put(ws, "B3", "Values all three cases side by side with the same mechanics as the DCF tab, so they can be compared regardless of the active case.", italic=True, color="595959")
blocks = {"Bear": (6, BEAR), "Base": (33, BASE), "Bull": (60, BULL)}
for name, (t, ab) in blocks.items():
    year_headers(ws, t, ["H"] + FC, 2, 13)
    for col in ["D", "E", "F", "G"]: ws[f"{col}{t}"].value = None
    ws[f"B{t}"].value = name + " case"
    R = lambda k: t + k
    def srow(k, lab, h, f, fmt=F_MONEY, bold=False):
        put(ws, f"B{R(k)}", lab, bold=bold)
        if h is not None: put(ws, f"H{R(k)}", h, fmt, bold=bold)
        for c in FC: put(ws, f"{c}{R(k)}", f(c), fmt, bold=bold)
    srow(1, "Revenue", "=Model!$H$7", lambda c: f"={prev(c)}{R(1)}*(1+Assumptions!{c}{ab})", bold=True)
    srow(2, "Cost of revenue", "=Model!$H$9", lambda c: f"={c}{R(1)}*(1-Assumptions!{c}{ab + 1})")
    srow(3, "SG&A + R&D + other opex", None, lambda c: f"={c}{R(1)}*(Assumptions!{c}{ab + 2}+Assumptions!{c}{ab + 3}+Assumptions!{c}{OP})")
    srow(4, "EBIT", None, lambda c: f"={c}{R(1)}-{c}{R(2)}-{c}{R(3)}")
    srow(5, "D&A", None, lambda c: f"={c}{R(1)}*Assumptions!{c}{OP + 1}")
    srow(6, "EBITDA", "=Model!$H$18", lambda c: f"={c}{R(4)}+{c}{R(5)}", bold=True)
    srow(7, "  EBITDA margin %", "=Model!$H$19", lambda c: f'=IF(N({c}{R(1)})=0,"",{c}{R(6)}/{c}{R(1)})', F_PCT)
    srow(8, "NOPAT", None, lambda c: f"={c}{R(4)}*(1-Assumptions!{c}{OP + 3})")
    srow(9, "CapEx", None, lambda c: f"={c}{R(1)}*Assumptions!{c}{OP + 2}")
    srow(10, "Net working capital", "=Model!$H$34", lambda c: (
        f"=Assumptions!{c}{OP + 4}/Inputs!$D$57*{c}{R(1)}+Assumptions!{c}{OP + 5}/Inputs!$D$57*{c}{R(2)}+Assumptions!{c}{OP + 7}*{c}{R(1)}"
        f"-Assumptions!{c}{OP + 6}/Inputs!$D$57*{c}{R(2)}-Assumptions!{c}{OP + 8}*{c}{R(1)}"))
    srow(11, "Unlevered free cash flow", None, lambda c: f"={c}{R(8)}+{c}{R(5)}-{c}{R(9)}-({c}{R(10)}-{prev(c)}{R(10)})", bold=True)
    srow(12, "PV of cash flow counted", None, lambda c: f"={c}{R(11)}*DCF!{c}$21/(1+DCF!$D$27)^DCF!{c}$23")
    put(ws, f"B{R(14)}", "Terminal growth / exit multiple"); put(ws, f"H{R(14)}", f"=Assumptions!$I${ab + 4}", F_PCT2); put(ws, f"I{R(14)}", f"=Assumptions!$I${ab + 5}", F_MULT)
    put(ws, f"B{R(15)}", "EV: perpetuity growth")
    put(ws, f"B{R(24)}", "Stage 2 UFCF, years 6-10 (growth fades to terminal)", italic=True)
    put(ws, f"B{R(26)}", "Stage 2 NOPAT, years 6-10", italic=True)
    cvd = f"AND(Inputs!$D$101=1,$M{R(8)}>0)"
    crr5 = f"(1-$M{R(11)}/$M{R(8)})"
    for i, c in enumerate(FC):
        g = f"(IF($L{R(1)}=0,0,$M{R(1)}/$L{R(1)}-1)+($H{R(14)}-IF($L{R(1)}=0,0,$M{R(1)}/$L{R(1)}-1))*{i + 1}/5)"
        put(ws, f"{c}{R(26)}", f"={'M' if c == 'I' else prev(c)}{R(8) if c == 'I' else R(26)}*(1+{g})", F_MONEY)
        old = f"{'M' if c == 'I' else prev(c)}{R(11) if c == 'I' else R(24)}*(1+{g})"
        put(ws, f"{c}{R(24)}", f"=IF({cvd},{c}{R(26)}*(1-({crr5}+({g}/Inputs!$D$100-{crr5})*{i + 1}/5)),{old})", F_MONEY)
    put(ws, f"B{R(25)}", "Stage 2 present value", italic=True)
    for c in FC:
        put(ws, f"{c}{R(25)}", f"={c}{R(24)}/(1+DCF!$D$27)^DCF!{c}$68", F_MONEY)
    put(ws, f"H{R(15)}", f"=SUM(I{R(12)}:M{R(12)})+IF(Inputs!$D$89=10,SUM(I{R(25)}:M{R(25)})+IF({cvd},M{R(26)}*(1-H{R(14)}/Inputs!$D$100),M{R(24)})*(1+H{R(14)})/(DCF!$D$27-H{R(14)})/(1+DCF!$D$27)^DCF!$M$68,"
                          f"IF({cvd},M{R(8)}*(1-H{R(14)}/Inputs!$D$100),M{R(11)})*(1+H{R(14)})/(DCF!$D$27-H{R(14)})/(1+DCF!$D$27)^DCF!$M$23)", F_MONEY)
    put(ws, f"B{R(16)}", "EV: exit multiple")
    put(ws, f"H{R(16)}", f"=SUM(I{R(12)}:M{R(12)})+M{R(6)}*I{R(14)}/(1+DCF!$D$27)^DCF!$F$31", F_MONEY)
    put(ws, f"B{R(17)}", "Implied price: perpetuity growth", bold=True); put(ws, f"H{R(17)}", f"=(H{R(15)}-DCF!$D$60)/DCF!$D$58", F_PS, bold=True)
    put(ws, f"B{R(18)}", "Implied price: exit multiple", bold=True); put(ws, f"H{R(18)}", f"=(H{R(16)}-DCF!$D$60)/DCF!$D$58", F_PS, bold=True)
    put(ws, f"B{R(19)}", "Implied price: trading comps (median multiples on this case's FY1)")
    eps = f"((I{R(4)}-Assumptions!I{OP + 9})*(1-Assumptions!I{OP + 3})/Assumptions!I{OP + 10})"
    # when the Comps tab uses consensus metrics, each case scales consensus by its FY1 relative to the active case
    m_eb = f"IF(AND(N(Inputs!$D$81)>0,N(Model!$I$18)>0),Inputs!$D$81*I{R(6)}/Model!$I$18,I{R(6)})"
    m_eps = f"IF(AND(N(Inputs!$D$82)>0,N(Model!$I$25)>0),Inputs!$D$82*{eps}/Model!$I$25,{eps})"
    m_rev = f"IF(AND(N(Inputs!$D$80)>0,N(Model!$I$7)>0),Inputs!$D$80*I{R(1)}/Model!$I$7,I{R(1)})"
    v1 = f"AND(ISNUMBER(Comps!$M$39),{m_eb}>0)"; v2 = f"AND(ISNUMBER(Comps!$M$40),{m_eps}>0)"; v3 = f"AND(ISNUMBER(Comps!$M$41),{m_rev}>0)"
    den = f"(Inputs!$D$68*{v1}+Inputs!$D$69*{v2}+Inputs!$D$70*{v3})"
    num = (f"(IF({v1},Inputs!$D$68*(Comps!$M$39*{m_eb}-DCF!$D$60)/DCF!$D$58,0)"
           f"+IF({v2},Inputs!$D$69*Comps!$M$40*{m_eps},0)"
           f"+IF({v3},Inputs!$D$70*(Comps!$M$41*{m_rev}-DCF!$D$60)/DCF!$D$58,0))")
    peer = f'IF(Inputs!$D$77=2,Comps!$I$46,IF({den}=0,"",{num}/{den}))'
    put(ws, f"H{R(19)}", f'=IF(AND(N(Inputs!$D$93)>0,ISNUMBER(Comps!$I$48)),IF(ISNUMBER({peer}),(1-Inputs!$D$93)*{peer}+Inputs!$D$93*Comps!$I$48,Comps!$I$48),{peer})', F_PS)
    put(ws, f"B{R(20)}", "Weighted fair value today", bold=True)
    bw = f"(ISNUMBER(H{R(17)})*Inputs!$D$63+ISNUMBER(H{R(18)})*Inputs!$D$64+ISNUMBER(H{R(19)})*Inputs!$D$65)"
    bn = f"(IF(ISNUMBER(H{R(17)}),H{R(17)}*Inputs!$D$63,0)+IF(ISNUMBER(H{R(18)}),H{R(18)}*Inputs!$D$64,0)+IF(ISNUMBER(H{R(19)}),H{R(19)}*Inputs!$D$65,0))"
    put(ws, f"H{R(20)}", f'=IF({bw}=0,"",{bn}/{bw})', F_PS, bold=True)
    put(ws, f"B{R(21)}", "12-month price target", bold=True)
    put(ws, f"H{R(21)}", f'=IF(H{R(20)}="","",H{R(20)}*(1+WACC!$D$11)^(Inputs!$D$72/12)-Inputs!$D$30*Inputs!$D$72/12)', F_PS, bold=True, fill=TINT)
    put(ws, f"B{R(23)}", "Expected 12-month total return", bold=True)
    put(ws, f"H{R(23)}", f'=IF(H{R(21)}="","",(H{R(21)}+Inputs!$D$30*Inputs!$D$72/12)/Inputs!$D$19-1)', F_PCT, bold=True)
    put(ws, f"B{R(22)}", "Revenue CAGR (FY0 to FY5)"); put(ws, f"H{R(22)}", f'=IF(N(H{R(1)})<=0,"",(M{R(1)}/H{R(1)})^(1/5)-1)', F_PCT)
# summary
header_bar(ws, 87, 2, 13, "Scenario summary")
for i, h in enumerate(["", "", "", "", "", "", "Bear", "Base", "Bull"]):
    if h: put(ws, f"{chr(ord('B') + i)}88", h, bold=True, color=NAVY, align="right")
summ = [(89, "Revenue CAGR (FY0 to FY5)", 22, F_PCT), (90, "FY5 EBITDA margin", 7, F_PCT), (91, "Terminal growth rate", 14, F_PCT2),
        (92, "Exit multiple", None, F_MULT), (93, "Implied price: perpetuity growth", 17, F_PS), (94, "Implied price: exit multiple", 18, F_PS),
        (95, "12-month price target", 21, F_PS), (96, "Expected total return", 23, F_PCT)]
for r, lab, k, fmt in summ:
    put(ws, f"B{r}", lab, bold=r in (95, 96))
    for col, (name, (t, ab)) in zip(["H", "I", "J"], blocks.items()):
        if r == 90: f = f"=M{t + 7}"
        elif r == 91: f = f"=H{t + 14}"
        elif r == 92: f = f"=I{t + 14}"
        else: f = f"=H{t + k}"
        put(ws, f"{col}{r}", f, fmt, bold=r in (95, 96))

# =====================================================================================
# SUMMARY (outputs for the report and deck)
# =====================================================================================
ws = S["Summary"]
title(ws, "Valuation Summary")
widths(ws, {"A": 2, "B": 40, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 3, "I": 30, "J": 14})
header_bar(ws, 4, 2, 7, "Recommendation")
rec = [
    (5, "Recommendation", '=IF(C9>=Inputs!$D$66,"BUY",IF(C9<=Inputs!$D$67,"SELL","HOLD"))', None),
    (6, "12-month price target ($)", "=F22", F_PS),
    (7, "Current share price ($)", "=Inputs!$D$19", F_PS),
    (8, "Valuation date", "=Inputs!$D$14", F_DATE),
    (9, "Expected 12-month total return", '=IF(C7=0,"",(C6+Inputs!$D$30*Inputs!$D$72/12)/C7-1)', F_PCT),
    (10, "  of which: price upside to target", '=IF(C7=0,"",C6/C7-1)', F_PCT),
    (11, "Active scenario", "=Inputs!$D$16", None),
    (12, "Model checks", "=Checks!$D$4", None),
]
for r, lab, f, fmt in rec:
    put(ws, f"B{r}", lab, bold=True); put(ws, f"C{r}", f, fmt, bold=True, size=12 if r in (5, 6) else 10)
ws["C5"].fill = PatternFill("solid", fgColor="2E6DB4"); ws["C5"].font = font("FFFFFF", True, size=12); ws["C5"].alignment = Alignment(horizontal="center")
header_bar(ws, 14, 2, 7, "Price target build")
for i, h in enumerate(["Method", "", "Fair value today", "Weight", "Contribution"]):
    if h: put(ws, f"{chr(ord('B') + i)}15", h, bold=True, color=NAVY)
pt = [(16, "DCF: perpetuity growth (Gordon Growth)", "=DCF!$D$44", "=Inputs!$D$63"),
      (17, "DCF: exit multiple", "=DCF!$F$44", "=Inputs!$D$64"),
      (18, "Relative valuation (peers + own history)", "=Comps!$I$49", "=Inputs!$D$65")]
for r, lab, f, wgt in pt:
    put(ws, f"B{r}", lab); put(ws, f"D{r}", f, F_PS); put(ws, f"E{r}", wgt, F_PCT); put(ws, f"F{r}", f'=IF(ISNUMBER(D{r}),D{r}*E{r},"")', F_PS)
put(ws, "B19", "Weighted fair value today", bold=True); put(ws, "F19", '=IF(SUMPRODUCT(--ISNUMBER(D16:D18),E16:E18)=0,"",SUM(F16:F18)/SUMPRODUCT(--ISNUMBER(D16:D18),E16:E18))', F_PS, bold=True)
topline(ws, 19, 2, 7)
put(ws, "B20", "Plus: value growth over horizon at cost of equity"); put(ws, "F20", "=F19*((1+WACC!$D$11)^(Inputs!$D$72/12)-1)", F_PS)
put(ws, "B21", "Less: dividends paid over horizon"); put(ws, "F21", "=-Inputs!$D$30*Inputs!$D$72/12", F_PS)
put(ws, "B22", "12-month price target", bold=True); put(ws, "F22", "=SUM(F19:F21)", F_PS, bold=True, fill=TINT)
topline(ws, 22, 2, 7)
put(ws, "B23", '="Method: "&Inputs!$D$73', italic=True, color="595959")

header_bar(ws, 25, 2, 7, "Football field (implied share price, $)")
for i, h in enumerate(["Method", "Low", "High", "Range (chart)", "Detail"]):
    put(ws, f"{chr(ord('B') + i)}26", h, bold=True, color=NAVY)
ff = [
    (27, '=IF(Inputs!$D$77=1,"Comps: EV / NTM EBITDA","Comps: EV / LTM EBITDA")', "=IF(Inputs!$D$77=1,Comps!$H$39,Comps!$H$42)", "=IF(Inputs!$D$77=1,Comps!$J$39,Comps!$J$42)",
     '="Adj. 25th-75th: "&TEXT(IF(Inputs!$D$77=1,Comps!$E$39+Comps!$L$39,Comps!$E$42+Comps!$L$42),"0.0x")&" - "&TEXT(IF(Inputs!$D$77=1,Comps!$G$39+Comps!$L$39,Comps!$G$42+Comps!$L$42),"0.0x")'),
    (28, '=IF(Inputs!$D$77=1,"Comps: P / NTM EPS","Comps: P / LTM EPS")', "=IF(Inputs!$D$77=1,Comps!$H$40,Comps!$H$44)", "=IF(Inputs!$D$77=1,Comps!$J$40,Comps!$J$44)",
     '="Adj. 25th-75th: "&TEXT(IF(Inputs!$D$77=1,Comps!$E$40+Comps!$L$40,Comps!$E$44+Comps!$L$44),"0.0x")&" - "&TEXT(IF(Inputs!$D$77=1,Comps!$G$40+Comps!$L$40,Comps!$G$44+Comps!$L$44),"0.0x")'),
    (29, '=IF(Inputs!$D$77=1,"Comps: EV / NTM revenue","Comps: EV / LTM revenue")', "=IF(Inputs!$D$77=1,Comps!$H$41,Comps!$H$43)", "=IF(Inputs!$D$77=1,Comps!$J$41,Comps!$J$43)",
     '="Adj. 25th-75th: "&TEXT(IF(Inputs!$D$77=1,Comps!$E$41+Comps!$L$41,Comps!$E$43+Comps!$L$43),"0.0x")&" - "&TEXT(IF(Inputs!$D$77=1,Comps!$G$41+Comps!$L$41,Comps!$G$43+Comps!$L$43),"0.0x")'),
    (30, "DCF: perpetuity growth", "=Sensitivity!$D$24", "=Sensitivity!$E$24", '="WACC "&TEXT(Sensitivity!$B$8,"0.0%")&"-"&TEXT(Sensitivity!$B$10,"0.0%")&", g "&TEXT(Sensitivity!$D$6,"0.0%")&"-"&TEXT(Sensitivity!$F$6,"0.0%")'),
    (31, "DCF: exit multiple", "=Sensitivity!$D$25", "=Sensitivity!$E$25", '="WACC "&TEXT(Sensitivity!$I$8,"0.0%")&"-"&TEXT(Sensitivity!$I$10,"0.0%")&", "&TEXT(Sensitivity!$K$6,"0.0x")&"-"&TEXT(Sensitivity!$M$6,"0.0x")'),
    (32, "52-week trading range", '=IF(N(Inputs!$D$25)=0,"",Inputs!$D$25)', '=IF(N(Inputs!$D$26)=0,"",Inputs!$D$26)', '="Low - high close"'),
    (33, "Analyst price targets", '=IF(N(Inputs!$D$27)=0,"",Inputs!$D$27)', '=IF(N(Inputs!$D$28)=0,"",Inputs!$D$28)', '=IF(N(Inputs!$D$27)=0,"Not available","Consensus low - high")'),
    (34, "Own 5-year average multiples", '=IF(AND(N(Inputs!$D$91)>0,N(Inputs!$D$92)>0),MIN((Inputs!$D$91*Comps!$D$42-DCF!$D$60)/DCF!$D$58,Inputs!$D$92*Comps!$D$44),IF(N(Inputs!$D$91)>0,(Inputs!$D$91*Comps!$D$42-DCF!$D$60)/DCF!$D$58,IF(N(Inputs!$D$92)>0,Inputs!$D$92*Comps!$D$44,"")))',
     '=IF(AND(N(Inputs!$D$91)>0,N(Inputs!$D$92)>0),MAX((Inputs!$D$91*Comps!$D$42-DCF!$D$60)/DCF!$D$58,Inputs!$D$92*Comps!$D$44),IF(N(Inputs!$D$91)>0,(Inputs!$D$91*Comps!$D$42-DCF!$D$60)/DCF!$D$58,IF(N(Inputs!$D$92)>0,Inputs!$D$92*Comps!$D$44,"")))',
     '=IF(AND(N(Inputs!$D$91)=0,N(Inputs!$D$92)=0),"Not available",TEXT(Inputs!$D$91,"0.0x")&" EV/EBITDA, "&TEXT(Inputs!$D$92,"0.0x")&" P/E on LTM (reported)")'),
]
for r, lab, lo, hi, det in ff:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", lo, F_PS); put(ws, f"D{r}", hi, F_PS)
    put(ws, f"E{r}", f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(D{r})),D{r}-C{r},"")', F_PS); put(ws, f"F{r}", det, italic=True, color="595959")
put(ws, "B35", "Current price / 12-month target", italic=True); put(ws, "C35", "=C7", F_PS); put(ws, "D35", "=C6", F_PS)
chart = BarChart(); chart.type = "bar"; chart.grouping = "stacked"; chart.overlap = 100
chart.title = "Valuation football field ($ per share)"
data = Reference(ws, min_col=3, max_col=3, min_row=26, max_row=34)
data2 = Reference(ws, min_col=5, max_col=5, min_row=26, max_row=34)
cats = Reference(ws, min_col=2, min_row=27, max_row=34)
chart.add_data(data, titles_from_data=True); chart.add_data(data2, titles_from_data=True); chart.set_categories(cats)
chart.series[0].graphicalProperties.noFill = True; chart.series[0].graphicalProperties.line.noFill = True
chart.series[1].graphicalProperties.solidFill = NAVY
chart.legend = None; chart.y_axis.majorGridlines = None
chart.x_axis.scaling.orientation = "maxMin"; chart.y_axis.crosses = "max"; chart.y_axis.majorTickMark = "out"; chart.x_axis.tickLblPos = "low"
chart.roundedCorners = False; chart.x_axis.delete = False; chart.y_axis.delete = False
chart.y_axis.number_format = '$#,##0'; chart.height = 7.5; chart.width = 16
ws.add_chart(chart, "I4")

header_bar(ws, 36, 2, 7, "Market data")
md = [(37, "Share price ($)", "=Inputs!$D$19", F_PS), (38, "52-week range ($)", '=TEXT(Inputs!$D$25,"$0.00")&" - "&TEXT(Inputs!$D$26,"$0.00")', None),
      (39, "Market cap ($mm)", "=Inputs!$D$19*DCF!$D$58", F_MONEY), (40, "Enterprise value ($mm)", "=DCF!$D$61", F_MONEY),
      (41, "Fully diluted shares (mm)", "=DCF!$D$58", F_MONEY1), (42, "Average daily volume (mm)", "=Inputs!$D$29", F_MONEY1),
      (43, "Beta (used in WACC)", "=WACC!$D$8", F_NUM2), (44, "Dividend yield", '=IF(Inputs!$D$19=0,"",Inputs!$D$30/Inputs!$D$19)', F_PCT),
      (45, "WACC", "=WACC!$D$28", F_PCT2), (46, "Net debt & other claims ($mm)", "=DCF!$D$60", F_MONEY)]
for r, lab, f, fmt in md: put(ws, f"B{r}", lab); put(ws, f"C{r}", f, fmt, align="right")

header_bar(ws, 48, 2, 7, "Financial summary (feeds report page 1)")
cols_fs = [("C", "G"), ("D", "H"), ("E", "I"), ("F", "J")]  # summary col -> model col (FY-1A, FY0A, FY1E, FY2E)
for sc, mc in cols_fs:
    put(ws, f"{sc}49", f"=Model!{mc}4", bold=True, color=NAVY, align="right")
fs = [(50, "Revenue ($mm)", lambda m: f"=Model!{m}7", F_MONEY), (51, "Revenue growth", lambda m: f"=Model!{m}8", F_PCT),
      (52, "EBITDA ($mm)", lambda m: f"=Model!{m}18", F_MONEY), (53, "EBITDA margin", lambda m: f"=Model!{m}19", F_PCT),
      (54, "Diluted EPS ($)", lambda m: f"=Model!{m}25", F_PS), (55, "P / E (at current price)", lambda m: f'=IF(N(Model!{m}25)<=0,"NM",Inputs!$D$19/Model!{m}25)', F_MULT),
      (56, "EV / EBITDA (current EV)", lambda m: f'=IF(N(Model!{m}18)<=0,"NM",DCF!$D$61/Model!{m}18)', F_MULT),
      (57, "Unlevered FCF ($mm)", lambda m: (f"=DCF!{m}15" if m in FC else '="-"'), F_MONEY)]
for r, lab, f, fmt in fs:
    put(ws, f"B{r}", lab)
    for sc, mc in cols_fs: put(ws, f"{sc}{r}", f(mc), fmt, align="right")

header_bar(ws, 59, 2, 7, "DCF detail")
dd = [(60, "Enterprise value ($mm)", "=DCF!$D$34", "=DCF!$F$34", F_MONEY), (61, "Equity value ($mm)", "=DCF!$D$42", "=DCF!$F$42", F_MONEY),
      (62, "Implied share price ($)", "=DCF!$D$44", "=DCF!$F$44", F_PS), (63, "PV of terminal value % of EV", "=DCF!$D$35", "=DCF!$F$35", F_PCT),
      (64, "Terminal growth / exit multiple", "=DCF!$D$28", "=DCF!$F$28", None),
      (65, "Implied exit multiple / implied growth", "=DCF!$D$49", "=DCF!$F$49", None)]
put(ws, "C59", "Perpetuity", bold=True, color="FFFFFF", align="right"); put(ws, "D59", "Exit multiple", bold=True, color="FFFFFF", align="right")
for r, lab, a, b, fmt in dd:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", a, fmt or (F_PCT2 if r == 64 else F_MULT)); put(ws, f"D{r}", b, fmt or (F_MULT if r == 64 else F_PCT2))
header_bar(ws, 67, 2, 7, "Scenario 12-month price targets")
for i, h in enumerate(["Bear", "Base", "Bull"]): put(ws, f"{'CDE'[i]}68", h, bold=True, color=NAVY, align="right")
put(ws, "B69", "12-month price target ($)"); put(ws, "B70", "Expected total return")
for i, col in enumerate("HIJ"):
    put(ws, f"{'CDE'[i]}69", f"=Scenarios!{col}95", F_PS); put(ws, f"{'CDE'[i]}70", f"=Scenarios!{col}96", F_PCT)

# =====================================================================================
# CHECKS
# =====================================================================================
ws = S["Checks"]
title(ws, "Model Integrity Checks")
widths(ws, {"A": 2, "B": 62, "C": 3, "D": 14, "E": 3, "F": 70})
put(ws, "B4", "Overall status", bold=True)
checks = [
    (7, "Sensitivity centre = DCF price (perpetuity)", "=IF(ABS(Sensitivity!E9-DCF!D44)<0.005,\"OK\",\"ERROR\")", "Grid rebuilds the DCF independently"),
    (8, "Sensitivity centre = DCF price (exit multiple)", "=IF(ABS(Sensitivity!L9-DCF!F44)<0.005,\"OK\",\"ERROR\")", ""),
    (9, "Scenario engine (active case) = DCF price, perpetuity", "=IF(ABS(INDEX(Scenarios!H93:J93,Inputs!D15)-DCF!D44)<0.005,\"OK\",\"ERROR\")", "Independent rebuild on Scenarios tab"),
    (10, "Scenario engine (active case) = DCF price, exit multiple", "=IF(ABS(INDEX(Scenarios!H94:J94,Inputs!D15)-DCF!F44)<0.005,\"OK\",\"ERROR\")", ""),
    (11, "Scenario engine (active case) = 12-month price target", "=IF(AND(INDEX(Scenarios!H95:J95,Inputs!D15)=\"\",Summary!C6=\"\"),\"OK\",IFERROR(IF(ABS(INDEX(Scenarios!H95:J95,Inputs!D15)-Summary!C6)<0.005,\"OK\",\"ERROR\"),\"ERROR\"))", ""),
    (12, "WACC above terminal growth in every case", "=IF(AND(WACC!D28>Assumptions!I20,WACC!D28>Assumptions!I30,WACC!D28>Assumptions!I40),\"OK\",\"ERROR\")", "Gordon Growth formula breaks if g >= WACC"),
    (13, "Valuation date falls within FY1 (or within 120 days after, while the 10-K is pending)", "=IF(AND(Inputs!D14>=Inputs!D13,Inputs!D14<DCF!I20),\"OK\",IF(AND(Inputs!D14>=DCF!I20,Inputs!D14<DCF!I20+120),\"OK (10-K pending)\",\"ERROR\"))", "If FY1 has ended, its cash flow is excluded (stub = 0); update FY0 once the new 10-K is filed"),
    (14, "Price target weights total 100%", "=IF(ABS(SUM(Inputs!D63:D65)-1)<0.0001,\"OK\",\"ERROR\")", ""),
    (15, "Comps weights total 100%", "=IF(ABS(SUM(Inputs!D68:D70)-1)<0.0001,\"OK\",\"ERROR\")", ""),
    (16, "Scenario selector is 1, 2 or 3", "=IF(OR(Inputs!D15=1,Inputs!D15=2,Inputs!D15=3),\"OK\",\"ERROR\")", ""),
    (17, "FY0 revenue entered", "=IF(N(Historicals!H7)>0,\"OK\",\"ERROR\")", ""),
    (18, "Model revenue ties to Historicals (all actual years)", "=IF(ABS(SUM(Model!D7:H7)-SUM(Historicals!D7:H7))<0.5,\"OK\",\"ERROR\")", ""),
    (19, "Model EBIT ties to reported EBIT (all actual years)", "=IF(ABS(SUM(Model!D15:H15)-SUM(Historicals!D12:H12))<0.5,\"OK\",\"ERROR\")", ""),
    (21, "Scenario engine (active case) = comps price", "=IF(AND(INDEX(Scenarios!H25:H79,1+27*(Inputs!D15-1))=\"\",Comps!I49=\"\"),\"OK\",IFERROR(IF(ABS(INDEX(Scenarios!H25:H79,1+27*(Inputs!D15-1))-Comps!I49)<0.005,\"OK\",\"ERROR\"),\"ERROR\"))", "Comps re-run on each case's FY1 forecast"),
    (20, "At least 3 peers entered", '=IF(COUNTA(Comps!B7:B14)>=3,"OK",IF(AND(Inputs!$D$65>0,COUNTA(Comps!B7:B14)=0),"ERROR","WARN"))', "ERROR only when comps carry weight with no peers; few peers (e.g. US railroads) is a warning"),
    (23, "PV of terminal value below 80% of EV (perpetuity)", '=IF(DCF!D35<0.8,"OK","WARN")', "Warning only: value depends heavily on the terminal assumption"),
    (24, "Implied perpetuity growth from exit multiple between 0% and 5%", '=IF(AND(DCF!F49>=0,DCF!F49<=0.05),"OK","WARN")', "Warning only: exit multiple may be inconsistent with long-run growth"),
    (25, "Implied exit multiple from perpetuity method within peer min-max", '=IF(AND(DCF!D49>=Comps!G33,DCF!D49<=Comps!G28),"OK","WARN")', "Warning only"),
    (26, "Other operating expense plug small vs. revenue (FY0)", '=IF(ABS(Historicals!H42)<0.05,"OK","WARN")', "Large plug: check the reported EBIT and expense inputs"),
]
put(ws, "B6", "Errors (must be OK)", bold=True, color=NAVY); put(ws, "B22", "Warnings (judgment)", bold=True, color=NAVY)
for r, lab, f, note in checks:
    put(ws, f"B{r}", lab); put(ws, f"D{r}", f, align="center", bold=True); put(ws, f"F{r}", note, italic=True, color="595959")
put(ws, "D4", '=IF(COUNTIF(D7:D21,"ERROR")>0,"ERROR",IF(COUNTIF(D23:D26,"WARN")>0,"OK (with warnings)","ALL OK"))', bold=True, align="center")
for rng in ["D4", "D7:D26"]:
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("ERROR",{rng.split(":")[0]}))'], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("WARN",{rng.split(":")[0]}))'], fill=PatternFill("solid", fgColor="FFE699")))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({rng.split(":")[0]},2)="OK"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{rng.split(":")[0]}="ALL OK"'], fill=PatternFill("solid", fgColor="C6EFCE")))

# =====================================================================================
# SOURCES
# =====================================================================================
ws = S["Sources"]
title(ws, "Sources and Assumption Log")
widths(ws, {"A": 2, "B": 5, "C": 38, "D": 16, "E": 46, "F": 14, "G": 50})
header_bar(ws, 4, 2, 7)
for i, h in enumerate(["#", "Item", "Value", "Source (document, page, link)", "Date accessed", "Why / how it was used"]):
    put(ws, f"{chr(ord('B') + i)}4", h, bold=True, color="FFFFFF")
src = [
    ("Historical financials (FY-4 to FY0)", None, "[Company] Form 10-K filings, SEC EDGAR XBRL company facts API, [link]", "Income statement, balance sheet and cash flow inputs"),
    ("Share price", "=Inputs!D19", "[Data provider], close on valuation date", ""),
    ("Basic shares outstanding", "=Inputs!D20", "[10-Q cover page], [link]", ""),
    ("Options, RSUs and exercise price", "=Inputs!D21", "[10-K equity compensation note, page X]", "Treasury stock method"),
    ("Cash, debt, leases, NCI, investments", "=Inputs!D44", "[Latest 10-Q balance sheet], [link]", "EV to equity bridge"),
    ("Risk-free rate", "=Inputs!D46", "FRED DGS10, [date], https://fred.stlouisfed.org/series/DGS10", "CAPM"),
    ("Equity risk premium", "=Inputs!D47", "Damodaran implied ERP, Oct 1, 2026, https://pages.stern.nyu.edu/~adamodar/", "CAPM"),
    ("Beta", "=Inputs!D31", "[Data provider], 5-year monthly", "CAPM"),
    ("Pre-tax cost of debt", "=Inputs!D50", "[Bond YTM or interest / average debt]", "WACC"),
    ("Base case revenue growth (FY1)", "=Assumptions!I26", "[Management guidance / consensus / earnings call, link]", "[Reasoning]"),
    ("Base case gross margin (FY1)", "=Assumptions!I27", "[Source]", "[Reasoning]"),
    ("Terminal growth rate", "=Assumptions!I12", "[Long-run GDP / inflation reasoning]", "Perpetuity growth method"),
    ("Exit multiple", "=Assumptions!I13", "[Peer median EV/EBITDA, Comps tab]", "Exit multiple method"),
    ("Peer set and peer data", None, "[Data provider] as of [date]", "[One line per peer on why it is comparable]"),
    ("52-week range, analyst targets", "=Inputs!D25", "[Data provider / news]", "Football field reference only"),
]
for i, (item, val, s, why) in enumerate(src):
    r = 5 + i
    put(ws, f"B{r}", i + 1); put(ws, f"C{r}", item)
    if val: put(ws, f"D{r}", val, F_PCT2 if "Inputs!D4" in val or "Assumptions" in val else F_MONEY1)
    inp(ws, f"E{r}", s); inp(ws, f"F{r}", "[date]"); inp(ws, f"G{r}", why)
for r in (11, 12, 13, 14, 15):
    ws[f"D{r}"].number_format = F_PCT2
ws["D17"].number_format = F_MULT; ws["D6"].number_format = F_PS; ws["D19"].number_format = F_PS; ws["D12"].number_format = F_NUM2
ws["D9"].number_format = F_MONEY
section(ws, "B22", "Methodology notes")
notes = [
    "Unlevered FCF = EBIT x (1 - tax rate) + D&A - CapEx - increase in net working capital. Stock-based compensation is treated as a real cost (not added back).",
    "Perpetuity (Gordon Growth) terminal value = final-year NOPAT x (1 - g / RONIC) x (1 + g) / (WACC - g) (McKinsey value-driver formula; RONIC = historical ROIC floored at WACC). Exit multiple terminal value = final-year EBITDA x EV/EBITDA multiple.",
    "Peer multiples are adjusted for the company's growth (EV/EBITDA, P/E) or EBITDA margin (EV/revenue) versus the peer median, using the peer regression slope scaled by R-squared.",
    "Mid-year convention and a stub period for FY1 are applied; the exit-multiple terminal value is discounted from the end of the final year.",
    "Equity value = enterprise value - debt - preferred - noncontrolling interest + cash and investments; per-share value uses treasury-stock-method diluted shares.",
    "WACC uses CAPM for the cost of equity and market-value weights (or a target structure). The company's own regression beta is adjusted toward 1.0 (Blume, 0.67 x raw + 0.33); the preferred bottom-up beta is the median of peer betas, unlevered and relevered at the company's debt/equity with the Hamada formula.",
    "Comps use the peer median NTM multiples; the 25th-75th percentile range feeds the football field. NTM for the company = FY1 forecast.",
    "Fair value today = weighted average of the three methods (primary method 50-60%). The 12-month target rolls it forward at the cost of equity, less dividends. Rating = expected 12-month total return vs. Inputs thresholds.",
]
for i, n in enumerate(notes):
    put(ws, f"B{23 + i}", f"{i + 1}."); put(ws, f"C{23 + i}", n)

# =====================================================================================
# COVER
# =====================================================================================
ws = S["Cover"]
ws.sheet_view.showGridLines = True
widths(ws, {"A": 2, "B": 30, "C": 80})
put(ws, "B2", "Equity Valuation Model", bold=True, color=NAVY, size=18)
put(ws, "B3", '=Inputs!$D$5&" ("&Inputs!$D$7&": "&Inputs!$D$6&")"', bold=True, size=13)
put(ws, "B4", '="Prepared by "&Inputs!$D$74&"  |  "&Inputs!$D$75', italic=True, color="595959")
put(ws, "B5", '="Built with AI assistance (Claude). Purpose: "&Inputs!$D$76&". Not investment advice."', italic=True, color="595959")
put(ws, "B7", "Recommendation", bold=True); put(ws, "C7", '=Summary!C5&"  |  Price target "&TEXT(Summary!C6,"$0.00")&"  |  Expected total return "&TEXT(Summary!C9,"0.0%")', bold=True)
put(ws, "B8", "Model status", bold=True); put(ws, "C8", "=Checks!D4", bold=True)
header_bar(ws, 10, 2, 3, "Colour legend")
leg = [("Blue text", "Hard-coded input: type here", BLUE_IN, None), ("Yellow fill", "Key assumption: review first", BLUE_IN, "FFFF00"),
       ("Black text", "Formula on the same tab: do not overwrite", "000000", None), ("Green text", "Formula linking to another tab: do not overwrite", GREEN, None)]
for i, (a, b, c, fill) in enumerate(leg):
    put(ws, f"B{11 + i}", a, color=c, fill=fill); put(ws, f"C{11 + i}", b)
header_bar(ws, 16, 2, 3, "Tabs")
tabs = [("Summary", "Recommendation, price target build, football field, market data, financial summary (feeds the report and deck)"),
        ("Inputs", "Company details, market data, balance sheet bridge items, WACC inputs, weights"),
        ("Historicals", "Five years of reported financials and the ratios used to set assumptions"),
        ("Assumptions", "Bear / Base / Bull forecast drivers; the active case is chosen on Inputs"),
        ("Model", "Five-year operating forecast: income statement, working capital, CapEx"),
        ("WACC", "CAPM cost of equity, cost of debt, capital structure, peer beta relevering"),
        ("DCF", "Unlevered FCF, discounting, perpetuity growth and exit multiple valuations, equity bridge"),
        ("Sensitivity", "Implied price vs. WACC, terminal growth and exit multiple"),
        ("Comps", "Peer trading multiples, statistics and implied share prices"),
        ("Scenarios", "All three cases valued side by side"),
        ("Checks", "Integrity tests; every error check must read OK"),
        ("Sources", "Where every input came from, plus methodology notes")]
for i, (a, b) in enumerate(tabs):
    put(ws, f"B{17 + i}", a, bold=True); put(ws, f"C{17 + i}", b)
    ws[f"B{17 + i}"].hyperlink = f"#'{a}'!A1"
header_bar(ws, 30, 2, 3, "How to use")
steps = ["1. Inputs: enter company details, share price, share count, balance sheet items and WACC inputs.",
         "2. Historicals: enter five years of reported figures from the 10-K (blue cells).",
         "3. Assumptions: set Bear / Base / Bull drivers using the historical ratios shown beside them.",
         "4. Comps: enter 5-8 peers with market data and LTM / NTM figures.",
         "5. Check the Checks tab reads ALL OK, then read results on Summary.",
         "6. Log every source on the Sources tab."]
for i, s_ in enumerate(steps): put(ws, f"B{31 + i}", s_)

# freeze panes and print setup
for n, ref in [("Historicals", "D5"), ("Assumptions", "D5"), ("Model", "D5"), ("DCF", "D5"), ("Comps", "D7")]:
    S[n].freeze_panes = ref
for ws in S.values():
    ws.sheet_view.zoomScale = 90
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0

# defined names for the app to read outputs
for nm, ref in {"Out_Recommendation": "Summary!$C$5", "Out_PriceTarget": "Summary!$C$6", "Out_TotalReturn": "Summary!$C$9", "Out_FairValueToday": "Summary!$F$19",
                "Out_Price_PGM": "DCF!$D$44", "Out_Price_Exit": "DCF!$F$44", "Out_Price_Comps": "Comps!$I$49",
                "Out_WACC": "WACC!$D$28", "Out_Checks": "Checks!$D$4", "In_Scenario": "Inputs!$D$15"}.items():
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)

wb.active = 0
wb.save("Valuation_Model_Template.xlsx")
print("saved")
