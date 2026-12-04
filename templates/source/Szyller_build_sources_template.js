// Equity research report template (Word), matching the pitch deck's style.
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  AlignmentType, HeadingLevel, LevelFormat, Header, Footer, PageNumber, PageBreak, TabStopType, VerticalAlign,
} = require("docx");

const NAVY = "1B2A47", BLUE = "2E6DB4", TINT = "E8EEF7", GRAY = "6B7280", LINE = "D9D9D9";
const BODY = "Calibri", HEAD = "Cambria";
const CW = 10080; // 7" content width (Letter, 0.75" margins)

// ---------- helpers ----------
const run = (text, o = {}) => new TextRun({ text, font: BODY, ...o });
const P = (children, o = {}) => new Paragraph({ children: typeof children === "string" ? [run(children)] : children, spacing: { after: 120 }, ...o });
const guide = (text, o = {}) => P([run(text, { italics: true, color: GRAY })], o);
const lead = (bold, rest) => P([run(bold, { bold: true, color: NAVY }), run(rest, { italics: true, color: GRAY })]);
const bullet = (children) => new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 80 }, children: typeof children === "string" ? [run(children, { italics: true, color: GRAY })] : children });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)], border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: NAVY, space: 2 } } });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const caption = (t) => P([run(t, { bold: true, size: 18, color: NAVY })], { spacing: { before: 120, after: 60 }, keepNext: true });
const source = (t) => P([run("Source: " + t, { italics: true, size: 16, color: GRAY })], { spacing: { before: 40, after: 160 } });
const pageBreak = () => new Paragraph({ children: [new PageBreak()] });

const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const borders = { top: border, bottom: border, left: border, right: border };
const noB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noB, bottom: noB, left: noB, right: noB };

function cell(text, w, o = {}) {
  const { fill, bold, color, align, size = 18, italics } = o;
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, borders: o.borders || borders,
    shading: fill ? { fill, type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 50, bottom: 50, left: 90, right: 90 }, verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: align || AlignmentType.LEFT, children: [run(text, { bold, color, size, italics })] })],
  });
}
// header row navy; numbers right-aligned except first column; highlight rows by index
function table(headers, rows, widths, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const hl = o.highlight || [], shade = o.shade || [];
  return new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, widths[i], { fill: NAVY, bold: true, color: "FFFFFF", align: i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER })) }),
      ...rows.map((r, ri) => new TableRow({ children: r.map((t, i) => cell(t, widths[i], {
        fill: hl.includes(ri) ? BLUE : shade.includes(ri) ? TINT : undefined,
        color: hl.includes(ri) ? "FFFFFF" : undefined, bold: hl.includes(ri) || shade.includes(ri) || (o.boldFirst && i === 0),
        align: i === 0 || (o.leftCols || []).includes(i) ? AlignmentType.LEFT : AlignmentType.CENTER,
      })) })),
    ],
  });
}
// shaded placeholder box for a chart
function chartBox(text, h = 1800, W = CW) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ height: { value: h, rule: "atLeast" }, children: [new TableCell({
      width: { size: W, type: WidthType.DXA }, shading: { fill: TINT, type: ShadingType.CLEAR, color: "auto" },
      borders: { top: { style: BorderStyle.DASHED, size: 4, color: BLUE }, bottom: { style: BorderStyle.DASHED, size: 4, color: BLUE }, left: { style: BorderStyle.DASHED, size: 4, color: BLUE }, right: { style: BorderStyle.DASHED, size: 4, color: BLUE } },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [run(text, { italics: true, color: BLUE })] })],
    })] })],
  });
}
const gap = () => new Paragraph({ spacing: { after: 60 }, children: [] });

// ================= Sources & Methodology template =================
const banner = new Paragraph({
  shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" }, spacing: { after: 200 },
  tabStops: [{ type: TabStopType.RIGHT, position: CW - 100 }],
  children: [run(" SOURCES & METHODOLOGY", { bold: true, color: "FFFFFF", size: 20 }), run("\t[Month DD, YYYY] ", { color: "FFFFFF", size: 18 })],
});
const L = { leftCols: [] };
const cite = (n) => `[${n}]`;

const body = [
  banner,
  new Paragraph({ spacing: { after: 60 }, children: [run("[Company Name] ([EXCHANGE]: [TICKER])", { font: HEAD, bold: true, size: 32, color: NAVY })] }),
  new Paragraph({ spacing: { after: 60 }, children: [run("Companion to the equity research report, pitch deck and valuation model dated [Month DD, YYYY]", { italics: true, color: GRAY })] }),
  new Paragraph({ spacing: { after: 200 }, children: [run("Prepared by Kacper Szyller  |  B.S. Mechanical Engineering (2027), B.A. Economics (2028), University of Notre Dame  |  Prepared with AI assistance (Claude)  |  [Purpose, e.g. personal research]. Not investment advice.", { size: 18, color: GRAY })] }),
  guide("[Purpose: lets any reader trace every number and claim in the report, deck and model back to its origin. Bracketed numbers such as [1] match the citations used in the report and deck.]"),

  H2("At a Glance"),
  table(["Item", "Value"], [
    ["Recommendation / 12-month price target", "[BUY] / $[XX.XX]"],
    ["Current price (as of [date]) / expected total return", "$[XX.XX] / [XX.X]%"],
    ["Primary valuation method and why", "[One sentence from the model's Inputs tab]"],
    ["Method weights (DCF perpetuity / DCF exit / comps)", "[XX]% / [XX]% / [XX]%"],
    ["Number of sources cited", "[XX]"],
    ["Model integrity checks", "[ALL OK / OK (with warnings): list warnings]"],
  ], [4600, 5480], { boldFirst: true, leftCols: [1] }),
  gap(),

  H1("1. Sources"),
  guide("[Every source gets one number, used everywhere. Include the link and the date accessed. Paraphrase; do not copy text from sources.]"),
  H2("1.1 Company Filings and Disclosures (Primary Sources)"),
  table(["#", "Document", "Period", "Used for", "Link", "Accessed"], [
    ["[1]", "Form 10-K", "FY[YYYY]", "Historical financials, segments, risk factors", "[sec.gov link]", "[date]"],
    ["[2]", "Form 10-Q", "Q[X] [YYYY]", "Latest balance sheet, share count", "[sec.gov link]", "[date]"],
    ["[3]", "Earnings call transcript", "Q[X] [YYYY]", "Management guidance, thesis evidence", "[link]", "[date]"],
    ["[4]", "Investor presentation", "[Month YYYY]", "Strategy, targets, segment detail", "[link]", "[date]"],
    ["[5]", "Proxy statement (DEF 14A)", "[YYYY]", "Management, compensation, governance", "[link]", "[date]"],
  ], [500, 2000, 1100, 3180, 2100, 1200], { leftCols: [1, 3, 4] }),
  H2("1.2 Market and Macroeconomic Data"),
  table(["#", "Data item", "Value", "Provider", "As of", "Link"], [
    ["[6]", "Share price, 52-week range, volume", "$[XX.XX]", "Financial Modeling Prep", "[date]", "[link]"],
    ["[7]", "Beta (5-year monthly)", "[X.XX]", "Financial Modeling Prep", "[date]", "[link]"],
    ["[8]", "10-year U.S. Treasury yield (risk-free rate)", "[X.XX]%", "FRED, series DGS10", "[date]", "fred.stlouisfed.org/series/DGS10"],
    ["[9]", "Implied equity risk premium", "[X.XX]%", "A. Damodaran, NYU Stern", "[date]", "pages.stern.nyu.edu/~adamodar"],
    ["[10]", "Analyst price target range", "$[XX] – $[XX]", "[Provider / news source]", "[date]", "[link]"],
  ], [500, 3000, 1200, 2280, 1100, 2000], { leftCols: [1, 3, 5] }),
  H2("1.3 Research and Industry Sources"),
  table(["#", "Source", "Date", "Information used", "Link"], [
    ["[11]", "[Industry report / trade association]", "[date]", "[Market size and growth forecast]", "[link]"],
    ["[12]", "[News article: publication, headline]", "[date]", "[Recent event cited in thesis or catalysts]", "[link]"],
    ["[13]", "[Competitor filing or presentation]", "[date]", "[Competitive positioning data]", "[link]"],
  ], [600, 3000, 1100, 3280, 2100], { leftCols: [1, 3, 4] }),
  H2("1.4 Peer Set for Comparable Company Analysis"),
  table(["Company", "Ticker", "Why it is comparable", "Data source"], [
    ["[Peer 1]", "[TKR]", "[Business model, end markets, size or growth similarity]", "[6], [10-K link]"],
    ["[Peer 2]", "[TKR]", "[Reason]", "[6]"],
    ["[Peer 3]", "[TKR]", "[Reason]", "[6]"],
    ["[Excluded: Company X]", "[TKR]", "[Why it was considered and left out]", "–"],
  ], [2200, 900, 5080, 1900], { boldFirst: true, leftCols: [2, 3] }),
  gap(),

  H1("2. Assumption Log"),
  guide("[Every forecast and valuation input, its value in each case, and the source behind it. Values come from the model's Assumptions and Inputs tabs.]"),
  table(["Assumption", "Bear", "Base", "Bull", "Basis and source"], [
    ["Revenue growth (5-yr CAGR)", "[X.X]%", "[X.X]%", "[X.X]%", "[Guidance / consensus / history] [3]"],
    ["Gross margin (FY5)", "[XX.X]%", "[XX.X]%", "[XX.X]%", "[Reason] [1]"],
    ["SG&A and R&D % of revenue", "[XX.X]%", "[XX.X]%", "[XX.X]%", "[Reason] [1]"],
    ["Terminal growth rate", "[X.X]%", "[X.X]%", "[X.X]%", "[Long-run GDP and inflation reasoning]"],
    ["Exit EV/EBITDA multiple", "[X.X]x", "[X.X]x", "[X.X]x", "[Peer median, Section 1.4] [6]"],
    ["CapEx, D&A, working capital days", "All cases", "[Values]", "", "[Historical averages] [1]"],
    ["WACC (cost of equity [X.X]%, after-tax cost of debt [X.X]%)", "All cases", "[X.X]%", "", "[8], [9], [7], [1]"],
    ["Method weights", "All cases", "[XX/XX/XX]", "", "[Primary method rationale]"],
  ], [3100, 1000, 1000, 1000, 3980], { boldFirst: true, leftCols: [4] }),
  gap(),

  H1("3. Methodology"),
  H2("3.1 Valuation Approach"),
  P([run("Discounted cash flow. ", { bold: true, color: NAVY }), run("Unlevered free cash flow (EBIT after tax + D&A – CapEx – increase in working capital), forecast for five years and discounted at WACC with the mid-year convention. Perpetuity method: years 6–10 fade revenue growth from the year-5 rate to the terminal rate while reinvestment moves to growth ÷ return on new capital (McKinsey value-driver formula), then terminal value = NOPAT × (1 – g ÷ RONIC) × (1 + g) ÷ (WACC – g), with RONIC = historical ROIC floored at WACC. Exit method: year-5 EBITDA × peer EV/EBITDA. WACC uses CAPM with a bottom-up beta (median peer beta, unlevered and relevered at the company’s debt/equity, then adjusted toward 1.0 as Bloomberg does, with a 0.6 floor); when the 10-year Treasury yield is held far below its normal level (as in 2020–22), a normalized 3.5% risk-free rate is used, following valuation practice (Kroll). Forecast margins are a three-year weighted average (latest year 50%) that leaves out any year distorted by a one-off charge; without analyst consensus, revenue growth starts from the multi-year trend blended 50/50 with 4% long-run nominal growth, because growth mean-reverts. Long-run growth is capped at the company’s own multi-year revenue trend plus two points, and when margins sit far from their multi-year median (a cyclical peak or trough) forecast margins revert to it by year five. A reverse DCF shows the growth and exit multiple implied by today’s price. Every valuation is graded High, Medium or Low confidence by automatic reasonableness checks, including a cross-check of the share count and revenue against an independent data source.")]),
  P([run("Trading comparables. ", { bold: true, color: NAVY }), run("Peer median EV/EBITDA, P/E and EV/revenue (next-twelve-month consensus, or last twelve months), with the company measured exactly like its peers; multiples above 60x EBITDA, 80x earnings or 30x revenue are excluded as outliers. Each median is then adjusted for the company’s growth (EV/EBITDA, P/E) or EBITDA margin (EV/revenue) relative to the peers, using the slope of the peer regression scaled by its R-squared, and kept inside the peer range. The 25th–75th percentile range is shown in the football field, together with the company’s own five-year median multiples as a reference.")]),
  P([run("Price target. ", { bold: true, color: NAVY }), run("A weighted fair value (primary method 50–60%), rolled forward 12 months at the cost of equity less dividends. The rating is based on expected 12-month total return: Buy above 15%, Sell below –10%, otherwise Hold. Full formulas are in the accompanying Excel model.")]),
  H2("3.2 How Generative AI Was Used"),
  table(["Step", "Done by", "What happened"], [
    ["1. Data retrieval", "Code (APIs)", "Financial statements from SEC EDGAR; market data from Financial Modeling Prep; Treasury yield from FRED; equity risk premium from Damodaran."],
    ["2. Research", "AI (Claude, with web search)", "Read filings, earnings calls, presentations and news; summarized the business, industry, theses, catalysts and risks with citations."],
    ["3. Assumptions", "AI, within set ranges", "Proposed bear, base and bull drivers, peer set and method weights, each with a written reason and source."],
    ["4. Calculation", "Excel formulas", "All arithmetic done by live formulas in the model; the AI typed only into input cells, never into formulas."],
    ["5. Checks", "Model + code", "Integrity checks run (Section 3.3); any error sent the AI back to revise its inputs."],
    ["6. Writing", "AI, from model outputs", "Drafted the report, deck and this document from the model's Summary tab."],
    ["7. Review", "Author", "[What the author reviewed or changed]"],
  ], [1700, 2100, 6280], { boldFirst: true, leftCols: [1, 2] }),
  H2("3.3 Verification and Quality Controls"),
  table(["Check", "Result"], [
    ["Model integrity checks (sensitivity and scenario rebuilds tie to the DCF; weights total 100%; WACC above terminal growth)", "[ALL OK]"],
    ["Model historicals tie to the 10-K (revenue, EBIT, net income)", "[OK]"],
    ["Every number in the report and deck traced to the model or a cited source", "[OK / exceptions]"],
    ["Spot check: [3] key figures compared by hand against the original filing", "[Figures and result]"],
    ["Warnings reviewed (e.g., terminal value share of EV, implied growth)", "[Notes]"],
  ], [7480, 2600], { leftCols: [1] }),
  H2("3.4 Source Reliability (RADAR)"),
  guide("[Rate each source type on Rationale, Authority, Date, Accuracy and Relevance.]"),
  table(["Source type", "Rationale", "Authority", "Date", "Accuracy", "Relevance"], [
    ["SEC filings [1]–[2]", "Legally required disclosure", "Company, audited", "[Latest]", "High", "High"],
    ["Earnings calls / presentations [3]–[4]", "Promotes the company", "Management", "[Latest]", "Medium: forward-looking", "High"],
    ["Market data [6]–[7]", "Commercial data service", "Data vendor", "[Daily]", "High", "High"],
    ["Macro data [8]–[9]", "Public / academic", "Federal Reserve; NYU Stern", "[Date]", "High", "High"],
    ["News and industry reports [11]–[13]", "[Varies]", "[Publisher]", "[Date]", "[Rating]", "[Rating]"],
  ], [2500, 1700, 1700, 1100, 1580, 1500], { boldFirst: true }),
  H2("3.5 Limitations"),
  ...["Forecasts and AI-proposed assumptions are estimates and can be wrong; the bear and bull cases show the range.",
      "\"NTM\" figures for the company use the model's next-fiscal-year forecast rather than a true rolling twelve months.",
      "Free data sources do not include full consensus estimates or precedent M&A transactions.",
      "The model is not designed for banks and insurers, whose debt is part of operations.",
      "Generative AI can misread sources or state facts that are not in them; key figures were checked against filings (Section 3.3).",
      "[Any company-specific limitation, e.g. recent acquisition distorting historical comparisons.]"]
    .map((t, i) => new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 60 }, children: [run(t, i === 5 ? { italics: true, color: GRAY } : {})] })),
];

const doc = new Document({
  creator: "Kacper Szyller", title: "Sources and Methodology Template",
  styles: {
    default: { document: { run: { font: BODY, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: HEAD, size: 28, bold: true, color: NAVY }, paragraph: { spacing: { before: 320, after: 140 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: HEAD, size: 23, bold: true, color: BLUE }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 300, hanging: 220 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, bottom: 1080, left: 1080, right: 1080 } } },
    headers: { default: new Header({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: CW }], children: [run("[Company Name] ([TICKER])  |  Sources & Methodology", { size: 16, color: GRAY }), run("\tKacper Szyller  |  AI-Assisted Equity Research", { size: 16, color: GRAY })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: CW }], children: [run("For informational purposes only. Not investment advice.", { size: 15, italics: true, color: GRAY }), new TextRun({ children: ["\tPage ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES], size: 16, color: GRAY, font: BODY })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync("Sources_and_Methodology_Template.docx", b); console.log("ok"); });
