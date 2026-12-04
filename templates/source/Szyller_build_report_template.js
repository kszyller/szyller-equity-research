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

// ---------- Page 1 ----------
const SIDE = 3500, MAIN = CW - SIDE - 180;
const kv = (pairs, w) => new Table({
  width: { size: w, type: WidthType.DXA }, columnWidths: [w * 0.55, w * 0.45].map(Math.round),
  rows: pairs.map(([k, v], i) => new TableRow({ children: [
    cell(k, Math.round(w * 0.55), { size: 17, borders: { top: noB, left: noB, right: noB, bottom: border } }),
    cell(v, Math.round(w * 0.45), { size: 17, bold: true, align: AlignmentType.RIGHT, borders: { top: noB, left: noB, right: noB, bottom: border } }),
  ] })),
});
const sideHead = (t) => new Paragraph({ shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" }, spacing: { before: 0, after: 60 }, children: [run(" " + t, { bold: true, color: "FFFFFF", size: 18 })] });

const ratingBox = new Table({
  width: { size: SIDE, type: WidthType.DXA }, columnWidths: [SIDE],
  rows: [new TableRow({ children: [new TableCell({
    width: { size: SIDE, type: WidthType.DXA }, shading: { fill: BLUE, type: ShadingType.CLEAR, color: "auto" }, borders: noBorders,
    margins: { top: 100, bottom: 100, left: 140, right: 140 },
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [run("RATING: [BUY]", { bold: true, color: "FFFFFF", size: 28, font: HEAD })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60 }, children: [run("Price Target: $[XX.XX]", { bold: true, color: "FFFFFF", size: 20 })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Current Price: $[XX.XX]  |  Total Return: [XX.X]%", { color: "FFFFFF", size: 18 })] }),
    ],
  })] })],
});

const finSummary = new Table({
  width: { size: SIDE, type: WidthType.DXA }, columnWidths: [1100, 600, 600, 600, 600],
  rows: [
    new TableRow({ children: ["FY ($mm)", "[24A]", "[25A]", "[26E]", "[27E]"].map((h, i) => cell(h, [1100, 600, 600, 600, 600][i], { size: 15, bold: true, fill: TINT, align: i ? AlignmentType.CENTER : AlignmentType.LEFT })) }),
    ...["Revenue", "Growth %", "EBITDA", "Margin %", "EPS ($)", "P/E (x)", "EV/EBITDA (x)"].map((k) => new TableRow({ children: [k, "[X]", "[X]", "[X]", "[X]"].map((t, i) => cell(t, [1100, 600, 600, 600, 600][i], { size: 15, align: i ? AlignmentType.CENTER : AlignmentType.LEFT })) })),
  ],
});

const sidebar = [
  ratingBox, gap(),
  sideHead("KEY DATA"),
  kv([["Ticker / Exchange", "[TKR] / [NYSE]"], ["Sector", "[Sector]"], ["Industry", "[Industry]"], ["52-week range", "$[XX] – $[XX]"], ["Market cap", "$[X.X]bn"], ["Enterprise value", "$[X.X]bn"], ["Shares outstanding", "[XXX]mm"], ["Free float", "[XX]%"], ["Avg. daily volume", "[X.X]mm"], ["Beta", "[X.XX]"], ["Dividend yield", "[X.X]%"]], SIDE),
  gap(),
  sideHead("FINANCIAL SUMMARY"), finSummary, gap(),
  sideHead("ANALYST"),
  new Paragraph({ spacing: { after: 20 }, children: [run("Kacper Szyller", { bold: true, size: 18 })] }),
  new Paragraph({ spacing: { after: 20 }, children: [run("B.S. Mechanical Engineering (2027)", { size: 16, color: GRAY })] }),
  new Paragraph({ spacing: { after: 20 }, children: [run("B.A. Economics (2028)", { size: 16, color: GRAY })] }),
  new Paragraph({ spacing: { after: 20 }, children: [run("University of Notre Dame", { size: 16, color: GRAY })] }),
  new Paragraph({ children: [run("Prepared with AI assistance (Claude)", { size: 16, italics: true, color: GRAY })] }),
];

const mainCol = [
  new Paragraph({ spacing: { after: 60 }, children: [run("[Company Name] ([EXCHANGE]: [TICKER])", { font: HEAD, bold: true, size: 32, color: NAVY })] }),
  new Paragraph({ spacing: { after: 200 }, children: [run("[Headline: one line stating the call, e.g. \"Structural Demand and a Pricing Moat Support 29% Upside; Initiate at Buy\"]", { font: HEAD, italics: true, size: 24, color: BLUE })] }),
  P([run("Investment Summary. ", { bold: true, color: NAVY }), run("[3–4 sentences: what the company does, the recommendation, the price target and how it was derived, and why the market is mispricing the stock today.]", { italics: true, color: GRAY })]),
  new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 100 }, children: [run("[Thesis 1 headline]. ", { bold: true }), run("[2–3 sentences with at least one specific number and its source.]", { italics: true, color: GRAY })] }),
  new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 100 }, children: [run("[Thesis 2 headline]. ", { bold: true }), run("[2–3 sentences with at least one specific number and its source.]", { italics: true, color: GRAY })] }),
  new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 100 }, children: [run("[Thesis 3 headline]. ", { bold: true }), run("[2–3 sentences with at least one specific number and its source.]", { italics: true, color: GRAY })] }),
  P([run("Valuation. ", { bold: true, color: NAVY }), run("[2 sentences: 12-month price target of $XX.XX, using [primary method] as the primary method with [cross-checks] as cross-checks ([X]% / [X]% / [X]% weighting), rolled forward 12 months at the cost of equity; key assumptions (WACC, g, exit multiple).]", { italics: true, color: GRAY })]),
  P([run("Catalysts. ", { bold: true, color: NAVY }), run("[1–2 sentences: the specific, dated events that should make the market recognize the value, e.g. Q[X] earnings on [date], a product launch, contract renewals.]", { italics: true, color: GRAY })]),
  P([run("Key Risks. ", { bold: true, color: NAVY }), run("[1–2 sentences naming the 2–3 biggest risks to the thesis; detail in Section 7.]", { italics: true, color: GRAY })]),
  chartBox("[Chart: 12-month share price vs. S&P 500, indexed to 100]", 1700, MAIN),
  source("[Data provider] as of [date]"),
];

const page1 = new Table({
  width: { size: CW, type: WidthType.DXA }, columnWidths: [MAIN, 180, SIDE],
  rows: [new TableRow({ children: [
    new TableCell({ width: { size: MAIN, type: WidthType.DXA }, borders: noBorders, margins: { top: 0, bottom: 0, left: 0, right: 0 }, children: mainCol }),
    new TableCell({ width: { size: 180, type: WidthType.DXA }, borders: noBorders, children: [new Paragraph({ children: [] })] }),
    new TableCell({ width: { size: SIDE, type: WidthType.DXA }, borders: noBorders, margins: { top: 0, bottom: 0, left: 0, right: 0 }, children: sidebar }),
  ] })],
});

const banner = new Paragraph({
  shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" }, spacing: { after: 200 },
  tabStops: [{ type: TabStopType.RIGHT, position: CW - 100 }],
  children: [run(" EQUITY RESEARCH  |  INITIATION OF COVERAGE", { bold: true, color: "FFFFFF", size: 20 }), run("\t[Sector]  |  [Month DD, YYYY] ", { color: "FFFFFF", size: 18 })],
});

// ---------- Body sections ----------
const body = [
  pageBreak(),
  H1("1. Investment Thesis"),
  guide("[Expand each thesis from page 1 into its own subsection. Each one states the argument, gives evidence with sources, quantifies the effect on revenue, margins or the multiple, and says what the market is missing. Target: 1.5–2 pages total.]"),
  ...[1, 2, 3].flatMap((n) => [
    H2(`Thesis ${n}: [Headline]`),
    guide("[Paragraph 1: the argument and why it matters. Paragraph 2: evidence (filings, earnings-call commentary, industry data) with specific numbers. Paragraph 3: valuation impact and why consensus underappreciates it.]"),
    ...(n === 1 ? [chartBox("[Chart: key driver metric supporting Thesis 1]", 1500), source("[Source]")] : []),
  ]),
  H2("Catalysts"),
  table(["Catalyst", "Expected timing", "Why it matters"], [["[Event 1]", "[Qx YYYY]", "[Expected effect on the stock]"], ["[Event 2]", "[Qx YYYY]", "[Expected effect on the stock]"], ["[Event 3]", "[Qx YYYY]", "[Expected effect on the stock]"]], [2600, 1800, 5680], { boldFirst: true, leftCols: [2] }),
  gap(),

  H1("2. Business Overview"),
  guide("[What the company sells, to whom, and how it makes money, written for a reader who has never heard of it. Include history, headquarters, scale and management. Target: 1 page.]"),
  H2("Revenue Model and Segments"),
  table(["Segment", "Description", "% of revenue", "Revenue driver"], [["[Segment A]", "[What it sells]", "[XX]%", "[Price × volume, fees, contracts]"], ["[Segment B]", "[What it sells]", "[XX]%", "[Price × volume, fees, contracts]"], ["[Segment C]", "[What it sells]", "[XX]%", "[Price × volume, fees, contracts]"]], [2000, 3480, 1400, 3200], { boldFirst: true, leftCols: [1, 3] }),
  source("Company 10-K for fiscal year [YYYY]"),
  H2("Management"),
  table(["Name", "Title", "Since", "Background"], [["[Name]", "Chief Executive Officer", "[YYYY]", "[Prior roles]"], ["[Name]", "Chief Financial Officer", "[YYYY]", "[Prior roles]"]], [2000, 2400, 1000, 4680], { boldFirst: true, leftCols: [1, 3] }),
  gap(),

  H1("3. Industry Overview and Competitive Positioning"),
  guide("[Industry size, growth rate and structure; the main demand drivers; where the company sits in the value chain; and why its position is defensible. Target: 1–1.5 pages.]"),
  chartBox("[Chart: industry market size and growth, historical and forecast]", 1500),
  source("[Industry source]"),
  H2("Competitive Landscape"),
  table(["Company", "Ticker", "Market share", "Key strength", "Key weakness"], [["[Company]", "[TKR]", "[XX]%", "[Strength]", "[Weakness]"], ["[Competitor 1]", "[TKR]", "[XX]%", "[Strength]", "[Weakness]"], ["[Competitor 2]", "[TKR]", "[XX]%", "[Strength]", "[Weakness]"], ["[Competitor 3]", "[TKR]", "[XX]%", "[Strength]", "[Weakness]"]], [2200, 1000, 1300, 2790, 2790], { boldFirst: true, leftCols: [3, 4], highlight: [0] }),
  H2("Porter's Five Forces"),
  table(["Force", "Intensity", "Assessment"], [["Threat of new entrants", "[Low / Med / High]", "[One sentence]"], ["Supplier power", "[Low / Med / High]", "[One sentence]"], ["Buyer power", "[Low / Med / High]", "[One sentence]"], ["Threat of substitutes", "[Low / Med / High]", "[One sentence]"], ["Competitive rivalry", "[Low / Med / High]", "[One sentence]"]], [2600, 1600, 5880], { boldFirst: true, leftCols: [2] }),
  gap(),

  H1("4. Financial Analysis and Forecasts"),
  guide("[Historical performance over 3–5 years, the drivers behind it, and the forecast with the reasoning for each key line. Note anything unusual in the filings (one-time charges, accounting changes, aggressive revenue recognition). Target: 1.5 pages.]"),
  H2("Summary Income Statement"),
  table(["$mm, FY ending [Mon]", "[2023A]", "[2024A]", "[2025A]", "[2026E]", "[2027E]", "[2028E]"],
    [["Revenue", "", "", "", "", "", ""], ["  Growth %", "", "", "", "", "", ""], ["Gross profit", "", "", "", "", "", ""], ["  Gross margin %", "", "", "", "", "", ""], ["EBITDA", "", "", "", "", "", ""], ["  EBITDA margin %", "", "", "", "", "", ""], ["Net income", "", "", "", "", "", ""], ["Diluted EPS ($)", "", "", "", "", "", ""]].map(r => r.map((t, i) => i ? "[X]" : t)),
    [2580, 1250, 1250, 1250, 1250, 1250, 1250], { shade: [0, 4] }),
  source("Company filings (actuals); author's estimates (forecasts)"),
  H2("Key Ratios"),
  table(["Ratio", "[2023A]", "[2024A]", "[2025A]", "Peer median"], [["Return on invested capital", "[X]%", "[X]%", "[X]%", "[X]%"], ["Free cash flow conversion", "[X]%", "[X]%", "[X]%", "[X]%"], ["Net debt / EBITDA", "[X.X]x", "[X.X]x", "[X.X]x", "[X.X]x"], ["CapEx / revenue", "[X]%", "[X]%", "[X]%", "[X]%"]], [3280, 1700, 1700, 1700, 1700], { boldFirst: true }),
  H2("Forecast Assumptions"),
  guide("[For each major line (revenue growth, margins, CapEx, working capital), one or two sentences explaining the assumption and its source: management guidance, historical average, industry forecast or consensus.]"),

  H1("5. Valuation"),
  guide("[Price target is a weighted blend of three methods. Every figure in this section comes from the accompanying Excel model. Target: 2 pages.]"),
  H2("5.1 Price Target Derivation"),
  guide("[One sentence naming the primary valuation method and why it fits this company, with the cross-check methods (from the model's Inputs tab). FINRA Rule 2241 requires a clear explanation of the valuation method behind any price target.]"),
  table(["Method", "Fair value today", "Weight", "Contribution"], [["DCF – Perpetuity Growth (Gordon Growth)", "$[XX.XX]", "[XX]%", "$[XX.XX]"], ["DCF – Exit Multiple", "$[XX.XX]", "[XX]%", "$[XX.XX]"], ["Comparable Companies", "$[XX.XX]", "[XX]%", "$[XX.XX]"], ["Weighted fair value today", "", "100%", "$[XX.XX]"], ["Plus: 12 months of value growth at cost of equity", "", "", "$[X.XX]"], ["Less: dividends paid over 12 months", "", "", "($[X.XX])"], ["12-Month Price Target", "", "", "$[XX.XX]"]], [4380, 1900, 1900, 1900], { boldFirst: true, shade: [3], highlight: [6] }),
  gap(),
  chartBox("[Chart: valuation football field, showing each method's range vs. current price and price target]", 1900),
  source("Author's valuation model"),
  H2("5.2 Discounted Cash Flow Analysis"),
  guide("[Explain the 5-year unlevered free cash flow forecast and the two terminal value methods. Perpetuity growth: TV = FCF(final year) × (1 + g) ÷ (WACC – g). Exit multiple: TV = EBITDA(final year) × peer EV/EBITDA multiple. Cross-check: the implied exit multiple of the Gordon Growth method and the implied growth rate of the exit-multiple method should both be reasonable.]"),
  caption("WACC Build"),
  table(["Input", "Value", "Source"], [["Risk-free rate (10-yr Treasury)", "[X.XX]%", "FRED, [date]"], ["Equity risk premium", "[X.X]%", "[Damodaran / source]"], ["Beta (levered)", "[X.XX]", "[Data provider]"], ["Cost of equity (CAPM)", "[X.X]%", "Calculated"], ["Pre-tax cost of debt", "[X.X]%", "Interest expense ÷ avg. debt"], ["Tax rate", "[XX]%", "Company filings"], ["Debt / total capital", "[XX]%", "Market values"], ["WACC", "[X.X]%", "Calculated"]], [3980, 1600, 4500], { boldFirst: true, leftCols: [2], highlight: [7] }),
  caption("DCF Output"),
  table(["$mm", "Perpetuity growth", "Exit multiple"], [["PV of forecast free cash flows", "[X]", "[X]"], ["PV of terminal value", "[X]", "[X]"], ["Enterprise value", "[X]", "[X]"], ["Less: net debt", "[X]", "[X]"], ["Equity value", "[X]", "[X]"], ["Diluted shares (mm)", "[X]", "[X]"], ["Implied price per share", "$[XX.XX]", "$[XX.XX]"], ["Terminal value as % of EV", "[XX]%", "[XX]%"], ["Implied exit multiple / implied growth", "[X.X]x", "[X.X]%"]], [4380, 2850, 2850], { boldFirst: true, highlight: [6] }),
  caption("Sensitivity: Implied Price (Perpetuity Growth Method)"),
  table(["WACC \\ g", "[1.5]%", "[2.0]%", "[2.5]%", "[3.0]%", "[3.5]%"], ["[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%"].map(w => [w, "$[XX]", "$[XX]", "$[XX]", "$[XX]", "$[XX]"]), [1830, 1650, 1650, 1650, 1650, 1650], { boldFirst: true }),
  caption("Sensitivity: Implied Price (Exit Multiple Method)"),
  table(["WACC \\ Multiple", "[8.0]x", "[9.0]x", "[10.0]x", "[11.0]x", "[12.0]x"], ["[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%"].map(w => [w, "$[XX]", "$[XX]", "$[XX]", "$[XX]", "$[XX]"]), [1830, 1650, 1650, 1650, 1650, 1650], { boldFirst: true }),
  source("Author's valuation model"),
  H2("5.3 Comparable Company Analysis"),
  guide("[List the peer set and explain in one sentence why each company is comparable (business model, end markets, size, growth). Apply peer median multiples to the company's NTM estimates.]"),
  table(["Company", "Ticker", "Mkt cap ($bn)", "EV/Rev. NTM", "EV/EBITDA NTM", "P/E NTM", "Rev. growth", "EBITDA margin"],
    [...[1, 2, 3, 4, 5, 6].map(n => [`[Peer ${n}]`, "[TKR]", "[X.X]", "[X.X]x", "[X.X]x", "[X.X]x", "[X]%", "[X]%"]), ["Mean", "", "", "[X.X]x", "[X.X]x", "[X.X]x", "[X]%", "[X]%"], ["Median", "", "", "[X.X]x", "[X.X]x", "[X.X]x", "[X]%", "[X]%"], ["[Company]", "[TKR]", "[X.X]", "[X.X]x", "[X.X]x", "[X.X]x", "[X]%", "[X]%"]],
    [2080, 900, 1200, 1200, 1300, 1100, 1100, 1200], { boldFirst: true, shade: [6, 7], highlight: [8] }),
  source("[Data provider] as of [date]"),

  H1("6. Scenario Analysis"),
  guide("[Bear, base and bull cases from the Excel scenario switch. Each case changes the same key drivers so the reader can see what moves the price.]"),
  table(["", "Bear", "Base", "Bull"], [["Revenue CAGR (5-yr)", "[X.X]%", "[X.X]%", "[X.X]%"], ["Terminal EBITDA margin", "[XX.X]%", "[XX.X]%", "[XX.X]%"], ["Exit multiple", "[X.0]x", "[X.0]x", "[X.0]x"], ["Implied price", "$[XX.XX]", "$[XX.XX]", "$[XX.XX]"], ["Upside / (downside)", "([X.X])%", "[X.X]%", "[X.X]%"], ["What has to happen", "[Narrative]", "[Narrative]", "[Narrative]"]], [2880, 2400, 2400, 2400], { boldFirst: true, shade: [3, 4] }),
  gap(),

  H1("7. Investment Risks"),
  guide("[The 4–6 risks most likely to break the thesis, drawn from the 10-K risk factors (Item 1A) and the analysis. For each, name the valuation input it would hit and how much.]"),
  table(["Risk", "Description", "Likelihood", "Impact", "Mitigant"], [1, 2, 3, 4].map(n => [`[Risk ${n}]`, "[What could go wrong and what it would do to revenue, margins or the multiple]", "[Med]", "[High]", "[Why it is limited or priced in]"]), [1500, 3500, 1000, 900, 3180], { boldFirst: true, leftCols: [1, 4] }),
  gap(),

  H1("8. ESG Considerations"),
  guide("[One short paragraph each on environmental exposure, social factors (labor, customers, communities) and governance (board independence, insider ownership, executive pay alignment). Note any ESG issue that could affect the valuation. Target: half a page.]"),

  pageBreak(),
  H1("Appendix A: Financial Statements"),
  guide("[Condensed income statement, balance sheet and cash flow statement for the last 3 fiscal years and 3 forecast years, exported from the Excel model.]"),
  caption("Condensed Balance Sheet"),
  table(["$mm", "[2023A]", "[2024A]", "[2025A]", "[2026E]", "[2027E]", "[2028E]"], ["Cash and equivalents", "Total current assets", "PP&E, net", "Total assets", "Total debt", "Total liabilities", "Shareholders' equity"].map(k => [k, "[X]", "[X]", "[X]", "[X]", "[X]", "[X]"]), [2580, 1250, 1250, 1250, 1250, 1250, 1250], { shade: [3, 6] }),
  caption("Condensed Cash Flow Statement"),
  table(["$mm", "[2023A]", "[2024A]", "[2025A]", "[2026E]", "[2027E]", "[2028E]"], ["Cash from operations", "Capital expenditures", "Free cash flow", "Dividends and buybacks", "Net change in debt"].map(k => [k, "[X]", "[X]", "[X]", "[X]", "[X]", "[X]"]), [2580, 1250, 1250, 1250, 1250, 1250, 1250], { shade: [2] }),
  source("Company filings; author's estimates"),

  H1("Appendix B: Sources"),
  guide("[Numbered list of every source used, with links. The full list with an explanation of how each source fed into the model is in the separate Sources and Methodology document.]"),
  ...["[Company] Form 10-K for fiscal year [YYYY], SEC EDGAR, [link]", "[Company] Form 10-Q for Q[X] [YYYY], SEC EDGAR, [link]", "[Company] Q[X] [YYYY] earnings call transcript, [link]", "[Company] investor presentation, [Month YYYY], [link]", "Market data and peer multiples: Financial Modeling Prep, as of [date]", "10-year U.S. Treasury yield: FRED, Federal Reserve Bank of St. Louis, [date]", "[Industry source], [link]"]
    .map(t => new Paragraph({ numbering: { reference: "num", level: 0 }, spacing: { after: 60 }, children: [run(t)] })),

  H1("Ratings Definitions and Disclosures"),
  P([run("Ratings. ", { bold: true, color: NAVY }), run("Buy: expected total return of more than 15% over the next 12 months. Hold: expected total return between –10% and 15%. Sell: expected total return below –10%. The price target is the analyst's estimate of fair value in 12 months.")]),
  P([run("Disclosures. ", { bold: true, color: NAVY }), run("This report was prepared by Kacper Szyller [purpose, e.g. for personal research]. It is not investment advice and is not an offer or solicitation to buy or sell any security. Research, financial analysis and draft text were produced with the assistance of generative AI (Anthropic's Claude) using public data from SEC EDGAR, Financial Modeling Prep and the other cited sources. AI-generated content can contain errors; figures should be verified against the original filings. The author [does / does not] hold a position in [TICKER]. Data as of [date].")]),
];

// ---------- Document ----------
const doc = new Document({
  creator: "Kacper Szyller", title: "Equity Research Report Template",
  styles: {
    default: { document: { run: { font: BODY, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: HEAD, size: 28, bold: true, color: NAVY }, paragraph: { spacing: { before: 320, after: 140 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: HEAD, size: 23, bold: true, color: BLUE }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 300, hanging: 220 } } } }] },
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 360 } } } }] },
  ] },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, bottom: 1080, left: 1080, right: 1080 } } },
    headers: { default: new Header({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: CW }], children: [run("[Company Name] ([TICKER])", { size: 16, color: GRAY }), run("\tKacper Szyller  |  AI-Assisted Equity Research", { size: 16, color: GRAY })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: CW }], children: [run("For informational purposes only. Not investment advice. See disclosures at the end of this report.", { size: 15, italics: true, color: GRAY }), new TextRun({ children: ["\tPage ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES], size: 16, color: GRAY, font: BODY })] })] }) },
    children: [banner, page1, ...body],
  }],
});

Packer.toBuffer(doc).then((b) => { fs.writeFileSync("Equity_Research_Report_Template.docx", b); console.log("ok"); });
