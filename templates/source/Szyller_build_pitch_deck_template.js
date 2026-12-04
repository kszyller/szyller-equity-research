// Stock pitch deck template, styled after the WBI club deck (logos removed).
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/dbd765ca-7a80-411e-b0db-1e3b903f552e_6e6d27ef-5e71-4649-a798-d10acf909e1a/pptx/scripts/apply_theme.js");

// STYLE=firm (default): Szyller Research Group forest green and gold; STYLE=wbi: the original WBI navy and blue
const STYLE = (process.env.STYLE || "firm").toLowerCase();
const HEX = STYLE === "wbi" ? {
  ink: "1A1A1A", white: "FFFFFF", navy: "1B2A47", tint: "E8EEF7",
  blue: "2E6DB4", gray: "A6A6A6", lightBlue: "7FA7D9", slate: "5B6B82", line: "D9D9D9",
} : {
  ink: "1B2620", white: "FFFFFF", navy: "0F2F23", tint: "F3EEE2",
  blue: "8C6E33", gray: "A6ADA8", lightBlue: "5F7D69", slate: "5E6B63", line: "D9D4C7",  // darker gold and sage keep white text readable (≥4.4:1)
};
const THEME = {
  name: "Equity Pitch",
  headFontFace: "Garamond",
  bodyFontFace: "Garamond",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.navy, lt2: HEX.tint,
    accent1: HEX.blue, accent2: HEX.navy, accent3: HEX.gray, accent4: HEX.lightBlue,
    accent5: HEX.slate, accent6: HEX.line, hlink: HEX.blue, folHlink: HEX.slate,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "Kacper Szyller";
pres.title = "Equity Research Pitch Template";
const C = pres.SchemeColor;

const W = 13.333, M = 0.5, CW = W - 2 * M;
const FOOT = "Kacper Szyller  |  Equity Research";

// ---------- Layouts ----------
function common(bannerSubtitle) {
  const objs = [];
  // WBI style: black Garamond title over a thin full-width rule, ticker mark top right, italic subtitle (blue banner on summary slides)
  objs.push({ line: { x: M, y: 0.86, w: CW, h: 0, line: { color: "000000", width: 1.25 } } });
  if (bannerSubtitle) objs.push({ rect: { x: M, y: 0.98, w: CW, h: 0.62, fill: { color: C.accent1 } } });
  objs.push(
    { placeholder: { options: { name: "title", type: "title", x: M, y: 0.25, w: 10.2, h: 0.58, fontSize: 26, bold: true, color: "000000", align: "left", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "ticker", type: "body", x: 10.83, y: 0.25, w: 2.0, h: 0.58, fontSize: 14, bold: true, color: C.text2, align: "right", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: bannerSubtitle ? M + 0.12 : M, y: bannerSubtitle ? 0.98 : 0.92, w: bannerSubtitle ? CW - 0.24 : CW, h: bannerSubtitle ? 0.62 : 0.5, fontSize: 13, italic: true, color: bannerSubtitle ? C.background1 : "000000", valign: "middle", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "sources", type: "body", x: M, y: 6.74, w: 9.5, h: 0.22, fontSize: 9, italic: true, color: C.accent5, valign: "middle", margin: 0 }, text: "" } },
    // footer: name left; rule - KS monogram - rule and page number right (like the club deck's emblem footer)
    { text: { text: FOOT, options: { x: M, y: 7.0, w: 6, h: 0.3, fontSize: 10, color: C.accent5, fontFace: "Garamond", margin: 0, valign: "middle" } } },
    { line: { x: 10.55, y: 7.15, w: 0.45, h: 0, line: { color: C.text2, width: 1 } } },
    { text: { text: "KS", options: { x: 11.02, y: 6.98, w: 0.62, h: 0.34, fontSize: 15, bold: true, color: C.text2, fontFace: "Garamond", align: "center", valign: "middle", margin: 0 } } },
    { line: { x: 11.66, y: 7.15, w: 0.45, h: 0, line: { color: C.text2, width: 1 } } },
  );
  return objs;
}
pres.defineSlideMaster({ title: "Content", background: { color: "FFFFFF" }, objects: common(false), slideNumber: { x: 12.33, y: 7.0, w: 0.5, h: 0.3, fontSize: 11, bold: true, fontFace: "Arial", color: HEX.navy, align: "right", valign: "middle" } });
pres.defineSlideMaster({ title: "Content Banner", background: { color: "FFFFFF" }, objects: common(true), slideNumber: { x: 12.33, y: 7.0, w: 0.5, h: 0.3, fontSize: 11, bold: true, fontFace: "Arial", color: HEX.navy, align: "right", valign: "middle" } });
pres.defineSlideMaster({
  title: "Cover", background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 1.5, y: 3.05, w: 10.33, h: 0.9, fontSize: 34, color: C.text2, align: "center", valign: "middle" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 1.5, y: 4.05, w: 10.33, h: 2.4, fontSize: 14, color: C.text1, align: "center", valign: "top" }, text: "" } },
  ],
});

// ---------- Helpers ----------
const tb = (slide, text, o) => slide.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 11, color: C.text1, valign: "top" }, o));
const label = (slide, text, x, y, w) => tb(slide, text, { x, y, w, h: 0.3, fontSize: 12, bold: true, color: C.text2, valign: "middle", objectName: "Label: " + text });
function bullets(slide, items, o) {
  slide.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 6 } })),
    Object.assign({ isTextBox: true, fontSize: 11, color: C.text1, valign: "top", margin: [0, 0, 0, 0] }, o));
}
function fillHeader(slide, title, subtitle, ticker, sources) {
  slide.addText(title, { placeholder: "title" });
  slide.addText(ticker || "[EXCHANGE: TICKER]", { placeholder: "ticker" });
  if (subtitle) slide.addText(subtitle, { placeholder: "subtitle" });
  if (sources !== false) slide.addText("Sources: " + (sources || "[Source 1], [Source 2]"), { placeholder: "sources" });
}
function statBox(slide, big, small, x, y, w, h, key) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Stat box" });
  tb(slide, big, { x: x + 0.15, y: y + 0.1, w: w - 0.3, h: h * 0.5, fontSize: 22, bold: true, color: C.text2, fontFace: "Garamond", valign: "middle", objectName: "Stat value: " + (key || "ai") });
  tb(slide, small, { x: x + 0.15, y: y + h * 0.55, w: w - 0.3, h: h * 0.4, fontSize: 10, color: C.accent5, objectName: "Stat label: " + (key || "ai") });
}
function numCircle(slide, n, x, y, d, active = true) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: active ? C.accent1 : C.background2 }, line: { type: "none" }, objectName: "Number " + n });
  tb(slide, String(n), { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: 14, bold: true, color: active ? C.background1 : C.accent5 });
}
function recBox(slide, x, y, w, h) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.background1 }, line: { color: C.text2, width: 1 }, objectName: "Recommendation box" });
  slide.addText([
    { text: "Recommendation: ", options: { bold: true } }, { text: "[Buy]", options: { bold: true, color: C.accent1, breakLine: true } },
    { text: "Current Price: $[XX.XX]", options: { breakLine: true } },
    { text: "Price Target: $[XX.XX]", options: { breakLine: true } },
    { text: "Expected Total Return: [XX.X]%" },
  ], { isTextBox: true, x, y, w, h, align: "center", valign: "middle", fontSize: 13, color: C.text1, margin: 0.1, objectName: "Recommendation text" });
}
const chartText = { catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", titleFontFace: "+mn-lt", legendFontFace: "+mn-lt",
  catAxisLabelFontSize: 10, valAxisLabelFontSize: 10, dataLabelFontSize: 10, legendFontSize: 10,
  catAxisLabelColor: HEX.slate, valAxisLabelColor: HEX.slate, dataLabelColor: HEX.ink,
  valGridLine: { color: HEX.line, size: 0.5 }, catGridLine: { style: "none" } };
function scenarioChart(slide, x, y, w, h) {
  slide.addChart(pres.charts.BAR, [{ name: "Upside / (Downside)", labels: ["Bear", "Base", "Bull"], values: [-0.113, 0.294, 0.498] }],
    Object.assign({}, chartText, { x, y, w, h, barDir: "col", chartColors: [HEX.line, HEX.blue, HEX.navy], showValue: true, dataLabelPosition: "outEnd",
      dataLabelFormatCode: "0.0%;(0.0%)", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, barGapWidthPct: 60, objectName: "Scenario upside chart" }));
}
const THESES = ["[Thesis 1: one-sentence argument for why the market is mispricing the stock, e.g. a structural growth driver]",
  "[Thesis 2: one-sentence argument about the company's competitive advantage or moat]",
  "[Thesis 3: one-sentence argument about valuation, margins or a re-rating catalyst]"];
function execBody(slide, highlight) {
  THESES.forEach((t, i) => {
    const y = 1.8 + i * 0.82, active = !highlight || highlight === i + 1;
    if (highlight === i + 1) slide.addShape(pres.shapes.RECTANGLE, { x: 0.75, y: y - 0.08, w: 11.85, h: 0.72, fill: { color: C.background1 }, line: { color: C.text2, width: 1.25, dashType: "dash" }, objectName: "Highlight thesis " + (i + 1) });
    numCircle(slide, i + 1, 1.0, y + 0.05, 0.46, active);
    tb(slide, t, { x: 1.75, y, w: 10.6, h: 0.56, valign: "middle", fontSize: 12, color: active ? C.text1 : C.accent3 });
  });
  scenarioChart(slide, 2.4, 4.3, 5.8, 2.3);
  recBox(slide, 9.0, 4.75, 3.3, 1.45);
}

// ---------- Slides ----------
// 1. Cover
pres.addSection({ title: "Opening" });
let s = pres.addSlide({ masterName: "Cover", sectionTitle: "Opening" });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.92, y: 1.3, w: 1.5, h: 1.5, rectRadius: 0.15, fill: { color: C.text2 }, line: { type: "none" }, objectName: "Ticker mark" });
tb(s, "[TICKER]", { x: 5.92, y: 1.3, w: 1.5, h: 1.5, align: "center", valign: "middle", fontSize: 16, bold: true, color: C.background1, fontFace: "Garamond", objectName: "Ticker mark text" });
s.addText("[Company Name] ([EXCHANGE]: [TICKER])", { placeholder: "title" });
s.addText([
  { text: "Equity Research Pitch  |  Recommendation: [Buy / Hold / Sell]", options: { bold: true, breakLine: true } },
  { text: " ", options: { breakLine: true } },
  { text: "Prepared by Kacper Szyller", options: { breakLine: true } },
  { text: "B.S. Mechanical Engineering (2027)  |  B.A. Economics (2028)", options: { breakLine: true } },
  { text: "University of Notre Dame", options: { breakLine: true } },
  { text: "[Month DD, YYYY]", options: { breakLine: true } },
  { text: " ", options: { breakLine: true } },
  { text: "Research and analysis generated with AI assistance (Claude) and reviewed by the author", options: { italic: true, fontSize: 11, color: C.accent5 } },
], { placeholder: "body" });
s.addNotes("COVER. App fills: company name, exchange, ticker, recommendation, date. Static: author line, majors, AI-assistance note.");

// 2. Executive summary
s = pres.addSlide({ masterName: "Content Banner", sectionTitle: "Opening" });
fillHeader(s, "Executive Summary", "We recommend a '[Buy]' of [Company] due to [thesis 1 in a few words], [thesis 2 in a few words], and [thesis 3 in a few words]", null, "Company filings, [Data provider]");
execBody(s, 0);
s.addNotes("EXEC SUMMARY. Three thesis sentences from the AI research step. Bear/base/bull upside and price target come from the Excel model's scenario sheet.");

// 3. What does the company do
pres.addSection({ title: "Business & Industry" });
s = pres.addSlide({ masterName: "Content", sectionTitle: "Business & Industry" });
fillHeader(s, "What Does [Company] Do?", "[One sentence: what the company sells, to whom, and why customers need it]", null, "Company 10-K, investor presentation");
label(s, "How [Company] Makes Money", M, 1.6, 8);
const steps = ["[Step 1: input or customer need]", "[Step 2: what the company provides]", "[Step 3: how it is delivered]", "[Step 4: how revenue is earned]"];
steps.forEach((t, i) => {
  const x = M + i * 3.12;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 2.0, w: 2.8, h: 1.05, fill: { color: i === 3 ? C.text2 : C.background2 }, line: { type: "none" }, objectName: "Process step " + (i + 1) });
  tb(s, t, { x: x + 0.15, y: 2.0, w: 2.5, h: 1.05, align: "center", valign: "middle", fontSize: 11, color: i === 3 ? C.background1 : C.text1 });
  if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.85, y: 2.4, w: 0.22, h: 0.25, fill: { color: C.accent3 }, line: { type: "none" }, objectName: "Arrow" });
});
label(s, "Business Model", M, 3.35, 7);
bullets(s, ["[Key fact about the product or service and its importance to customers]", "[Contract structure, pricing model or recurring revenue share]", "[Customer base: who buys, concentration, quality of customers]", "[What makes the business hard to replicate]"], { x: M, y: 3.75, w: 7.2, h: 2.8, fontSize: 12 });
[["[XX]%", "[of revenue from recurring / contracted sources]"], ["[XX] yrs", "[average contract length or customer tenure]"], ["$[X.X]bn", "[revenue, last fiscal year]"]].forEach((d, i) => statBox(s, d[0], d[1], 8.2, 3.4 + i * 1.1, 4.63, 0.98));
s.addNotes("BUSINESS EXPLAINER. Plain-language explanation for a non-expert. Process flow is 4 steps; app writes each step in under 12 words.");

// 4. Industry backdrop
s = pres.addSlide({ masterName: "Content", sectionTitle: "Business & Industry" });
fillHeader(s, "Industry Backdrop", "[One sentence on the industry's size, growth and the structural shift that benefits the company]", null, "[Industry source], company filings");
label(s, "Industry Value Chain", M, 1.6, 6);
["[Upstream]", "[Midstream]", "[Company's position]", "[Downstream]"].forEach((t, i) => {
  s.addShape(pres.shapes.CHEVRON, { x: M + i * 1.5, y: 1.98, w: 1.6, h: 0.7, fill: { color: i === 2 ? C.text2 : C.accent4 }, line: { type: "none" }, objectName: "Value chain " + (i + 1) });
  tb(s, t, { x: M + i * 1.5 + 0.3, y: 1.98, w: 1.05, h: 0.7, align: "center", valign: "middle", fontSize: 10, bold: true, color: C.background1 });
});
label(s, "Industry Market Size ($bn, illustrative)", M, 2.95, 6);
s.addChart(pres.charts.BAR, [{ name: "Market size", labels: ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E", "2028E"], values: [42, 46, 51, 55, 60, 66, 72, 79] }],
  Object.assign({}, chartText, { x: M, y: 3.3, w: 6.0, h: 3.3, barDir: "col", chartColors: [HEX.blue], showValue: true, dataLabelPosition: "outEnd", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, objectName: "Market size chart" }));
label(s, "How the Industry Got Here", 6.83, 1.6, 6);
[["[Year]", "[Origin of the industry or key early development]"], ["[Year]", "[Turning point: technology, regulation or demand shift]"], ["[Year]", "[Recent challenge or consolidation]"], ["Now", "[Current trend that favors the company]"]].forEach((r, i) => {
  const y = 2.0 + i * 1.15;
  s.addShape(pres.shapes.RECTANGLE, { x: 6.83, y, w: 1.1, h: 0.95, fill: { color: C.text2 }, line: { type: "none" }, objectName: "Timeline year" });
  tb(s, r[0], { x: 6.83, y, w: 1.1, h: 0.95, align: "center", valign: "middle", bold: true, fontSize: 12, color: C.background1 });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.03, y, w: 4.8, h: 0.95, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Timeline text box" });
  tb(s, r[1], { x: 8.18, y, w: 4.5, h: 0.95, valign: "middle", fontSize: 11 });
});
s.addNotes("INDUSTRY. Market size series from an industry source the AI cites. Timeline: 4 rows.");

// 5. Company snapshot
s = pres.addSlide({ masterName: "Content", sectionTitle: "Business & Industry" });
fillHeader(s, "Company Snapshot", "[One sentence: scale, market position and the quality of its revenue]", null, "Company 10-K, [Data provider]");
label(s, "Overview", M, 1.6, 6);
bullets(s, ["[Market position: largest / leading provider of X in Y]", "[Scale: number of locations, customers, employees or capacity]", "[Headquarters, year founded, IPO date]", "[Recent strategic development: acquisition, expansion, new product]"], { x: M, y: 1.95, w: 6.0, h: 2.0, fontSize: 11 });
[["$[X.X]bn", "[Market cap]", "mcap"], ["$[X.X]bn", "[LTM revenue]", "ltm_rev"], ["[XX]%", "[LTM EBITDA margin]", "ltm_margin"]].forEach((d, i) => statBox(s, d[0], d[1], M + i * 2.05, 4.05, 1.9, 1.0, d[2]));
label(s, "Leadership", M, 5.25, 6);
s.addTable([
  [{ text: "[CEO name]", options: { bold: true } }, "Chief Executive Officer, since [year]; [prior role]"],
  [{ text: "[CFO name]", options: { bold: true } }, "Chief Financial Officer, since [year]; [prior role]"],
], { x: M, y: 5.6, w: 6.0, colW: [1.6, 4.4], rowH: 0.4, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "Leadership table" });
label(s, "Revenue & EBITDA ($mm, illustrative)", 6.83, 1.6, 6);
s.addChart(pres.charts.BAR, [{ name: "Revenue", labels: ["FY21", "FY22", "FY23", "FY24", "FY25"], values: [820, 960, 1110, 1280, 1460] }, { name: "EBITDA", labels: ["FY21", "FY22", "FY23", "FY24", "FY25"], values: [240, 290, 350, 410, 480] }],
  Object.assign({}, chartText, { x: 6.83, y: 1.95, w: 6.0, h: 2.35, barDir: "col", chartColors: [HEX.navy, HEX.lightBlue], showValue: true, dataLabelPosition: "outEnd", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: true, legendPos: "t", objectName: "Revenue EBITDA chart" }));
label(s, "Segment Breakdown", 6.83, 4.45, 6);
const hdr = (t) => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.navy } } });
s.addTable([
  [hdr("Segment"), hdr("Description"), hdr("% of Rev."), hdr("Revenue driver")],
  ["[Segment A]", "[What it sells]", "[XX]%", "[Fee, volume, price]"],
  ["[Segment B]", "[What it sells]", "[XX]%", "[Fee, volume, price]"],
  ["[Segment C]", "[What it sells]", "[XX]%", "[Fee, volume, price]"],
], { x: 6.83, y: 4.8, w: 6.0, colW: [1.3, 2.0, 0.9, 1.8], rowH: 0.42, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "Segment table" });
s.addNotes("SNAPSHOT. Financials from SEC EDGAR (10-K XBRL). Segment split from the 10-K segment note. Up to 4 segments.");

// 6. Stock chart
s = pres.addSlide({ masterName: "Content", sectionTitle: "Business & Industry" });
fillHeader(s, "Stock Performance", "[One sentence: how the stock has performed vs. the market and what drove it]", null, "[Data provider] market data as of [date]");
label(s, "Indexed Share Price, Last 12 Months (start = 100, illustrative)", M, 1.6, 9);
const months = ["Dec", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov"];
s.addChart(pres.charts.LINE, [
  { name: "[TICKER]", labels: months, values: [100, 104, 98, 92, 95, 103, 110, 108, 115, 112, 106, 118] },
  { name: "S&P 500", labels: months, values: [100, 102, 101, 97, 99, 103, 106, 107, 109, 111, 113, 114] },
], Object.assign({}, chartText, { x: M, y: 1.95, w: 8.9, h: 4.65, chartColors: [HEX.navy, HEX.gray], lineSize: 2, lineDataSymbol: "none", showLegend: true, legendPos: "t", valAxisMinVal: 80, objectName: "Stock price chart" }));
label(s, "Market Data", 9.75, 1.6, 3);
s.addTable([
  ["Share price", "$[XX.XX]"], ["52-week range", "$[XX] – $[XX]"], ["Market cap", "$[X.X]bn"], ["Enterprise value", "$[X.X]bn"],
  ["Shares outstanding", "[XXX]mm"], ["Avg. daily volume", "[X.X]mm"], ["Beta", "[X.XX]"], ["Dividend yield", "[X.X]%"],
].map(r => [r[0], { text: r[1], options: { align: "right", bold: true } }]), { x: 9.75, y: 1.95, w: 3.08, colW: [1.7, 1.38], rowH: 0.3, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "Market data table" });
label(s, "Key Events", 9.75, 4.5, 3);
bullets(s, ["[Date]: [earnings beat / miss, guidance change]", "[Date]: [acquisition, product launch]", "[Date]: [macro or sector event]"], { x: 9.75, y: 4.85, w: 3.08, h: 1.75, fontSize: 10 });
s.addNotes("STOCK CHART. 12 months of daily closes from FMP, indexed to 100, vs S&P 500 (SPY). Key events from news/earnings dates.");

// 7–15. Theses (recap + two content slides each)
const theses = [
  { n: 1, head: "[Thesis 1 Headline]" }, { n: 2, head: "[Thesis 2 Headline]" }, { n: 3, head: "[Thesis 3 Headline]" },
];
theses.forEach(({ n, head }) => {
  const sec = "Thesis " + n;
  pres.addSection({ title: sec });
  // recap
  let r = pres.addSlide({ masterName: "Content Banner", sectionTitle: sec });
  fillHeader(r, "Executive Summary", "We recommend a '[Buy]' of [Company] due to [thesis 1 in a few words], [thesis 2 in a few words], and [thesis 3 in a few words]", null, "Company filings, [Data provider]");
  execBody(r, n);
  r.addNotes("THESIS " + n + " DIVIDER. Same as the executive summary with thesis " + n + " outlined.");

  // content A: chart + evidence cards
  let a = pres.addSlide({ masterName: "Content", sectionTitle: sec });
  fillHeader(a, "Thesis " + n + ": " + head, "[One sentence stating the argument and the evidence that supports it]", null, "[Source 1], [Source 2]");
  label(a, "[Key Driver Metric] (illustrative)", M, 1.6, 6.2);
  a.addChart(pres.charts.BAR, [{ name: "[Metric]", labels: ["2021", "2022", "2023", "2024", "2025", "2026E", "2027E"], values: [3.1, 3.4, 3.8, 4.1, 4.6, 5.0, 5.5] }],
    Object.assign({}, chartText, { x: M, y: 1.95, w: 6.2, h: 4.65, barDir: "col", chartColors: [HEX.blue], showValue: true, dataLabelPosition: "outEnd", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, objectName: "Thesis driver chart" }));
  label(a, "Supporting Evidence", 7.05, 1.6, 5.8);
  ["[Evidence point 1]", "[Evidence point 2]", "[Evidence point 3]"].forEach((h, i) => {
    const y = 1.95 + i * 1.58;
    a.addShape(pres.shapes.RECTANGLE, { x: 7.05, y, w: 5.78, h: 1.43, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Evidence card " + (i + 1) });
    numCircle(a, i + 1, 7.25, y + 0.2, 0.4);
    tb(a, h, { x: 7.85, y: y + 0.15, w: 4.8, h: 0.45, bold: true, fontSize: 12, color: C.text2, valign: "middle" });
    tb(a, "[Two sentences with a specific number and its source, e.g. management commentary from the latest earnings call]", { x: 7.85, y: y + 0.6, w: 4.8, h: 0.75, fontSize: 11 });
  });
  a.addNotes("THESIS " + n + " (A). One driver chart with real data plus three evidence cards, each citing a source.");

  // content B: stat callouts + comparison table + chart
  let b = pres.addSlide({ masterName: "Content", sectionTitle: sec });
  fillHeader(b, "Thesis " + n + ": " + head + " (cont.)", "[One sentence on how this advantage shows up in the numbers vs. peers]", null, "[Source 1], [Source 2]");
  [["[XX]%", "[Company metric vs. peer average]"], ["[X.X]x", "[Second supporting metric]"], ["$[XXX]mm", "[Third supporting metric]"]].forEach((d, i) => statBox(b, d[0], d[1], M + i * 4.17, 1.65, 3.99, 1.05));
  label(b, "[Company] vs. Peers", M, 2.95, 6);
  b.addTable([
    [hdr("Metric"), hdr("[Company]"), hdr("Peer Avg."), hdr("Edge")],
    ["[Metric 1]", "[XX]", "[XX]", "[+X]"], ["[Metric 2]", "[XX]", "[XX]", "[+X]"], ["[Metric 3]", "[XX]", "[XX]", "[+X]"], ["[Metric 4]", "[XX]", "[XX]", "[+X]"],
  ], { x: M, y: 3.3, w: 6.0, colW: [2.1, 1.3, 1.3, 1.3], rowH: 0.6, fontSize: 11, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "Peer comparison table" });
  label(b, "[Metric] by Company (illustrative)", 6.83, 2.95, 6);
  b.addChart(pres.charts.BAR, [{ name: "[Metric]", labels: ["[Company]", "[Peer A]", "[Peer B]", "[Peer C]", "[Peer D]"], values: [28, 22, 19, 17, 14] }],
    Object.assign({}, chartText, { x: 6.83, y: 3.3, w: 6.0, h: 3.3, barDir: "bar", chartColors: [HEX.navy, HEX.gray, HEX.gray, HEX.gray, HEX.gray], showValue: true, dataLabelPosition: "outEnd", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisOrientation: "maxMin", objectName: "Peer bar chart" }));
  b.addNotes("THESIS " + n + " (B). Peer comparison pulled from the comps data so numbers match the Excel model.");
});

// 16. Valuation summary (football field)
pres.addSection({ title: "Valuation" });
s = pres.addSlide({ masterName: "Content", sectionTitle: "Valuation" });
fillHeader(s, "Valuation Summary", "[One sentence: blended implied price of $XX.XX vs. current price of $XX.XX]", null, "Author's valuation model; [Data provider] as of [date]");
const lo = 10, hi = 50, bx = 4.4, bw = 8.0, px = v => bx + (v - lo) / (hi - lo) * bw;
const rows = [
  ["Comparable Companies", "EV / EBITDA: [X.0x – X.0x] NTM", 21, 33],
  ["Comparable Companies", "P / E: [X.0x – X.0x] NTM", 19, 31],
  ["Comparable Companies", "EV / Revenue: [X.0x – X.0x] NTM", 22, 34],
  ["DCF – Perpetuity Growth (Gordon Growth)", "WACC [X.X–X.X]%, g [X.X–X.X]%", 24, 38],
  ["DCF – Exit Multiple", "WACC [X.X–X.X]%, exit [X.0x–X.0x] EBITDA", 23, 36],
  ["52-Week Trading Range", "Low – high closing price", 17, 29],
  ["Analyst Price Targets", "Low – high, [source]", 22, 40],
];
rows.forEach((r, i) => {
  const y = 1.75 + i * 0.64;
  tb(s, r[0], { x: M, y, w: 3.8, h: 0.3, bold: true, fontSize: 11, color: C.text2, valign: "middle", objectName: "FF item" });
  tb(s, r[1], { x: M, y: y + 0.28, w: 3.8, h: 0.25, fontSize: 9, italic: true, color: C.accent5, valign: "middle", objectName: "FF item" });
  const isDcf = r[0].startsWith("DCF");
  s.addShape(pres.shapes.RECTANGLE, { x: px(r[2]), y: y + 0.08, w: px(r[3]) - px(r[2]), h: 0.4, fill: { color: isDcf ? C.text2 : C.accent1 }, line: { type: "none" }, objectName: "FF item" });
  tb(s, "$" + r[2].toFixed(2), { x: px(r[2]) - 0.85, y: y + 0.08, w: 0.78, h: 0.4, align: "right", valign: "middle", fontSize: 10, objectName: "FF item" });
  tb(s, "$" + r[3].toFixed(2), { x: px(r[3]) + 0.07, y: y + 0.08, w: 0.78, h: 0.4, valign: "middle", fontSize: 10, objectName: "FF item" });
});
[["Current Price: $[XX.XX]", 26, C.accent3], ["Implied Price: $[XX.XX]", 31, C.text2]].forEach(([t, v, col], i) => {
  s.addShape(pres.shapes.LINE, { x: px(v), y: 1.65, w: 0, h: 4.6, line: { color: col, width: 1.25, dashType: "dash" }, objectName: "FF item" });
  tb(s, t, { x: i === 0 ? px(v) - 2.28 : px(v) + 0.08, y: 6.28, w: 2.2, h: 0.32, align: i === 0 ? "right" : "left", valign: "middle", fontSize: 10, bold: true, color: col, objectName: "FF item" });
});
s.addNotes("FOOTBALL FIELD. Each bar = low/high from the Excel model (sensitivity tables for DCF; 25th–75th percentile peer multiples for comps). App rescales the axis to the min/max values. Dark bars = DCF methods.");

// 16b. What the price implies + valuation confidence
s = pres.addSlide({ masterName: "Content", sectionTitle: "Valuation" });
fillHeader(s, "What the Price Implies", "PRICE_IMPLIES_SUBTITLE", null, "Author's valuation model (reverse DCF); Yahoo Finance key statistics (independent cross-check of the share count, revenue and EBITDA)");
label(s, "Reverse DCF: what today's price requires", M, 1.6, 6.0);
[["implied_exit", "–", "EBITDA multiple needed in year 5"],
 ["implied_g", "–", "Free-cash-flow growth needed every year, forever (U.S. economy: ~4%)"],
 ["price_vs_pt", "–", "Share price today"]].forEach((d, i) => {
  const y = 2.0 + i * 1.42;
  s.addShape(pres.shapes.RECTANGLE, { x: M, y, w: 6.0, h: 1.25, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Implied box " + (i + 1) });
  s.addShape(pres.shapes.RECTANGLE, { x: M, y, w: 0.08, h: 1.25, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "Implied bar " + (i + 1) });
  tb(s, d[1], { x: M + 0.3, y: y + 0.12, w: 2.1, h: 1.0, fontSize: 30, bold: true, color: C.text2, valign: "middle", objectName: "Implied value: " + d[0] });
  tb(s, d[2], { x: M + 2.45, y: y + 0.12, w: 3.4, h: 1.0, fontSize: 12, color: C.text1, valign: "middle", objectName: "Implied label: " + d[0] });
});
label(s, "Valuation confidence", 7.1, 1.6, 5.7);
s.addShape(pres.shapes.RECTANGLE, { x: 7.1, y: 2.0, w: 5.73, h: 0.75, fill: { color: C.text2 }, line: { type: "none" }, objectName: "Confidence grade box" });
tb(s, "CONFIDENCE", { x: 7.3, y: 2.0, w: 5.4, h: 0.75, fontSize: 20, bold: true, color: HEX.white, valign: "middle", charSpacing: 2, objectName: "Confidence grade" });
tb(s, "Reasonableness checks", { x: 7.1, y: 2.9, w: 5.73, h: 3.3, fontSize: 11, color: C.text1, valign: "top", paraSpaceAfter: 4, objectName: "Confidence checks" });
s.addNotes("WHAT THE PRICE IMPLIES. Filled by the app: reverse DCF (exit multiple and perpetual growth implied by today's price) and the automatic confidence grade with its reasonableness checks.");

// 17. DCF
s = pres.addSlide({ masterName: "Content", sectionTitle: "Valuation" });
fillHeader(s, "Discounted Cash Flow Analysis", "[One sentence: DCF implies $XX.XX (perpetuity growth) and $XX.XX (exit multiple), driven by key assumption]", null, "Author's valuation model; company filings; FRED (10-yr Treasury)");
label(s, "Key Assumptions", M, 1.6, 4);
s.addTable([
  [hdr("Assumption"), { text: "Value", options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "right" } }],
  ...[["Revenue CAGR (5-yr)", "[X.X]%"], ["Terminal EBITDA margin", "[XX.X]%"], ["Tax rate", "[XX.X]%"], ["CapEx (% of revenue)", "[X.X]%"], ["WACC", "[X.X]%"], ["Terminal growth rate (g)", "[X.X]%"], ["Exit multiple (EV/EBITDA)", "[XX.X]x"]]
    .map(r => [r[0], { text: r[1], options: { align: "right", bold: true } }]),
], { x: M, y: 1.95, w: 4.0, colW: [2.7, 1.3], rowH: 0.33, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "DCF assumptions table" });
label(s, "Unlevered Free Cash Flow ($mm, illustrative)", 4.75, 1.6, 4.4);
s.addChart(pres.charts.BAR, [{ name: "UFCF", labels: ["2026E", "2027E", "2028E", "2029E", "2030E"], values: [310, 355, 402, 448, 497] }],
  Object.assign({}, chartText, { x: 4.75, y: 1.95, w: 4.3, h: 2.65, barDir: "col", chartColors: [HEX.blue], showValue: true, dataLabelPosition: "outEnd", valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, objectName: "UFCF chart" }));
[["Perpetuity Growth Method", "$[XX.XX]", "Terminal value = FCF × (1 + g) ÷ (WACC – g)"], ["Exit Multiple Method", "$[XX.XX]", "Terminal value = final-year EBITDA × exit multiple"]].forEach((d, i) => {
  const y = 1.95 + i * 1.4;
  s.addShape(pres.shapes.RECTANGLE, { x: 9.3, y, w: 3.53, h: 1.25, fill: { color: i === 0 ? C.text2 : C.background2 }, line: { type: "none" }, objectName: "DCF result " + (i + 1) });
  tb(s, d[0], { x: 9.45, y: y + 0.08, w: 3.23, h: 0.3, bold: true, fontSize: 11, color: i === 0 ? C.background1 : C.text2 });
  tb(s, d[1], { x: 9.45, y: y + 0.38, w: 3.23, h: 0.45, bold: true, fontSize: 22, fontFace: "Garamond", color: i === 0 ? C.background1 : C.text2, valign: "middle", objectName: i === 0 ? "DCF value perpetuity" : "DCF value exit" });
  tb(s, d[2], { x: 9.45, y: y + 0.85, w: 3.23, h: 0.32, fontSize: 9, italic: true, color: i === 0 ? C.background1 : C.accent5 });
});
const sens = (title, colHead, cols, x) => {
  label(s, title, x, 4.75, 6);
  const head = [{ text: "WACC ↓  " + colHead + " →", options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, fontSize: 9 } }, ...cols.map(c => ({ text: c, options: { bold: true, color: HEX.white, fill: { color: HEX.navy }, align: "center" } }))];
  const body = ["[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%", "[X.X]%"].map((w, ri) => [{ text: w, options: { bold: true, fill: { color: HEX.tint } } }, ...cols.map((c, ci) => ({ text: "$[XX]", options: { align: "center", bold: ri === 2 && ci === 2, fill: { color: ri === 2 && ci === 2 ? HEX.tint : HEX.white } } }))]);
  s.addTable([head, ...body], { x, y: 5.08, w: 6.0, colW: [1.5, 0.9, 0.9, 0.9, 0.9, 0.9], rowH: 0.26, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: title });
};
sens("Sensitivity: Perpetuity Growth Method", "g", ["[1.5]%", "[2.0]%", "[2.5]%", "[3.0]%", "[3.5]%"], M);
sens("Sensitivity: Exit Multiple Method", "Multiple", ["[8.0]x", "[9.0]x", "[10.0]x", "[11.0]x", "[12.0]x"], 6.83);
s.addNotes("DCF. All numbers link to the Excel model. Shaded cell = base case.");

// 18. Comps
s = pres.addSlide({ masterName: "Content", sectionTitle: "Valuation" });
fillHeader(s, "Comparable Company Analysis", "[One sentence: peers trade at a median X.Xx NTM EV/EBITDA, implying $XX.XX per share]", null, "[Data provider] as of [date]; company filings");
const ch = ["Company", "Ticker", "Mkt Cap ($bn)", "EV ($bn)", "EV / Rev. (NTM)", "EV / EBITDA (NTM)", "P / E (NTM)", "Rev. Growth", "EBITDA Margin"];
const peerRow = (n) => [`[Peer ${n}]`, "[TKR]", "[XX.X]", "[XX.X]", "[X.X]x", "[XX.X]x", "[XX.X]x", "[X.X]%", "[XX.X]%"];
const stat = (n) => [n, "", "", "", "[X.X]x", "[XX.X]x", "[XX.X]x", "[X.X]%", "[XX.X]%"].map(t => ({ text: t, options: { bold: true, fill: { color: HEX.tint } } }));
const comp = ["[Company]", "[TKR]", "[XX.X]", "[XX.X]", "[X.X]x", "[XX.X]x", "[XX.X]x", "[X.X]%", "[XX.X]%"].map(t => ({ text: t, options: { bold: true, color: HEX.white, fill: { color: HEX.blue } } }));
s.addTable([ch.map(hdr), ...[1, 2, 3, 4, 5, 6].map(peerRow), stat("Mean"), stat("Median"), comp],
  { x: M, y: 1.65, w: CW, colW: [2.4, 0.9, 1.2, 1.1, 1.3, 1.45, 1.2, 1.3, 1.48], rowH: 0.34, fontSize: 10, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", align: "center", objectName: "Comps table" });
[["$[XX.XX]", "Implied price at median EV / EBITDA", "comps_ev_ebitda"], ["$[XX.XX]", "Implied price at median P / E", "comps_pe"], ["$[XX.XX]", "Implied price at median EV / Revenue", "comps_ev_rev"]].forEach((d, i) => statBox(s, d[0], d[1], M + i * 4.17, 5.3, 3.99, 1.2, d[2]));
s.addNotes("COMPS. 5–8 peers selected by the AI with a written reason per peer (in the sources doc). Multiples from FMP, computed in Excel.");

// 19. Case summary
s = pres.addSlide({ masterName: "Content", sectionTitle: "Valuation" });
fillHeader(s, "Case Summary", "[One sentence: risk / reward is skewed to the upside with XX% base-case upside and limited downside]", null, "Author's valuation model");
const cases = [["Bear Case", HEX.line, HEX.ink], ["Base Case", HEX.blue, HEX.white], ["Bull Case", HEX.navy, HEX.white]];
cases.forEach(([t, f, tc], i) => {
  const x = M + i * 4.17;
  s.addShape(pres.shapes.CHEVRON, { x, y: 1.65, w: 4.1, h: 0.55, fill: { color: f }, line: { type: "none" }, objectName: t + " header" });
  tb(s, t, { x: x + 0.3, y: 1.65, w: 3.5, h: 0.55, align: "center", valign: "middle", fontSize: 13, bold: true, color: tc });
});
scenarioChart(s, M + 0.7, 2.3, CW - 1.4, 2.25);
["Revenue CAGR: [X.X]%", "Terminal EBITDA margin: [XX.X]%", "Exit multiple: [X.0]x", "[What has to happen in this case]"].forEach((t, ri) => {
  cases.forEach(([, f, tc], ci) => {
    const x = M + ci * 4.17, y = 4.65 + ri * 0.5;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.99, h: 0.42, fill: { color: ci === 0 ? HEX.tint : f }, line: { type: "none" }, objectName: "Case assumption" });
    tb(s, t, { x: x + 0.12, y, w: 3.75, h: 0.42, align: "center", valign: "middle", fontSize: 10, color: ci === 0 ? HEX.ink : tc, objectName: `Case ${ci} row ${ri}` });
  });
});
s.addNotes("CASES. Bear/base/bull from the Excel scenario switch. Same chart as the executive summary.");

// 20. What you need to believe
pres.addSection({ title: "Conclusion" });
s = pres.addSlide({ masterName: "Content", sectionTitle: "Conclusion" });
fillHeader(s, "What You Need to Believe", "[One sentence tying the three beliefs to the recommendation]", null, "Author's analysis");
[[0.8, 3.55], [4.75, 2.65], [8.7, 1.75]].forEach(([x, y], i) => {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.8, h: 1.25, fill: { color: [HEX.lightBlue, HEX.blue, HEX.navy][i] }, line: { type: "none" }, objectName: "Belief " + (i + 1) });
  numCircle(s, i + 1, x + 0.15, y + 0.15, 0.4, false);
  tb(s, `[Belief ${i + 1}: a condition that must hold for the thesis to work]`, { x: x + 0.7, y: y + 0.1, w: 2.95, h: 1.05, valign: "middle", fontSize: 11, color: HEX.white });
});
s.addShape(pres.shapes.RECTANGLE, { x: M, y: 5.05, w: 8.1, h: 1.45, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Call to action" });
tb(s, "Call to Action", { x: M + 0.2, y: 5.15, w: 7.7, h: 0.35, bold: true, fontSize: 12, color: C.text2, valign: "middle" });
tb(s, "[What the audience should do next, tailored to who the deck is for, e.g. initiate a 2% position at or below $XX.XX, or add to the watchlist ahead of Q[X] earnings on [date]]", { x: M + 0.2, y: 5.5, w: 7.7, h: 0.9, fontSize: 11 });
recBox(s, 9.2, 5.05, 3.63, 1.45);
s.addNotes("CONCLUSION. The call to action changes with the audience answer (investment club, portfolio manager, class, personal).");

// 21. Risks
s = pres.addSlide({ masterName: "Content", sectionTitle: "Conclusion" });
fillHeader(s, "Key Risks & Mitigants", "[One sentence: the main risks and why we believe they are manageable or priced in]", null, "Company 10-K risk factors; author's analysis");
const lvl = (t) => ({ text: t, options: { align: "center", bold: true } });
s.addTable([
  [hdr("Risk"), hdr("Description"), hdr("Likelihood"), hdr("Impact"), hdr("Mitigant")],
  ...[1, 2, 3, 4].map(i => [{ text: `[Risk ${i}]`, options: { bold: true } }, "[What could go wrong and how it would hurt revenue, margins or the multiple]", lvl("[Med]"), lvl("[High]"), "[Why the risk is limited: contracts, balance sheet, diversification, management actions]"]),
], { x: M, y: 1.65, w: CW, colW: [1.9, 4.2, 1.1, 1.1, 4.03], rowH: [0.45, 1.0, 1.0, 1.0, 1.0], fontSize: 11, fontFace: "Garamond", color: HEX.ink, border: { type: "solid", pt: 0.5, color: HEX.line }, valign: "middle", objectName: "Risk table" });
s.addNotes("RISKS. Drawn from 10-K Item 1A. Each risk names the valuation assumption it would hit.");

// 22. Sources & methodology
pres.addSection({ title: "Appendix" });
s = pres.addSlide({ masterName: "Content", sectionTitle: "Appendix" });
fillHeader(s, "Methodology & Sources", "Valuation blends a two-method DCF with trading comparables; every assumption is documented in the accompanying sources file", null, "Listed on this slide");
label(s, "Methodology", M, 1.6, 6);
[["DCF – Perpetuity Growth", "5-year unlevered FCF forecast; terminal value via the Gordon Growth formula; discounted at WACC (CAPM cost of equity)."],
 ["DCF – Exit Multiple", "Same forecast; terminal value = final-year EBITDA × peer-based EV/EBITDA multiple."],
 ["Comparable Companies", "Peer median NTM EV/EBITDA, P/E and EV/Revenue applied to company estimates."],
 ["AI-Assisted Research", "Claude gathered filings, transcripts and presentations and proposed assumptions; formulas were calculated in Excel."]].forEach((d, i) => {
  const y = 1.95 + i * 1.17;
  s.addShape(pres.shapes.RECTANGLE, { x: M, y, w: 6.0, h: 1.05, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Method card " + (i + 1) });
  tb(s, d[0], { x: M + 0.15, y: y + 0.08, w: 5.7, h: 0.3, bold: true, fontSize: 11, color: C.text2, valign: "middle" });
  tb(s, d[1], { x: M + 0.15, y: y + 0.4, w: 5.7, h: 0.6, fontSize: 10 });
});
label(s, "Sources", 6.83, 1.6, 6);
s.addText(["[Company] Form 10-K for fiscal year [YYYY], SEC EDGAR", "[Company] Form 10-Q for Q[X] [YYYY], SEC EDGAR", "Q[X] [YYYY] earnings call transcript", "[Company] investor presentation, [Month YYYY]", "Market data and peer multiples: Financial Modeling Prep, as of [date]", "10-year U.S. Treasury yield: FRED, Federal Reserve Bank of St. Louis", "[Industry source]"]
  .map((t, i, a) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < a.length - 1, paraSpaceAfter: 6 } })),
  { isTextBox: true, x: 6.83, y: 1.95, w: 6.0, h: 4.6, fontSize: 11, color: C.text1, valign: "top", margin: 0, objectName: "Sources list" });
s.addNotes("SOURCES. Full list with links goes in the separate sources & methodology document.");

// 23. Disclosures
s = pres.addSlide({ masterName: "Content", sectionTitle: "Appendix" });
fillHeader(s, "Disclosures", null, null, false);
s.addShape(pres.shapes.RECTANGLE, { x: M, y: 1.65, w: CW, h: 2.6, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Disclosure panel" });
tb(s, "This presentation was prepared by Kacper Szyller [purpose, e.g. for personal research]. It is not investment advice and is not an offer or solicitation to buy or sell any security.\n\nResearch, financial analysis and draft text were produced with the assistance of generative AI (Anthropic's Claude) using public data from SEC EDGAR, Financial Modeling Prep and other cited sources. AI-generated content can contain errors; figures should be verified against the original filings.\n\nThe author [does / does not] hold a position in [TICKER]. Data as of [date].",
  { x: M + 0.3, y: 1.85, w: CW - 0.6, h: 2.2, fontSize: 12 });
s.addNotes("DISCLOSURES. Static text; app fills course, date, ticker.");

(async () => {
  await pres.writeFile({ fileName: STYLE === "wbi" ? "Stock_Pitch_Template_WBI.pptx" : "Stock_Pitch_Template.pptx" });
  await applyTheme(STYLE === "wbi" ? "Stock_Pitch_Template_WBI.pptx" : "Stock_Pitch_Template.pptx", THEME);
  console.log("done");
})();
