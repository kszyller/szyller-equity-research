# Szyller Equity Research
### An automated, sell-side–style equity research engine: one ticker in, a full analyst package out

Type any U.S.-listed company (a ticker like `CAT` or a name like "Caterpillar") and, in **1–3 minutes**, the app pulls the company's official SEC filings and live market data, builds a fully **formula-linked valuation model**, and writes the complete deliverable set an equity research analyst would produce:

| Output | What's in it |
|---|---|
| 📊 **Valuation model** (Excel) | Historical financials, forecast, DCF (perpetuity *and* exit-multiple), comparable companies, bull/base/bear scenarios, two sensitivity grids, price-target build. Every number is a live formula |
| 📄 **Equity research report** (Word) | Rating, 12-month price target, thesis, valuation, catalysts, risks |
| 🎤 **Stock pitch deck** (PowerPoint) | Presentation-ready pitch with football-field valuation chart |
| 🔎 **Sources & methodology** (Word) | Every figure traced to a numbered source, plus every assumption explained |
| 📈 **Power BI dashboard** | 12 data tables per run feeding a 5-page dashboard across every company ever analysed |

Built by **Kacper Szyller** (University of Notre Dame), designed and developed with AI coding tools (Claude, by Anthropic).

▶️ **Demo video (full app running):** _link coming_

---

## ⚠️ About this repository: API keys are not included

The app runs on live data services that require **personal API keys** (Financial Modeling Prep, FRED and, optionally, Anthropic's Claude API). For security, **no keys are included here**, so the code alone can't show the app's full capabilities. To see it working end to end:

- **Watch the demo video** above, and/or
- **Open the real output** in [`examples/CAT_2026-12-01`](examples/CAT_2026-12-01): a complete, unedited run on Caterpillar (valuation model, research report, pitch deck, sources document and football-field chart).

---

## Why it's more than a script

**~8,300 lines of Python across 37 modules**, covering the full pipeline:

- **Data engineering.** Parses raw **SEC EDGAR XBRL** filings directly (income statement, balance sheet, cash flow and share counts for the company and its peers), with layered fallbacks across Financial Modeling Prep, Yahoo Finance and Stooq, plus **FRED** (10-year Treasury) and **Damodaran** (equity risk premium) for the cost of capital.
- **Financial modeling.** Generates DCF, trading comps, scenarios and sensitivities into a professional Excel template, then recalculates it in Excel so every output is a real formula, not a pasted value.
- **Document automation.** Writes the report, deck and methodology document from the model's own results, so the numbers in the documents always match the numbers in the model.
- **AI layer (Claude API).** Drafts the narrative sections (thesis, industry, catalysts, risks, ESG, management), proposes research-based forecast assumptions, reads 10-K text for hard-to-find items, and runs an **AI reviewer pass** over the finished work.
- **Business intelligence.** Exports a clean star-schema dataset to a **Power BI** dashboard (Valuation Overview, Financials & Forecast, DCF & Sensitivity, Comparable Companies, Data Quality & Sources).
- **Web app.** A **Streamlit** interface that handles ambiguous names ("Which company did you mean?"), shows data-quality flags and offers one-click downloads.

### Built-in guardrails
- **"AI proposes; formulas compute."** The AI can suggest assumptions, but the app refuses to let anything overwrite a formula cell.
- **Full traceability.** Every number traces to a model cell or a numbered source, and nothing is silently set to zero; missing data is flagged, not hidden.
- **Knows its limits.** It detects banks, insurers and REITs (where an EBITDA/DCF model doesn't apply) and explains why instead of producing a misleading valuation.

### Tested against history, not just demoed
- **Point-in-time backtest:** **1,048 valuations of 118 companies at 9 dates (2021–2025)**, each built using *only* the filings and prices public on that date, then scored against what the stock actually did over the next 12 months versus the S&P 500. In that test, **BUY-rated stocks beat the S&P 500 by about 2.5 percentage points on average** and outperformed HOLD and SELL ratings. Results: [`examples/Szyller_Backtest_2026-12-03.xlsx`](examples/Szyller_Backtest_2026-12-03.xlsx).
- **Live track record and accuracy scorecard:** compares new calls with Wall Street analyst consensus and tracks them as prices move.

---

## Running it yourself

**Requirements:** Windows · Python 3.11+ · Microsoft Excel · free API keys

1. Copy `Szyller_API_Keys.env.example` to `Szyller_API_Keys.env` and add your keys: [Financial Modeling Prep](https://site.financialmodelingprep.com/) and [FRED](https://fred.stlouisfed.org/docs/api/api_key.html) (both free). The Anthropic key is optional. Without it, all numbers, tables, charts and sources still work, and the narrative uses a transparent baseline.
2. Double-click **`Szyller_App.bat`**. The first run sets everything up; then the app opens in your browser at `http://localhost:8501`.
3. Optional tools: `Szyller_Backtest.bat` (historical backtest), `Szyller_Accuracy_Scorecard.bat` (versus analyst consensus), `Szyller_AI_Check.bat` (tests the Claude connection).

**Power BI:** open `PowerBI/Szyller_Equity_Dashboard.pbip`, point the `OutputsFolder` parameter (Transform data → Manage parameters) at your `outputs` folder, and click Refresh.

Full technical notes: [`README_Szyller_Equity_Research.md`](README_Szyller_Equity_Research.md)

*Personal project built for learning. Not investment advice.*
