# Szyller Equity Research

Personal equity research tool by Kacper Szyller, created using AI (Claude, by Anthropic).
Type a U.S.-listed company → get a formula-linked valuation model (Excel), an equity research report (Word),
a pitch deck (PowerPoint), a sources & methodology document (Word) and a Power BI dataset + dashboard.

## How to use it
1. Double-click **`Szyller_App.bat`**. The first time it installs its components (a few minutes).
2. Your browser opens at http://localhost:8501. Keep the black window open while you use the app.
3. Type a ticker or company name (CAT, Caterpillar, Apple…). If the name is ambiguous the app asks which
   company you meant; if it is not a U.S.-listed company it asks you to type a real one.
4. Wait 1–3 minutes. Review the results, the data-quality flags, and download the files.

`Szyller_Run_Analysis.bat` does the same thing in a plain text window (no browser).

## Folder layout
| Path | What it is |
|---|---|
| `Szyller_API_Keys.env` | Private keys (FMP, FRED, Anthropic) and SEC contact email. Never share. |
| `Szyller_App.bat` | Starts the app. |
| `templates/` | The four document templates. |
| `app/` | Python code. |
| `outputs/Szyller_<TICKER>_<date>/` | Everything produced for one company, a log and a `PowerBI/` data folder. |
| `PowerBI/Szyller_Equity_Dashboard.pbip` | Power BI dashboard over every company you have analysed. |

## Power BI
Every run writes 12 tables (company, financials, valuation ranges, price-target build, scenarios, two
sensitivity grids, peers, price history, data-quality flags, checks, sources) as CSVs in the run's
`PowerBI/` folder, plus the same tables in `Szyller_<TICKER>_PowerBI_Data_<date>.xlsx`.
Open `PowerBI/Szyller_Equity_Dashboard.pbip` in Power BI Desktop and click **Refresh**: it reads every
run in `outputs/`. Pick a company/run with the slicer at the top right; with nothing picked it shows the latest.
Pages: Valuation Overview, Financials and Forecast, DCF and Sensitivity, Comparable Companies,
Data Quality and Sources. If the folder moves: Transform data → Manage parameters → OutputsFolder.

## Data sources (in order of use)
- SEC EDGAR XBRL: all financial statements, share counts, peer fundamentals.
- Financial Modeling Prep: quote, beta, peer list; estimates/targets/history where the free plan allows.
- Yahoo Finance (via yfinance, unofficial): fallback for consensus revenue/EPS, analyst targets, price history.
- Stooq: last-resort price history. FRED: 10-year Treasury and S&P 500. Damodaran: implied ERP.

## What waits for the Claude API key
Written text (thesis, business/industry, catalysts, risks, ESG, management, peer reasons), research-based
forecast assumptions (currently a transparent baseline), the exact captive-finance debt from 10-K text,
and an AI reviewer pass. All numbers, tables, charts and sources work without it.

## Key design rules
- AI proposes; formulas compute. Nothing ever overwrites a formula cell (the app refuses to).
- Every number traces to a cell in the model or a numbered source; nothing is silently set to zero.
- Price target = weighted fair value rolled forward 12 months at the cost of equity less dividends;
  rating on expected 12-month total return (Buy ≥ 15%, Sell ≤ –10%).
- Not designed for banks, insurers or REITs (the app says so and asks for another company).
