@echo off
title Szyller Equity Research - Backtest
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Run Szyller_App.bat once first to set up Python.
  pause
  exit /b 1
)
echo Values each company as of past dates using only the filings and prices public then,
echo then checks each call against what the stock actually did over the next 12 months.
echo Do not run the scorecard or the app analysis at the same time (both use Excel).
echo.
echo Press Enter for the default: 30 companies, as of 12 and 24 months ago (about 35-45 minutes).
echo Or type dates and/or tickers, e.g.  2025-06-02 CAT KO AAPL
set /p ARGS=Dates / tickers: 
cd app
"..\.venv\Scripts\python.exe" szyller_backtest.py %ARGS%
echo.
pause
