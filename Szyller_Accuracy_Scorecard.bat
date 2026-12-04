@echo off
title Szyller Equity Research - Accuracy scorecard
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Run Szyller_App.bat once first to set up Python.
  pause
  exit /b 1
)
echo Runs the full analysis on a list of companies and compares each with the analyst consensus.
echo Press Enter for the default 12 companies, or type tickers separated by spaces.
set /p TICKERS=Tickers: 
cd app
"..\.venv\Scripts\python.exe" szyller_scorecard.py %TICKERS%
echo.
pause
