@echo off
title Szyller Equity Research - Step 1 data test
cd /d "%~dp0"
set PY=
where py >nul 2>nul && set PY=py
if not defined PY where python >nul 2>nul && set PY=python
if not defined PY (
  echo Python was not found. Install it from python.org and check "Add python.exe to PATH".
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
  echo First run: setting up Python environment, this takes about a minute...
  %PY% -m venv .venv
)
".venv\Scripts\python.exe" -m pip install --quiet --disable-pip-version-check -r app\requirements.txt
".venv\Scripts\python.exe" app\szyller_step1_data.py
echo.
pause
