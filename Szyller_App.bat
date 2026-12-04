@echo off
title Szyller Equity Research - App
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
  echo First run: setting up the Python environment. This takes a few minutes, once.
  %PY% -m venv .venv
)
echo Checking components...
".venv\Scripts\python.exe" -m pip install --quiet --disable-pip-version-check -r app\requirements.txt
if errorlevel 1 (
  echo Installing components failed. Check the internet connection and run this file again.
  pause
  exit /b 1
)
echo Starting Szyller Equity Research...
".venv\Scripts\python.exe" app\szyller_launch.py
pause
