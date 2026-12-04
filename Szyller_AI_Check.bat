@echo off
title Szyller Equity Research - Claude connection check
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Run Szyller_App.bat once first to set up Python.
  pause
  exit /b 1
)
echo Checking Python packages (first time can take a minute)...
".venv\Scripts\python.exe" -m pip install --quiet --disable-pip-version-check -r app\requirements.txt
echo Running the check...
cd app
"..\.venv\Scripts\python.exe" -u szyller_ai_check.py %*
echo.
pause
