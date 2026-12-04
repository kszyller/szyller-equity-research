@echo off
title Szyller Equity Research - Overnight worker (leave open)
cd /d "%~dp0"
if exist "cache\jobs\STOP" move /y "cache\jobs\STOP" "cache\jobs\STOP_old" >nul
".venv\Scripts\python.exe" -m pip install --quiet --disable-pip-version-check -r app\requirements.txt
".venv\Scripts\python.exe" app\szyller_worker.py
pause
