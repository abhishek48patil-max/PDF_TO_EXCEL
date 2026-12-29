@echo off
title PDF TO EXCEL - Starting

cd /d "%~dp0backend"

call venv\Scripts\activate

start "PDF TO EXCEL BACKEND" cmd /k "python main.py"

timeout /t 3 /nobreak >nul

start "" "http://127.0.0.1:5500/frontend/index.html"

exit