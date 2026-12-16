@echo off
title PPT Motion Bank - Dev Environment
cd /d "%~dp0"

echo [1/2] Khoi dong Vite Frontend Dev Server (http://127.0.0.1:5173)...
start "PPT Motion Bank - Vite Dev" cmd /k "cd /d %~dp0frontend && npm run dev"

timeout /t 2 /nobreak >nul

echo [2/2] Khoi dong PPT Motion Bank (FastAPI + pywebview Sidebar)...
"%~dp0.venv\Scripts\python.exe" "%~dp0launcher.py" --dev
