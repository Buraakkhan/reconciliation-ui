@echo off
cd /d "%~dp0"
echo Starting Reconciliation UI server on http://localhost:5173/ ...
start "Reconciliation UI Server" /min cmd /c "npm run dev -- --port 5173"
timeout /t 3 /nobreak >nul
start "" "http://localhost:5173/"
