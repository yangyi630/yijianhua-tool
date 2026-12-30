@echo off
cd /d "%~dp0"
if not exist ".venv2\Scripts\pythonw.exe" (
  echo ERROR: .venv2 not found. Please install dependencies first.
  pause
  exit /b 1
)
start "DailyReport" ".venv2\Scripts\pythonw.exe" "daily_report.py"
echo Started. Ctrl+Q: Report, Ctrl+X: Diary. Tray icon at bottom-right.
timeout /t 3 >nul
