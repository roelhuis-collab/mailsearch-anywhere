@echo off
REM Double-click to stop the background search server.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Geen venv gevonden - start eerst 'start.bat'.
  pause
  exit /b 1
)
.venv\Scripts\python.exe stop.py
