@echo off
REM Double-click on Windows.
REM First-time: sets up Python venv + dependencies, runs the setup wizard,
REM syncs, and starts the search engine. The server runs in the BACKGROUND,
REM so closing this window does NOT stop it.
cd /d "%~dp0"
setlocal

echo ===============================
echo   Mail Search
echo ===============================

where py >nul 2>nul
if %ERRORLEVEL%==0 (
  set "PYBOOT=py -3"
) else (
  where python >nul 2>nul
  if %ERRORLEVEL%==0 (
    set "PYBOOT=python"
  ) else (
    echo Python is niet gevonden.
    echo Installeer Python 3.9+ via https://python.org
    echo ^(vink "Add Python to PATH" aan tijdens de installatie^)
    pause
    exit /b 1
  )
)

if not exist ".venv\Scripts\python.exe" (
  echo.
  echo Eenmalige setup van Python-omgeving ^(~30 seconden^)...
  %PYBOOT% -m venv .venv
)
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install --quiet --disable-pip-version-check -r requirements.txt

"%PY%" launch.py
endlocal
