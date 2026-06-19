@echo off
REM Double-click on Windows to (re)configure mail and/or files indexing.
cd /d "%~dp0"
setlocal

if not exist ".venv\Scripts\python.exe" (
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
      pause
      exit /b 1
    )
  )
  echo Eerste setup van Python-omgeving ^(~30s^)...
  %PYBOOT% -m venv .venv
)
set "PY=.venv\Scripts\python.exe"
"%PY%" -m pip install --quiet --disable-pip-version-check -r requirements.txt
"%PY%" setup.py
echo.
echo Klaar. Dubbelklik 'start.bat' om te beginnen met indexeren.
pause
endlocal
