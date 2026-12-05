@echo off
rem Double-click to start the Invoice Toolkit (first run sets things up, 1-2 minutes).
cd /d "%~dp0"
set "TK=%LOCALAPPDATA%\InvoiceToolkit"
set "VENV=%TK%\venv"
if not exist "%TK%" mkdir "%TK%"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY ( where python >nul 2>nul && set "PY=python" )
if not defined PY (
  echo Invoice Toolkit needs Python 3.10 or newer. Install it from python.org
  echo ^(tick "Add python.exe to PATH"^), then double-click Start again.
  start "" https://www.python.org/downloads/windows/
  pause & exit /b 1
)

if not exist "%VENV%\Scripts\python.exe" (
  echo First run: setting up Invoice Toolkit ^(1-2 minutes^)...
  %PY% -m venv "%VENV%" || ( echo Could not create the Python environment. & pause & exit /b 1 )
)
fc /b requirements.txt "%VENV%\installed.txt" >nul 2>nul
if errorlevel 1 (
  echo Installing components...
  "%VENV%\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt || ( echo Install failed ^(internet needed the first time^). & pause & exit /b 1 )
  copy /y requirements.txt "%VENV%\installed.txt" >nul
)
"%VENV%\Scripts\python.exe" app.py
pause
